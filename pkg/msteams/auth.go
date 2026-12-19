// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2026 Sandwich
//
// This program is free software: you can redistribute it and/or modify
// it under the terms of the GNU Affero General Public License as published by
// the Free Software Foundation, either version 3 of the License, or
// (at your option) any later version.
//
// This program is distributed in the hope that it will be useful,
// but WITHOUT ANY WARRANTY; without even the implied warranty of
// MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
// GNU Affero General Public License for more details.
//
// You should have received a copy of the GNU Affero General Public License
// along with this program.  If not, see <https://www.gnu.org/licenses/>.
package msteams

import (
	"context"
	"crypto/rand"
	"crypto/sha256"
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"regexp"
	"strings"
	"time"
	"unicode"
	"unicode/utf8"

	"github.com/rs/zerolog"
)

// OAuth client IDs owned by Microsoft for the Teams web client. These are the
// public app registrations; purple-teams pins the same pair.
const (
	WorkOAuthClientID     = "1fec8e78-bce4-4aaf-ab1b-5451cc387264"
	PersonalOAuthClientID = "8ec6bc83-69c8-4392-8f08-b3c986009232"

	workOAuthResource = "https://api.spaces.skype.com"
	workOAuthScope    = workOAuthResource + "/.default openid profile offline_access"

	// Personal accounts, as purple-teams' personal build signs them in: the
	// middle-tier scope for login, a legacy MSA service scope for authz.
	personalOAuthScope      = "https://mtsvc.fl.teams.microsoft.com/teams.mt.readwrite openid profile offline_access"
	personalSkypeTokenScope = "service::api.fl.spaces.skype.com::MBI_SSL openid profile offline_access"

	// csaOAuthScope is the audience the chat-service-aggregator (teams.microsoft.com/api/csa)
	// demands. The skype-scope bearer works for the chat-service and AMS, but
	// csa rejects it with "User is not authorized."; a second refresh-token
	// grant against this scope yields the right audience.
	csaOAuthScope = "https://chatsvcagg.teams.microsoft.com/.default offline_access"

	// searchOAuthScope authorises the substrate.office.com unified-search
	// endpoint that powers Teams' people picker (start-chat / search).
	searchOAuthScope = "https://outlook.office.com/search/.default offline_access"

	// delveOAuthScope authorises the loki.delve.office.com person card API
	// (rich profile: phones, postal address, manager, etc.). The audience GUID
	// is the Office Loki Delve service registration.
	delveOAuthScope = "394866fc-eedb-4f01-8536-3ff84b16be2a/.default offline_access"

	// Token responses for audiences with long scope lists exceed 12 KB.
	tokenResponseLimit = 1 << 20

	graphOAuthScope = "https://graph.microsoft.com/.default offline_access"
	graphBaseURL    = "https://graph.microsoft.com/v1.0"

	ic3OAuthScope = "https://ic3.teams.office.com/.default offline_access"

	presenceOAuthScope = "https://presence.teams.microsoft.com/.default offline_access"
	// meetingContentOAuthScope authorises the meeting content service that
	// lists a meeting's recap (the web client's cmdMeetingArtifactsServiceResource).
	meetingContentOAuthScope = "6bc3b958-689b-49f5-9006-36d165f30e00/.default offline_access"

	workAuthzURL     = "https://teams.microsoft.com/api/authsvc/v1.0/authz"
	personalAuthzURL = "https://teams.live.com/api/auth/v1.0/authz/consumer"

	// MSATenantID is the fixed AAD tenant GUID for Microsoft Accounts
	// (Outlook.com / Hotmail / Live). When the id_token's `tid` claim
	// matches this value the session is a consumer account and must be
	// authorised against teams.live.com, not teams.microsoft.com.
	MSATenantID = "9188040d-6c67-4c5b-b112-36a304b66dad"
)

func IsConsumerTenant(tenantID string) bool {
	return tenantID == MSATenantID
}

type oauthTokenResponse struct {
	AccessToken  string `json:"access_token"`
	RefreshToken string `json:"refresh_token"`
	IDToken      string `json:"id_token"`
	TokenType    string `json:"token_type"`
	ExpiresIn    int    `json:"expires_in"`
	Scope        string `json:"scope"`
	Error        string `json:"error,omitempty"`
	ErrorDesc    string `json:"error_description,omitempty"`
}

// authzResponse matches teams.microsoft.com/api/authsvc/v1.0/authz.
//
// The `regionGtms` map carries the fully-qualified URLs the account should
// use. Previously the bridge tried to construct them from `region` alone
// ("amer" -> "https://amer.ng.msg.teams.microsoft.com"), but many tenants
// (especially EU / country-pinned ones) return a `userRegion` like "at" and a
// chatService URL of "https://at.ng.msg.teams.microsoft.com" that can't be
// derived from `region`.
type authzResponse struct {
	Tokens struct {
		SkypeToken string `json:"skypeToken"`
		ExpiresIn  int    `json:"expiresIn"`
		TokenType  string `json:"tokenType"`
	} `json:"tokens"`
	// The consumer authz returns the token here instead of under tokens.
	SkypeToken struct {
		SkypeToken string `json:"skypetoken"`
		ExpiresIn  int    `json:"expiresIn"`
		SkypeID    string `json:"skypeid"`
	} `json:"skypeToken"`
	Region        string     `json:"region"`
	Partition     string     `json:"partition"`
	UserRegion    string     `json:"userRegion"`
	UserPartition string     `json:"userPartition"`
	RegionGtms    regionGtms `json:"regionGtms"`
}

// regionGtms keeps the string values of authz's regionGtms; the consumer
// response also nests endpoint metadata objects there.
type regionGtms map[string]string

func (g *regionGtms) UnmarshalJSON(data []byte) error {
	var raw map[string]json.RawMessage
	if err := json.Unmarshal(data, &raw); err != nil {
		return err
	}
	*g = make(regionGtms, len(raw))
	for k, v := range raw {
		var s string
		if json.Unmarshal(v, &s) == nil {
			(*g)[k] = s
		}
	}
	return nil
}

func oauthClientID(personal bool) string {
	if personal {
		return PersonalOAuthClientID
	}
	return WorkOAuthClientID
}

func (c *Client) SnapshotRefresh() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.refresh
}

func (c *Client) SnapshotTokens() (auth, skype *Token) {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	if c.auth != nil {
		v := *c.auth
		auth = &v
	}
	if c.skype != nil {
		v := *c.skype
		skype = &v
	}
	return
}

const maxRefusedSharePoint = 64

func (c *Client) refreshOAuthToken(ctx context.Context, scope, tenantOverride string) (*oauthTokenResponse, error) {
	return c.refreshScope(ctx, scope, tenantOverride, false)
}

func (c *Client) refreshScope(ctx context.Context, scope, tenantOverride string, sharePoint bool) (*oauthTokenResponse, error) {
	c.tokenLock.RLock()
	refresh, scopeRefused := c.refresh, c.refusedScopes[scope] || c.refusedSharePoint[scope]
	c.tokenLock.RUnlock()
	if c.refused.Load() || scopeRefused {
		return nil, ErrTokenInvalid
	}
	if refresh == "" {
		return nil, ErrUnauthorized
	}
	tenant := tenantOverride
	switch {
	case c.cfg.Personal:
		tenant = "consumers"
	case tenant == "":
		tenant = firstNonEmpty(c.cfg.TenantID, "common")
	}
	endpoint := c.tokenEndpointForTest
	if endpoint == "" {
		endpoint = fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/token", tenant)
	}
	form := url.Values{}
	form.Set("client_id", oauthClientID(c.cfg.Personal))
	form.Set("grant_type", "refresh_token")
	form.Set("refresh_token", refresh)
	form.Set("scope", scope)
	req, err := http.NewRequestWithContext(ctx, "POST", endpoint, strings.NewReader(form.Encode()))
	if err != nil {
		return nil, err
	}
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")
	req.Header.Set("Accept", "application/json")
	resp, err := c.http.Do(req)
	if err != nil {
		return nil, fmt.Errorf("token endpoint: %w", withoutURL(&c.log, err))
	}
	defer resp.Body.Close()
	body, _ := io.ReadAll(io.LimitReader(resp.Body, tokenResponseLimit))
	var out oauthTokenResponse
	if err := json.Unmarshal(body, &out); err != nil {
		return nil, fmt.Errorf("decode token response (%d): %w", resp.StatusCode, err)
	}
	if resp.StatusCode >= 400 || out.Error != "" {
		if out.Error == "invalid_grant" {
			c.tokenLock.Lock()
			switch {
			case !sharePoint:
				c.refusedScopes[scope] = true
			case len(c.refusedSharePoint) < maxRefusedSharePoint:
				c.refusedSharePoint[scope] = true
				if len(c.refusedSharePoint) == maxRefusedSharePoint {
					c.log.Warn().Int("scopes", maxRefusedSharePoint).Msg("Remembered as many refused SharePoint scopes as are kept; later ones are asked for on each use")
				}
			}
			c.tokenLock.Unlock()
			return nil, ErrTokenInvalid
		}
		return nil, fmt.Errorf("token endpoint: %w", signInRefused(out.Error, out.ErrorDesc))
	}
	return &out, nil
}

// AAD refusing the login's own scope refuses the refresh token; a refusal of another
// scope may concern that resource alone (consent, conditional access).
func (c *Client) refreshLoginToken(ctx context.Context, scope, tenantOverride string) (*oauthTokenResponse, error) {
	out, err := c.refreshOAuthToken(ctx, scope, tenantOverride)
	if errors.Is(err, ErrTokenInvalid) {
		c.refuseCredentials(err)
	}
	return out, err
}

func (c *Client) storeOAuthToken(slot **Token, out *oauthTokenResponse) {
	c.tokenLock.Lock()
	defer c.tokenLock.Unlock()
	*slot = &Token{Value: out.AccessToken, ExpiresAt: time.Now().Add(time.Duration(out.ExpiresIn) * time.Second)}
	if out.RefreshToken != "" {
		c.refresh = out.RefreshToken
	}
}

func (c *Client) RefreshAuthToken(ctx context.Context) error {
	// Consumer accounts must hit the `consumers` alias; AAD rejects the raw MSA GUID.
	tenantOverride := ""
	if IsConsumerTenant(c.cfg.TenantID) {
		tenantOverride = "consumers"
	}
	scope := workOAuthScope
	if c.cfg.Personal {
		scope = personalOAuthScope
	}
	out, err := c.refreshLoginToken(ctx, scope, tenantOverride)
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.auth, out)
	return nil
}

func (c *Client) RefreshCsaToken(ctx context.Context) error {
	// Consumer accounts have no aggregator; teams.live.com serves the data inline.
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, csaOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.csaAuth, out)
	return nil
}

func (c *Client) RefreshSearchToken(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, searchOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.searchAuth, out)
	return nil
}

func (c *Client) RefreshDelveToken(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, delveOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.delveAuth, out)
	return nil
}

func (c *Client) scopedToken(ctx context.Context, slot **Token, refresh func(context.Context) error) (string, error) {
	c.tokenLock.RLock()
	tok := *slot
	c.tokenLock.RUnlock()
	if tok.Expired() {
		if err := refresh(ctx); err != nil {
			return "", err
		}
		c.tokenLock.RLock()
		tok = *slot
		c.tokenLock.RUnlock()
	}
	if tok == nil || tok.Value == "" {
		return "", ErrUnauthorized
	}
	return tok.Value, nil
}

func (c *Client) RefreshIC3Token(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, ic3OAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.ic3Auth, out)
	return nil
}

func (c *Client) RefreshPresenceToken(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, presenceOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.presenceAuth, out)
	return nil
}

func (c *Client) RefreshMeetingContentToken(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, meetingContentOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.meetingContentAuth, out)
	return nil
}

func (c *Client) RefreshGraphToken(ctx context.Context) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	out, err := c.refreshOAuthToken(ctx, graphOAuthScope, "")
	if err != nil {
		return err
	}
	c.storeOAuthToken(&c.graphAuth, out)
	return nil
}

func (c *Client) RefreshSharePointToken(ctx context.Context, host string) error {
	if IsConsumerTenant(c.cfg.TenantID) {
		return ErrNotImplemented
	}
	if host == "" {
		return fmt.Errorf("empty sharepoint host")
	}
	scope := "https://" + host + "/.default offline_access"
	out, err := c.refreshScope(ctx, scope, "", true)
	if err != nil {
		return err
	}
	c.tokenLock.Lock()
	if c.sharePointAuth == nil {
		c.sharePointAuth = make(map[string]*Token)
	}
	c.sharePointAuth[host] = &Token{
		Value:     out.AccessToken,
		ExpiresAt: time.Now().Add(time.Duration(out.ExpiresIn) * time.Second),
	}
	if out.RefreshToken != "" {
		c.refresh = out.RefreshToken
	}
	c.tokenLock.Unlock()
	return nil
}

// RefreshSkypeToken mints a chat-service skype token via the authz endpoint.
// Authz needs a live bearer; refresh it proactively when expired and once
// reactively on 401 (Azure can revoke a bearer before its stored expiry).
func (c *Client) RefreshSkypeToken(ctx context.Context) error {
	if c.cfg.Personal {
		out, err := c.refreshLoginToken(ctx, personalSkypeTokenScope, "")
		if err != nil {
			return fmt.Errorf("refresh authz bearer: %w", err)
		}
		return c.requestSkypeToken(ctx, out.AccessToken)
	}
	c.tokenLock.RLock()
	authExpired := c.auth == nil || c.auth.Expired()
	c.tokenLock.RUnlock()
	if authExpired {
		if err := c.RefreshAuthToken(ctx); err != nil {
			return fmt.Errorf("refresh prerequisite oauth bearer: %w", err)
		}
	}
	err := c.requestSkypeToken(ctx, c.bearer())
	if errors.Is(err, ErrTokenExpired) {
		if rerr := c.RefreshAuthToken(ctx); rerr != nil {
			return fmt.Errorf("recover bearer after authz 401: %w", rerr)
		}
		err = c.requestSkypeToken(ctx, c.bearer())
	}
	return err
}

func (c *Client) bearer() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	if c.auth == nil {
		return ""
	}
	return c.auth.Value
}

func (c *Client) requestSkypeToken(ctx context.Context, bearer string) error {
	if bearer == "" {
		return ErrUnauthorized
	}
	endpoint := c.authzURLForTest
	if endpoint == "" {
		endpoint = workAuthzURL
		if c.cfg.Personal {
			endpoint = personalAuthzURL
		}
	}
	req, err := http.NewRequestWithContext(ctx, "POST", endpoint, nil)
	if err != nil {
		return err
	}
	req.Header.Set("Authorization", "Bearer "+bearer)
	req.Header.Set("Accept", "application/json; ver=1.0")
	req.Header.Set("User-Agent", c.cfg.UserAgent)

	resp, err := c.http.Do(req)
	if err != nil {
		return fmt.Errorf("authz: %w", withoutURL(&c.log, err))
	}
	defer resp.Body.Close()

	if resp.StatusCode == http.StatusUnauthorized {
		return ErrTokenExpired
	}
	if resp.StatusCode >= 400 {
		body, _ := io.ReadAll(io.LimitReader(resp.Body, 2048))
		return c.statusRefusal("authz", resp.StatusCode, body)
	}
	var out authzResponse
	if err := json.NewDecoder(resp.Body).Decode(&out); err != nil {
		return fmt.Errorf("decode authz response: %w", err)
	}
	token, expiresIn := out.Tokens.SkypeToken, out.Tokens.ExpiresIn
	if token == "" {
		token, expiresIn = out.SkypeToken.SkypeToken, out.SkypeToken.ExpiresIn
	}
	if token == "" {
		return ErrTokenInvalid
	}
	c.tokenLock.Lock()
	c.skype = &Token{Value: token, ExpiresAt: time.Now().Add(time.Duration(expiresIn) * time.Second)}
	if out.SkypeToken.SkypeID != "" {
		c.skypeID = out.SkypeToken.SkypeID
	}
	c.tokenLock.Unlock()
	c.applyAuthzEndpoints(out)
	return nil
}

// applyAuthzEndpoints picks up the canonical service URLs out of an authz
// response. If the operator pinned an endpoint in ClientConfig.Endpoints we
// never overwrite it.
func (c *Client) applyAuthzEndpoints(resp authzResponse) {
	c.tokenLock.Lock()
	chat := resp.RegionGtms["chatService"]
	if c.cfg.Personal {
		// The web client calls the consumer chat service through this front door.
		chat = firstNonEmpty(resp.RegionGtms["chatServiceAfd"], chat)
	}
	if chat != "" && c.cfg.Endpoints.ChatSvcBase == "" {
		c.chatSvcBase = chat
	}
	if mt := resp.RegionGtms["middleTier"]; mt != "" && c.cfg.Endpoints.MTBase == "" {
		c.mtBase = mt
	}
	if csa := resp.RegionGtms["chatSvcAggAfd"]; csa != "" {
		c.csaBase = csa
	}
	// AMS (the asset / media service) is regional just like chatService.
	// Teams includes it under the "mediaStream" key, and sometimes simply
	// "ams" for consumer tenants. Prefer the explicit values; fall back to
	// the work default if nothing is advertised.
	for _, key := range []string{"ams", "mediaStream"} {
		if url := resp.RegionGtms[key]; url != "" && c.cfg.Endpoints.AMSBase == "" {
			c.amsBase = url
			break
		}
	}
	// Loki/Delve people-card service is hosted in three GEO partitions
	// (nam/eur/apc); pick the right prefix from the user's data residency.
	c.delveBase = "https://" + lokiPrefixFor(resp) + ".loki.delve.office.com"
	c.presenceBase = resp.RegionGtms["unifiedPresence"]
	c.meetingContentBase = resp.RegionGtms["mcpService"]
	c.calling = callingEndpoints{
		conversationURL: resp.RegionGtms["calling_conversationServiceUrl"],
		region:          resp.Region,
		partition:       resp.Partition,
	}
	chatSvc, mt, csa, ams, delve := c.chatSvcBase, c.mtBase, c.csaBase, c.amsBase, c.delveBase
	c.tokenLock.Unlock()
	c.log.Debug().
		Str("region", resp.Region).
		Str("user_region", resp.UserRegion).
		Str("partition", resp.Partition).
		Str("user_partition", resp.UserPartition).
		Interface("region_gtms", resp.RegionGtms).
		Str("chat_svc", chatSvc).
		Str("mt", mt).
		Str("csa", csa).
		Str("ams", ams).
		Str("delve", delve).
		Msg("Applied authz endpoints")
}

// lokiPrefixFor maps Microsoft's data-residency partition codes onto the
// Loki/Delve subdomain prefix. Partitions are formatted as "<region><nn>"
// (e.g. "at01", "amer03", "apac02"); we look at the leading geo letters.
// Defaults to "nam" since the global anycast routes there.
func lokiPrefixFor(resp authzResponse) string {
	for _, p := range []string{resp.UserPartition, resp.Partition, resp.UserRegion, resp.Region} {
		switch loc := strings.ToLower(p); {
		case loc == "":
			continue
		case strings.HasPrefix(loc, "eur"), strings.HasPrefix(loc, "emea"),
			strings.HasPrefix(loc, "at"), strings.HasPrefix(loc, "de"),
			strings.HasPrefix(loc, "fr"), strings.HasPrefix(loc, "uk"),
			strings.HasPrefix(loc, "nl"), strings.HasPrefix(loc, "es"),
			strings.HasPrefix(loc, "it"), strings.HasPrefix(loc, "pl"),
			strings.HasPrefix(loc, "ch"), strings.HasPrefix(loc, "ie"),
			strings.HasPrefix(loc, "se"), strings.HasPrefix(loc, "no"):
			return "eur"
		case strings.HasPrefix(loc, "apc"), strings.HasPrefix(loc, "apac"),
			strings.HasPrefix(loc, "au"), strings.HasPrefix(loc, "jp"),
			strings.HasPrefix(loc, "in"), strings.HasPrefix(loc, "sg"),
			strings.HasPrefix(loc, "hk"), strings.HasPrefix(loc, "kr"):
			return "apc"
		case strings.HasPrefix(loc, "nam"), strings.HasPrefix(loc, "amer"),
			strings.HasPrefix(loc, "us"), strings.HasPrefix(loc, "ca"):
			return "nam"
		}
	}
	return "nam"
}

// DeviceCodeResponse is the Microsoft identity platform /devicecode reply.
type DeviceCodeResponse struct {
	UserCode        string `json:"user_code"`
	DeviceCode      string `json:"device_code"`
	VerificationURI string `json:"verification_uri"`
	ExpiresIn       int    `json:"expires_in"`
	Interval        int    `json:"interval"`
	Message         string `json:"message"`
}

// DeviceCodeToken is the successful /token response for the device-code grant.
type DeviceCodeToken struct {
	AccessToken  string
	RefreshToken string
	IDToken      string
	ExpiresAt    time.Time
}

// ErrDeviceCodeDeclined is returned when the user explicitly rejects the login
// in the browser. The caller should surface this as a terminal failure rather
// than retry.
var ErrDeviceCodeDeclined = errors.New("device code login declined by user")

// StartDeviceCode opens an OAuth device-code flow against the Microsoft
// identity platform with the Teams client of the account type. tenant should
// be "organizations" for work/school accounts, or a tenant GUID when already
// known; personal accounts always use "consumers". httpClient may be nil to
// use http.DefaultClient.
func StartDeviceCode(ctx context.Context, httpClient *http.Client, tenant string, personal bool) (*DeviceCodeResponse, error) {
	if httpClient == nil {
		httpClient = http.DefaultClient
	}
	scope := workOAuthScope
	switch {
	case personal:
		tenant, scope = "consumers", personalOAuthScope
	case tenant == "":
		tenant = "organizations"
	}
	form := url.Values{}
	form.Set("client_id", oauthClientID(personal))
	form.Set("scope", scope)
	endpoint := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/devicecode", tenant)

	req, err := http.NewRequestWithContext(ctx, "POST", endpoint, strings.NewReader(form.Encode()))
	if err != nil {
		return nil, err
	}
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")
	req.Header.Set("Accept", "application/json")

	resp, err := httpClient.Do(req)
	if err != nil {
		return nil, fmt.Errorf("devicecode: %w", withoutURL(zerolog.Ctx(ctx), err))
	}
	defer resp.Body.Close()

	body, _ := io.ReadAll(io.LimitReader(resp.Body, 8192))
	if resp.StatusCode >= 400 {
		return nil, fmt.Errorf("devicecode: status %d", resp.StatusCode)
	}
	var out DeviceCodeResponse
	if err := json.Unmarshal(body, &out); err != nil {
		return nil, fmt.Errorf("decode devicecode response: %w", err)
	}
	if out.DeviceCode == "" || out.UserCode == "" {
		return nil, fmt.Errorf("devicecode response missing codes")
	}
	if out.Interval <= 0 {
		out.Interval = 5
	}
	return &out, nil
}

// PollDeviceCode polls the token endpoint until the user completes the browser
// flow, the device code expires, or ctx is cancelled. The initial poll happens
// after `interval`; Azure may ask us to back off via a `slow_down` response,
// which we honour.
func PollDeviceCode(ctx context.Context, httpClient *http.Client, tenant string, personal bool, deviceCode string, interval time.Duration) (*DeviceCodeToken, error) {
	if httpClient == nil {
		httpClient = http.DefaultClient
	}
	switch {
	case personal:
		tenant = "consumers"
	case tenant == "":
		tenant = "organizations"
	}
	if interval <= 0 {
		interval = 5 * time.Second
	}
	endpoint := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/token", tenant)

	timer := time.NewTimer(interval)
	defer timer.Stop()
	for {
		select {
		case <-ctx.Done():
			return nil, ctx.Err()
		case <-timer.C:
		}

		form := url.Values{}
		form.Set("client_id", oauthClientID(personal))
		form.Set("grant_type", "urn:ietf:params:oauth:grant-type:device_code")
		form.Set("device_code", deviceCode)

		req, err := http.NewRequestWithContext(ctx, "POST", endpoint, strings.NewReader(form.Encode()))
		if err != nil {
			return nil, err
		}
		req.Header.Set("Content-Type", "application/x-www-form-urlencoded")
		req.Header.Set("Accept", "application/json")

		resp, err := httpClient.Do(req)
		if err != nil {
			return nil, fmt.Errorf("device code token: %w", withoutURL(zerolog.Ctx(ctx), err))
		}
		body, _ := io.ReadAll(io.LimitReader(resp.Body, tokenResponseLimit))
		resp.Body.Close()

		var tok oauthTokenResponse
		if err := json.Unmarshal(body, &tok); err != nil {
			return nil, fmt.Errorf("decode token response (%d): %w", resp.StatusCode, err)
		}

		if tok.AccessToken != "" {
			return &DeviceCodeToken{
				AccessToken:  tok.AccessToken,
				RefreshToken: tok.RefreshToken,
				IDToken:      tok.IDToken,
				ExpiresAt:    time.Now().Add(time.Duration(tok.ExpiresIn) * time.Second),
			}, nil
		}

		switch tok.Error {
		case "authorization_pending":
			timer.Reset(interval)
		case "slow_down":
			interval += 5 * time.Second
			timer.Reset(interval)
		case "expired_token", "code_expired":
			return nil, fmt.Errorf("device code expired before login completed")
		case "authorization_declined", "access_denied":
			return nil, ErrDeviceCodeDeclined
		default:
			return nil, fmt.Errorf("token endpoint: %w", signInRefused(tok.Error, tok.ErrorDesc))
		}
	}
}

// IDTokenClaims is the subset of standard AAD id_token claims the bridge cares about.
type IDTokenClaims struct {
	TenantID    string `json:"tid"`
	ObjectID    string `json:"oid"`
	DisplayName string `json:"name"`
	Email       string `json:"email"`
	UPN         string `json:"upn"`
	PreferredUN string `json:"preferred_username"`
}

// ParseIDToken decodes the unverified payload of an AAD id_token JWT.
func ParseIDToken(idToken string) (*IDTokenClaims, error) {
	parts := strings.Split(idToken, ".")
	if len(parts) < 2 {
		return nil, fmt.Errorf("id_token is not a JWT")
	}
	payload, err := base64.RawURLEncoding.DecodeString(parts[1])
	if err != nil {
		return nil, err
	}
	var c IDTokenClaims
	if err := json.Unmarshal(payload, &c); err != nil {
		return nil, err
	}
	return &c, nil
}

func (c *Client) ChatSvcBase() string { return c.chatSvcBaseURL() }

// SkypeID is the account's Skype id as the consumer authz names it
// ("live:.cid.<cid>"); empty for work accounts.
func (c *Client) SkypeID() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.skypeID
}

// The endpoint fields are rewritten on a region failover while request builders
// read them from other goroutines, so reads go through these RLock accessors.
func (c *Client) chatSvcBaseURL() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.chatSvcBase
}

func (c *Client) mtBaseURL() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.mtBase
}

func (c *Client) csaBaseURL() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.csaBase
}

func (c *Client) amsBaseURL() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.amsBase
}

func (c *Client) delveBaseURL() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	return c.delveBase
}

// ensureFreshTokens refreshes expired tokens before an authenticated request
// would fail. Callers still need to handle a delayed 401 (token was revoked
// mid-flight); this is a best-effort pre-check.
func (c *Client) ensureFreshTokens(ctx context.Context, needBearer, needSkype bool) error {
	c.tokenLock.RLock()
	authExp := c.auth != nil && c.auth.Expired()
	skypeExp := c.skype != nil && c.skype.Expired()
	c.tokenLock.RUnlock()

	if needBearer && authExp {
		if err := c.RefreshAuthToken(ctx); err != nil {
			return fmt.Errorf("refresh auth token: %w", err)
		}
	}
	if needSkype && skypeExp {
		if err := c.RefreshSkypeToken(ctx); err != nil {
			return fmt.Errorf("refresh skype token: %w", err)
		}
	}
	return nil
}

// RandomURLToken returns 48 random bytes as unpadded base64url: a PKCE verifier (RFC 7636) or a state value.
func RandomURLToken() (string, error) {
	buf := make([]byte, 48)
	if _, err := rand.Read(buf); err != nil {
		return "", err
	}
	return base64.RawURLEncoding.EncodeToString(buf), nil
}

const (
	authCodeRedirectHost = "login.microsoftonline.com"
	authCodeRedirectPath = "/common/oauth2/nativeclient"
	// authCodeRedirectURI is Microsoft's native-client page; its address carries the code the user pastes back.
	authCodeRedirectURI = "https://" + authCodeRedirectHost + authCodeRedirectPath
	// AuthCodeRedirectStart is how the redirect address to paste begins.
	AuthCodeRedirectStart = authCodeRedirectURI + "?"
	maxRedirectPaste      = 8 << 10
	maxTokenLifetime      = 24 * 60 * 60
)

// SignInRefusedError is Microsoft's refusal of a browser sign-in by its error name and AADSTS code alone.
type SignInRefusedError struct{ Name, Code string }

var (
	oauthErrorName = regexp.MustCompile(`^[a-z_]{1,64}$`)
	aadstsCode     = regexp.MustCompile(`AADSTS[0-9]{1,9}`)
)

// signInRefused keeps no word of the description, which can name the account (AADSTS50020).
func signInRefused(name, description string) *SignInRefusedError {
	if !oauthErrorName.MatchString(name) {
		name = "other"
	}
	return &SignInRefusedError{Name: name, Code: aadstsCode.FindString(description)}
}

func (e *SignInRefusedError) Error() string {
	if e.Code == "" {
		return "sign-in refused by Microsoft: " + e.Name
	}
	return "sign-in refused by Microsoft: " + e.Name + " (" + e.Code + ")"
}

// PasteRefusedError is a refused redirect paste by its fixed reason; it never holds any of the paste.
type PasteRefusedError struct{ Reason, text string }

func (e *PasteRefusedError) Error() string { return e.text }

var (
	errPasteSize     = &PasteRefusedError{Reason: "size", text: fmt.Sprintf("the paste is empty or over %d bytes", maxRedirectPaste)}
	errPastePage     = &PasteRefusedError{Reason: "page", text: "the pasted text is not the address of Microsoft's sign-in redirect page"}
	errPasteScheme   = &PasteRefusedError{Reason: "scheme", text: "the pasted address does not start with https://"}
	errPasteFragment = &PasteRefusedError{Reason: "fragment", text: "the pasted URL holds its values after # instead of ?"}
	errPasteState    = &PasteRefusedError{Reason: "state", text: "the pasted URL belongs to another sign-in attempt"}
	errPasteCode     = &PasteRefusedError{Reason: "code", text: "the pasted URL holds no code"}
)

// CodeFromRedirect returns the code of the native-client redirect in a paste, made for state, refusing any other page.
func CodeFromRedirect(pasted, state string) (string, error) {
	pasted = strings.TrimSpace(pasted)
	if pasted == "" || len(pasted) > maxRedirectPaste {
		return "", errPasteSize
	}
	found, err := redirectInPaste(pasted)
	if err != nil {
		return "", err
	}
	u, err := url.Parse(found)
	if err != nil || u.Scheme != "https" || u.User != nil || u.Host != authCodeRedirectHost || u.Path != authCodeRedirectPath {
		return "", errPastePage
	}
	q := u.Query()
	if name := q.Get("error"); name != "" {
		return "", signInRefused(name, q.Get("error_description"))
	}
	if state == "" || q.Get("state") != state {
		if u.RawQuery == "" && u.Fragment != "" {
			return "", errPasteFragment
		}
		return "", errPasteState
	}
	code := q.Get("code")
	if code == "" {
		return "", errPasteCode
	}
	return code, nil
}

// redirectInPaste takes the first redirect address of a paste where an address may start (the paste's start, after
// a space or an opening <, (, [ or quote), up to its end; one inside another address, as after "=", is refused.
func redirectInPaste(pasted string) (string, error) {
	page := authCodeRedirectHost + authCodeRedirectPath
	if strings.HasPrefix(pasted, authCodeRedirectHost+"/") {
		pasted = "https://" + pasted
	}
	i := strings.Index(pasted, AuthCodeRedirectStart)
	switch {
	case i < 0 && strings.Contains(pasted, page+"#"):
		return "", errPasteFragment
	case i < 0 && strings.Contains(pasted, "http://"+page+"?"):
		return "", errPasteScheme
	case i < 0:
		return "", errPastePage
	}
	if before, _ := utf8.DecodeLastRuneInString(pasted[:i]); i > 0 && !unicode.IsSpace(before) && !strings.ContainsRune(`<(["'`, before) {
		return "", errPastePage
	}
	found := pasted[i:]
	if end := strings.IndexFunc(found, func(r rune) bool { return unicode.IsSpace(r) || strings.ContainsRune(`>)]"'`, r) }); end >= 0 {
		found = found[:end]
	}
	// A sentence's comma or semicolon after the address is no part of it, nor is a full stop after our own state,
	// whose alphabet (RandomURLToken's) has no dot. A code may hold dots, so a full stop after one stays.
	if cut, ok := strings.CutSuffix(found, ","); ok {
		found = cut
	} else if cut, ok := strings.CutSuffix(found, ";"); ok {
		found = cut
	} else if cut, ok := strings.CutSuffix(found, "."); ok && strings.HasPrefix(cut[strings.LastIndexAny(cut, "?&")+1:], "state=") {
		found = cut
	}
	return found, nil
}

// AuthCodeURL builds the browser sign-in URL of the authorization-code flow with an S256 PKCE challenge.
func AuthCodeURL(tenant string, personal bool, verifier, state string) string {
	switch {
	case personal:
		tenant = "consumers"
	case tenant == "":
		tenant = "organizations"
	}
	scope := workOAuthScope
	if personal {
		scope = personalOAuthScope
	}
	sum := sha256.Sum256([]byte(verifier))
	q := url.Values{}
	q.Set("client_id", oauthClientID(personal))
	q.Set("response_type", "code")
	q.Set("redirect_uri", authCodeRedirectURI)
	q.Set("scope", scope)
	q.Set("code_challenge", base64.RawURLEncoding.EncodeToString(sum[:]))
	q.Set("code_challenge_method", "S256")
	q.Set("state", state)
	return fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/authorize?%s", tenant, q.Encode())
}

// ExchangeAuthCode redeems a pasted authorization code with its PKCE verifier for OAuth tokens.
func ExchangeAuthCode(ctx context.Context, httpClient *http.Client, tenant string, personal bool, code, verifier string) (*DeviceCodeToken, error) {
	if httpClient == nil {
		httpClient = http.DefaultClient
	}
	switch {
	case personal:
		tenant = "consumers"
	case tenant == "":
		tenant = "organizations"
	}
	scope := workOAuthScope
	if personal {
		scope = personalOAuthScope
	}
	form := url.Values{}
	form.Set("client_id", oauthClientID(personal))
	form.Set("grant_type", "authorization_code")
	form.Set("code", code)
	form.Set("redirect_uri", authCodeRedirectURI)
	form.Set("scope", scope)
	form.Set("code_verifier", verifier)
	endpoint := fmt.Sprintf("https://login.microsoftonline.com/%s/oauth2/v2.0/token", tenant)
	req, err := http.NewRequestWithContext(ctx, "POST", endpoint, strings.NewReader(form.Encode()))
	if err != nil {
		return nil, err
	}
	req.Header.Set("Content-Type", "application/x-www-form-urlencoded")
	req.Header.Set("Accept", "application/json")
	resp, err := httpClient.Do(req)
	if err != nil {
		return nil, fmt.Errorf("code exchange: %w", withoutURL(zerolog.Ctx(ctx), err))
	}
	defer resp.Body.Close()
	body, err := io.ReadAll(io.LimitReader(resp.Body, tokenResponseLimit+1))
	if err != nil {
		return nil, fmt.Errorf("read token response: %w", err)
	}
	if len(body) > tokenResponseLimit {
		return nil, fmt.Errorf("token response is over %d bytes", tokenResponseLimit)
	}
	var out oauthTokenResponse
	if err := json.Unmarshal(body, &out); err != nil {
		return nil, fmt.Errorf("decode token response (%d): %w", resp.StatusCode, err)
	}
	switch {
	case out.Error != "":
		return nil, signInRefused(out.Error, out.ErrorDesc)
	case out.AccessToken == "" || out.RefreshToken == "" || out.IDToken == "":
		return nil, errors.New("token response lacks an access, refresh or id token")
	case !strings.EqualFold(out.TokenType, "Bearer"):
		return nil, fmt.Errorf("token response has token type %q, not Bearer", out.TokenType)
	case out.ExpiresIn <= 0 || out.ExpiresIn > maxTokenLifetime:
		return nil, fmt.Errorf("token response lifetime %d s is outside 1 to %d s", out.ExpiresIn, maxTokenLifetime)
	}
	return &DeviceCodeToken{
		AccessToken:  out.AccessToken,
		RefreshToken: out.RefreshToken,
		IDToken:      out.IDToken,
		ExpiresAt:    time.Now().Add(time.Duration(out.ExpiresIn) * time.Second),
	}, nil
}
