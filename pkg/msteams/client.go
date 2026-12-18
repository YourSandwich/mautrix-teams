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
	"fmt"
	"net/http"
	"strings"
	"sync"
	"sync/atomic"
	"time"

	"github.com/rs/zerolog"
)

const (
	DefaultChatSvcBase = "https://apac.ng.msg.teams.microsoft.com"
	DefaultMTBase      = "https://teams.microsoft.com/api/mt/part/emea-03"
	DefaultAMSBase     = "https://teams.microsoft.com/api/amsMTProd"

	// AMS's platform-id regex accepts only SkypeOfficialClient/<build>/<ver>.
	// Other values (Teams/*, Mozilla/*, SkypeiOS/*, SkypeTeams/*) get a 400.
	teamsWebUserAgent  = "SkypeOfficialClient/0/0.0.0.0"
	teamsAMSClientType = "SkypeSpacesWeb"
)

type ClientConfig struct {
	// Personal is set for personal Microsoft accounts, which sign in through
	// their own OAuth client and use the teams.live.com services.
	Personal     bool
	TenantID     string
	UserMRI      string
	SkypeToken   string
	AuthToken    string
	RefreshToken string
	UserAgent    string
	Endpoints    Endpoints
	Logger       zerolog.Logger
	// Reused across restarts: Teams caps endpoints per account.
	TrouterEndpointID string
	Transport         http.RoundTripper
}

type Endpoints struct {
	TokenURL       string
	AuthzURL       string
	ChatSvcBase    string
	TrouterBase    string
	MTBase         string
	AMSBase        string
	CustomEmojiURL string
}

type Token struct {
	Value     string
	ExpiresAt time.Time
}

func (t *Token) Expired() bool {
	if t == nil || t.Value == "" {
		return true
	}
	return !t.ExpiresAt.IsZero() && time.Now().After(t.ExpiresAt.Add(-60*time.Second))
}

type Client struct {
	cfg    ClientConfig
	http   *http.Client
	log    zerolog.Logger
	events chan Event
	// One-to-one calls ringing the user, for the connector to ring in Matrix.
	incoming chan *IncomingCall
	// Kept apart from events so a full event queue can't drop them.
	resyncNeeded       chan struct{}
	calendarChanged    chan struct{}
	credentialsRefused chan error

	authzURLForTest      string
	trouterHostForTest   string
	tokenEndpointForTest string
	graphURLForTest      string
	registrarURLForTest  string
	chatSvcBase          string
	mtBase               string
	csaBase              string
	amsBase              string
	delveBase            string
	calling              callingEndpoints
	presenceBase         string
	meetingContentBase   string
	mySiteURL            string
	skypeID              string

	tokenLock          sync.RWMutex
	skype              *Token
	auth               *Token
	csaAuth            *Token
	searchAuth         *Token
	delveAuth          *Token
	graphAuth          *Token
	ic3Auth            *Token
	presenceAuth       *Token
	meetingContentAuth *Token
	sharePointAuth     map[string]*Token
	refresh            string
	refusedScopes      map[string]bool
	refusedSharePoint  map[string]bool

	connected atomic.Bool
	closed    atomic.Bool
	closeOnce sync.Once
	refused   atomic.Bool

	stopCtx    context.Context
	stopCancel context.CancelFunc
	wg         sync.WaitGroup

	trouterSURL     atomic.Pointer[string]
	trouterEndpoint atomic.Pointer[string]
	trouterCount    atomic.Uint64
	trouterCmdSeq   atomic.Uint64
	trouterWait     func(time.Duration) <-chan time.Time
	trouterNow      func() time.Time
	trouterTicks    func(time.Duration) (ticks <-chan time.Time, stop func())

	cachedNamesLock sync.RWMutex
	cachedNames     map[string]string

	// cachedProfiles holds rich substrate-search results keyed by MRI so
	// GetUser can return phones/department/etc without a second roundtrip.
	cachedProfilesLock sync.RWMutex
	cachedProfiles     map[string]*User

	// sentMessages dedupes our own outbound messages so the Trouter echo
	// doesn't bounce back to Matrix as a duplicate. The value is the send time
	// so overflow eviction can drop by age instead of map order.
	sentMessagesLock sync.Mutex
	sentMessages     map[string]time.Time

	// editTimes remembers the last properties.edittime per message so a reaction
	// republish of an edited message isn't reprocessed as a fresh edit.
	editTimesLock sync.Mutex
	editTimes     map[string]string

	// NGC and SkypeSpacesWeb both fire per incoming call (NGC twice).
	recentRingMu sync.Mutex
	recentRing   map[string]time.Time

	callsByEndpoint sync.Map

	redirectLock  sync.Mutex
	redirectPairs map[[2]string]struct{}

	presenceLock  sync.Mutex
	presenceSubs  map[string]struct{}
	presenceEtags map[string]string
}

// sentMessageTTL only needs to outlast the Trouter echo round-trip (seconds,
// or longer across a reconnect), so a few minutes is a wide margin.
const sentMessageTTL = 5 * time.Minute

func (c *Client) MarkSent(clientMessageID string) {
	if clientMessageID == "" {
		return
	}
	now := time.Now()
	c.sentMessagesLock.Lock()
	defer c.sentMessagesLock.Unlock()
	if c.sentMessages == nil {
		c.sentMessages = make(map[string]time.Time)
	}
	c.sentMessages[clientMessageID] = now
	if len(c.sentMessages) > 4096 {
		// Evict by age, not map iteration order, so an id whose echo hasn't
		// arrived yet is never dropped before it can be claimed.
		for k, t := range c.sentMessages {
			if now.Sub(t) > sentMessageTTL {
				delete(c.sentMessages, k)
			}
		}
	}
}

func (c *Client) claimSent(clientMessageID string) bool {
	if clientMessageID == "" {
		return false
	}
	c.sentMessagesLock.Lock()
	defer c.sentMessagesLock.Unlock()
	if _, ok := c.sentMessages[clientMessageID]; !ok {
		return false
	}
	delete(c.sentMessages, clientMessageID)
	return true
}

// unmarkSent drops a failed send's id, so a message carrying it is not taken for our own echo.
func (c *Client) unmarkSent(clientMessageID string) {
	c.sentMessagesLock.Lock()
	defer c.sentMessagesLock.Unlock()
	delete(c.sentMessages, clientMessageID)
}

func (c *Client) CachedDisplayName(mri string) string {
	c.cachedNamesLock.RLock()
	defer c.cachedNamesLock.RUnlock()
	return c.cachedNames[mri]
}

func (c *Client) CacheDisplayName(mri, name string) {
	if mri == "" || name == "" {
		return
	}
	c.cachedNamesLock.Lock()
	defer c.cachedNamesLock.Unlock()
	if c.cachedNames == nil {
		c.cachedNames = make(map[string]string)
	}
	c.cachedNames[mri] = name
}

func (c *Client) CacheUserProfile(u *User) {
	if u == nil || u.MRI == "" {
		return
	}
	cp := *u
	c.cachedProfilesLock.Lock()
	if c.cachedProfiles == nil {
		c.cachedProfiles = make(map[string]*User)
	}
	c.cachedProfiles[u.MRI] = &cp
	c.cachedProfilesLock.Unlock()
	if u.DisplayName != "" {
		c.CacheDisplayName(u.MRI, u.DisplayName)
	}
}

func (c *Client) CachedUserProfile(mri string) *User {
	c.cachedProfilesLock.RLock()
	defer c.cachedProfilesLock.RUnlock()
	if u, ok := c.cachedProfiles[mri]; ok {
		cp := *u
		return &cp
	}
	return nil
}

func NewClient(cfg ClientConfig) (*Client, error) {
	// A personal login learns its MRI only from the authz response.
	if cfg.UserMRI == "" && !cfg.Personal {
		return nil, ErrTokenInvalid
	}
	if cfg.UserAgent == "" {
		cfg.UserAgent = "Mozilla/5.0 mautrix-teams"
	}
	ctx, cancel := context.WithCancel(context.Background())
	c := &Client{
		cfg:             cfg,
		http:            &http.Client{Timeout: 60 * time.Second, Transport: cfg.Transport},
		log:             cfg.Logger.With().Str("component", "msteams").Logger(),
		events:          make(chan Event, 256),
		incoming:        make(chan *IncomingCall, 4),
		resyncNeeded:    make(chan struct{}, 1),
		calendarChanged: make(chan struct{}, 1),
		skype:           &Token{Value: cfg.SkypeToken},
		auth:            &Token{Value: cfg.AuthToken},
		refresh:         cfg.RefreshToken,
		chatSvcBase:     firstNonEmpty(cfg.Endpoints.ChatSvcBase, DefaultChatSvcBase),
		mtBase:          firstNonEmpty(cfg.Endpoints.MTBase, DefaultMTBase),
		stopCtx:         ctx,
		stopCancel:      cancel,

		credentialsRefused: make(chan error, 1),
		trouterWait:        time.After,
		trouterNow:         time.Now,
		trouterTicks:       newTicks,
		refusedScopes:      make(map[string]bool),
		refusedSharePoint:  make(map[string]bool),
		redirectPairs:      make(map[[2]string]struct{}),
	}
	c.http.CheckRedirect = c.checkRedirect
	if cfg.TrouterEndpointID != "" {
		c.trouterEndpoint.Store(&cfg.TrouterEndpointID)
	}
	return c, nil
}

func (c *Client) checkRedirect(req *http.Request, via []*http.Request) error {
	if len(via) >= 10 {
		return ErrRedirectLoop
	}
	if len(via) == 0 {
		return nil
	}
	prev := via[len(via)-1].URL
	if prev.Scheme == "https" && req.URL.Scheme != "https" {
		return fmt.Errorf("%w: to %s://%s", ErrHTTPRedirect, req.URL.Scheme, req.URL.Host)
	}
	if from, to := strings.ToLower(prev.Hostname()), strings.ToLower(req.URL.Hostname()); from != to {
		c.noteRedirect(from, to)
	}
	return nil
}

const maxRedirectPairs = 64

func (c *Client) noteRedirect(from, to string) {
	pair := [2]string{from, to}
	c.redirectLock.Lock()
	defer c.redirectLock.Unlock()
	if _, seen := c.redirectPairs[pair]; seen || len(c.redirectPairs) >= maxRedirectPairs {
		return
	}
	c.redirectPairs[pair] = struct{}{}
	c.log.Warn().Str("from_host", from).Str("to_host", to).Msg("Request redirected to another host")
	if len(c.redirectPairs) == maxRedirectPairs {
		c.log.Warn().Int("pairs", maxRedirectPairs).Msg("Logged as many redirect host pairs as are kept; logging no more")
	}
}

func (c *Client) Connect(ctx context.Context) error {
	if c.refused.Load() {
		return ErrTokenInvalid
	}
	c.tokenLock.RLock()
	hasAuth := c.auth != nil && c.auth.Value != ""
	hasSkype := c.skype != nil && c.skype.Value != ""
	hasRefresh := c.refresh != ""
	c.tokenLock.RUnlock()
	if !hasAuth && !hasSkype && !hasRefresh {
		return ErrUnauthorized
	}

	if err := c.refreshAllTokens(ctx); err != nil {
		return fmt.Errorf("refresh tokens: %w", err)
	}
	if err := c.startTrouter(ctx); err != nil {
		return fmt.Errorf("%w: %w", ErrTrouterStart, err)
	}
	c.connected.Store(true)
	return nil
}

func (c *Client) refreshAllTokens(ctx context.Context) error {
	err := c.RefreshSkypeToken(ctx)
	if err == nil {
		return nil
	}
	c.log.Debug().Err(err).Msg("Skype token refresh failed; trying AAD refresh-token grant")

	c.tokenLock.RLock()
	hasRefresh := c.refresh != ""
	c.tokenLock.RUnlock()
	if !hasRefresh {
		return fmt.Errorf("skype refresh: %w (and no refresh_token to recover)", err)
	}
	if err := c.RefreshAuthToken(ctx); err != nil {
		return fmt.Errorf("aad refresh: %w", err)
	}
	if err := c.RefreshSkypeToken(ctx); err != nil {
		return fmt.Errorf("skype refresh after aad refresh: %w", err)
	}
	return nil
}

func (c *Client) Close() error {
	c.closeOnce.Do(func() {
		c.stopCancel()
		c.connected.Store(false)
		c.closed.Store(true)
		c.wg.Wait()
		close(c.events)
	})
	return nil
}

func (c *Client) IsLoggedIn() bool {
	return c.connected.Load() && !c.closed.Load()
}

func (c *Client) Events() <-chan Event {
	return c.events
}

func (c *Client) ResyncNeeded() <-chan struct{} {
	return c.resyncNeeded
}

func newTicks(d time.Duration) (<-chan time.Time, func()) {
	t := time.NewTicker(d)
	return t.C, t.Stop
}

// requestResync asks the connector for one chat resync; one still pending covers this request.
func (c *Client) requestResync() {
	select {
	case c.resyncNeeded <- struct{}{}:
	default:
	}
}

func (c *Client) CredentialsRefused() <-chan error {
	return c.credentialsRefused
}

func (c *Client) refuseCredentials(why error) {
	if c.refused.CompareAndSwap(false, true) {
		c.connected.Store(false)
		c.stopCancel()
		c.credentialsRefused <- why
	}
}

func (c *Client) CalendarChanged() <-chan struct{} {
	return c.calendarChanged
}

func (c *Client) UserMRI() string {
	return c.cfg.UserMRI
}

func (c *Client) TenantID() string {
	return c.cfg.TenantID
}
