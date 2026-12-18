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
	"crypto/sha256"
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"maps"
	"net/http"
	"net/http/httptest"
	"net/url"
	"strings"
	"sync"
	"testing"
	"testing/iotest"

	"github.com/rs/zerolog"
)

func TestRefreshSkypeTokenSuccess(t *testing.T) {
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if got := r.Header.Get("Authorization"); got != "Bearer aad-access" {
			t.Errorf("authz missing bearer: %q", got)
		}
		if got := r.Header.Get("Accept"); got != "application/json; ver=1.0" {
			t.Errorf("authz wrong accept: %q", got)
		}
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(`{"tokens":{"skypeToken":"skype-new","expiresIn":3600},"region":"emea"}`))
	}))
	t.Cleanup(srv.Close)

	c, err := NewClient(ClientConfig{
		UserMRI:   "8:orgid:test",
		AuthToken: "aad-access",
		Logger:    zerolog.Nop(),
	})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })

	// Point RefreshSkypeToken at the test server by overriding the personal
	// URL via the package-level helper seam below.
	c.authzURLForTest = srv.URL

	if err := c.RefreshSkypeToken(context.Background()); err != nil {
		t.Fatalf("RefreshSkypeToken: %v", err)
	}
	_, skype := c.SnapshotTokens()
	if skype == nil || skype.Value != "skype-new" {
		t.Errorf("skype token not stored: %+v", skype)
	}
	if skype.Expired() {
		t.Error("fresh skype token should not be expired")
	}
}

func TestRefreshSkypeTokenNoAuth(t *testing.T) {
	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:x", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })
	if err := c.RefreshSkypeToken(context.Background()); !errors.Is(err, ErrUnauthorized) {
		t.Errorf("expected ErrUnauthorized, got %v", err)
	}
}

func TestRefreshAuthTokenInvalidGrant(t *testing.T) {
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json")
		w.WriteHeader(http.StatusBadRequest)
		_, _ = w.Write([]byte(`{"error":"invalid_grant","error_description":"refresh token expired"}`))
	}))
	t.Cleanup(srv.Close)

	c, err := NewClient(ClientConfig{
		UserMRI:      "8:orgid:test",
		TenantID:     "tenant",
		RefreshToken: "stale",
		Logger:       zerolog.Nop(),
	})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.tokenEndpointForTest = srv.URL

	if err := c.RefreshAuthToken(context.Background()); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("expected ErrTokenInvalid, got %v", err)
	}
}

func TestRefreshGraphTokenLargeResponse(t *testing.T) {
	scope := strings.Repeat("https://graph.microsoft.com/Files.ReadWrite.All ", 400)
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json")
		_ = json.NewEncoder(w).Encode(map[string]any{"access_token": "graph-access", "expires_in": 3600, "scope": scope})
	}))
	t.Cleanup(srv.Close)

	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:test", TenantID: "tenant", RefreshToken: "refresh", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.tokenEndpointForTest = srv.URL

	token, err := c.scopedToken(context.Background(), &c.graphAuth, c.RefreshGraphToken)
	if err != nil || token != "graph-access" {
		t.Fatalf("got %q, %v", token, err)
	}
}

func TestDoJSONRetryAfter401(t *testing.T) {
	callsAuthz := 0
	authzSrv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		callsAuthz++
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(`{"tokens":{"skypeToken":"fresh","expiresIn":3600}}`))
	}))
	t.Cleanup(authzSrv.Close)

	callsAPI := 0
	apiSrv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		callsAPI++
		if callsAPI == 1 {
			w.WriteHeader(http.StatusUnauthorized)
			return
		}
		if got := r.Header.Get("Authentication"); got != "skypetoken=fresh" {
			t.Errorf("retry did not use fresh token: %q", got)
		}
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(`{"ok":true}`))
	}))
	t.Cleanup(apiSrv.Close)

	c, err := NewClient(ClientConfig{
		UserMRI:    "8:orgid:test",
		AuthToken:  "aad-access",
		SkypeToken: "stale",
		Logger:     zerolog.Nop(),
	})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.authzURLForTest = authzSrv.URL

	var out struct {
		OK bool `json:"ok"`
	}
	if err := c.doJSON(context.Background(), "GET", apiSrv.URL, AuthSkype, nil, &out); err != nil {
		t.Fatalf("doJSON: %v", err)
	}
	if !out.OK {
		t.Error("retried response not parsed")
	}
	if callsAPI != 2 {
		t.Errorf("api called %d times, want 2", callsAPI)
	}
	if callsAuthz != 1 {
		t.Errorf("authz called %d times, want 1", callsAuthz)
	}
}

// Shaped like the consumer authz response of the personal account capture.
const consumerAuthzResponse = `{"skypeToken":{"skypetoken":"skype-consumer","expiresIn":28799,"skypeid":"live:.cid.0123456789abcdef","isBusinessTenant":false},
	"regionGtms":{"chatService":"https://msgapi.teams.live.com","chatServiceAfd":"https://teams.live.com/api/chatsvc/consumer",
	"middleTier":"https://teams.live.com/api/mt","authSvcEndpointMetadata":{"endpointUrl":"https://teams.live.com/api/auth","tokenScopes":["x"]}},
	"regionSettings":{"isFederationEnabled":true}}`

func TestPersonalSkypeToken(t *testing.T) {
	tokens := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		_ = r.ParseForm()
		if r.Form.Get("client_id") != PersonalOAuthClientID || r.Form.Get("scope") != personalSkypeTokenScope {
			t.Errorf("refresh form: %v", r.Form)
		}
		_ = json.NewEncoder(w).Encode(map[string]any{"access_token": "mbi-access", "expires_in": 3600})
	}))
	t.Cleanup(tokens.Close)
	authz := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if got := r.Header.Get("Authorization"); got != "Bearer mbi-access" {
			t.Errorf("authz bearer: %q", got)
		}
		_, _ = w.Write([]byte(consumerAuthzResponse))
	}))
	t.Cleanup(authz.Close)
	c, err := NewClient(ClientConfig{Personal: true, RefreshToken: "refresh", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.tokenEndpointForTest, c.authzURLForTest = tokens.URL, authz.URL

	if err := c.RefreshSkypeToken(context.Background()); err != nil {
		t.Fatal(err)
	}
	if _, skype := c.SnapshotTokens(); skype == nil || skype.Value != "skype-consumer" {
		t.Errorf("skype token = %+v", skype)
	}
	if c.SkypeID() != "live:.cid.0123456789abcdef" || c.ChatSvcBase() != "https://teams.live.com/api/chatsvc/consumer" || c.mtBaseURL() != "https://teams.live.com/api/mt" {
		t.Errorf("skype id %q, chat %q, mt %q", c.SkypeID(), c.ChatSvcBase(), c.mtBaseURL())
	}
}

func TestRefusedSharePointScopesAreCapped(t *testing.T) {
	var mu sync.Mutex
	posts := map[string]int{}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		mu.Lock()
		posts[r.PostFormValue("scope")]++
		mu.Unlock()
		w.Header().Set("Content-Type", "application/json")
		w.WriteHeader(http.StatusBadRequest)
		_, _ = w.Write([]byte(`{"error":"invalid_grant","error_description":"consent required"}`))
	}))
	t.Cleanup(srv.Close)
	c := newTestClient(t)
	c.tokenEndpointForTest, c.refresh = srv.URL, "refresh-value"
	ctx := context.Background()
	want := map[string]int{csaOAuthScope: 1}
	for i := range maxRefusedSharePoint + 1 {
		host := fmt.Sprintf("site%d.example.invalid", i)
		for range 2 {
			if err := c.RefreshSharePointToken(ctx, host); !errors.Is(err, ErrTokenInvalid) {
				t.Fatalf("SharePoint host %s: %v, want ErrTokenInvalid", host, err)
			}
		}
		want["https://"+host+"/.default offline_access"] = 1
		if i == maxRefusedSharePoint {
			want["https://"+host+"/.default offline_access"] = 2
		}
	}
	for range 2 {
		if err := c.RefreshCsaToken(ctx); !errors.Is(err, ErrTokenInvalid) {
			t.Errorf("refused csa scope: %v, want ErrTokenInvalid", err)
		}
	}
	mu.Lock()
	defer mu.Unlock()
	if !maps.Equal(posts, want) {
		t.Errorf("posts per scope %v, want each of the first %d SharePoint scopes and the csa scope once, the SharePoint one past the cap on each call", posts, maxRefusedSharePoint)
	}
}

func TestRefusedResourceScopeIsAskedOnce(t *testing.T) {
	var mu sync.Mutex
	posts := map[string]int{}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		scope := r.PostFormValue("scope")
		mu.Lock()
		posts[scope]++
		mu.Unlock()
		w.Header().Set("Content-Type", "application/json")
		if scope == csaOAuthScope {
			w.WriteHeader(http.StatusBadRequest)
			_, _ = w.Write([]byte(`{"error":"invalid_grant","error_description":"consent required"}`))
			return
		}
		_, _ = w.Write([]byte(`{"access_token":"access-new","expires_in":3600}`))
	}))
	t.Cleanup(srv.Close)
	c := newTestClient(t)
	c.tokenEndpointForTest, c.refresh = srv.URL, "refresh-value"
	c.connected.Store(true)
	ctx := context.Background()

	for range 2 {
		if err := c.RefreshCsaToken(ctx); !errors.Is(err, ErrTokenInvalid) {
			t.Errorf("refused scope: %v, want ErrTokenInvalid", err)
		}
	}
	if err := c.RefreshSearchToken(ctx); err != nil {
		t.Errorf("another scope after the refusal: %v", err)
	}
	if err := c.RefreshAuthToken(ctx); err != nil {
		t.Errorf("the login's scope after the refusal: %v", err)
	}
	mu.Lock()
	defer mu.Unlock()
	if want := map[string]int{csaOAuthScope: 1, searchOAuthScope: 1, workOAuthScope: 1}; !maps.Equal(posts, want) {
		t.Errorf("posts per scope %v, want %v", posts, want)
	}
	select {
	case err := <-c.CredentialsRefused():
		t.Errorf("a resource scope's refusal ended the login: %v", err)
	default:
	}
	if !c.IsLoggedIn() {
		t.Error("a resource scope's refusal logged the client out")
	}
}

func TestAuthCodeURLCarriesItsChallengeAndState(t *testing.T) {
	sum := sha256.Sum256([]byte("verifier-value"))
	for _, tc := range []struct {
		personal              bool
		tenant, client, scope string
	}{
		{false, "organizations", WorkOAuthClientID, workOAuthScope},
		{true, "consumers", PersonalOAuthClientID, personalOAuthScope},
	} {
		u, err := url.Parse(AuthCodeURL("", tc.personal, "verifier-value", "state-value"))
		if err != nil {
			t.Fatal(err)
		}
		if u.Scheme != "https" || u.Host != authCodeRedirectHost || u.Path != "/"+tc.tenant+"/oauth2/v2.0/authorize" {
			t.Errorf("personal %v: authorize endpoint %s://%s%s", tc.personal, u.Scheme, u.Host, u.Path)
		}
		q := u.Query()
		for _, kv := range [][2]string{
			{"client_id", tc.client}, {"response_type", "code"}, {"redirect_uri", authCodeRedirectURI}, {"scope", tc.scope},
			{"code_challenge", base64.RawURLEncoding.EncodeToString(sum[:])}, {"code_challenge_method", "S256"}, {"state", "state-value"},
		} {
			if got := q.Get(kv[0]); got != kv[1] {
				t.Errorf("personal %v: %s = %q, want %q", tc.personal, kv[0], got, kv[1])
			}
		}
		if strings.Contains(u.String(), "verifier-value") {
			t.Errorf("personal %v: the verifier is in the sign-in URL", tc.personal)
		}
	}
}

func TestRandomURLTokenIsAVerifierOfItsOwn(t *testing.T) {
	a, errA := RandomURLToken()
	b, errB := RandomURLToken()
	if errA != nil || errB != nil {
		t.Fatal(errA, errB)
	}
	// RFC 7636 4.1: 43 to 128 characters of [A-Z] / [a-z] / [0-9] / "-" / "." / "_" / "~".
	if len(a) != 64 || a == b || strings.Trim(a, "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~") != "" {
		t.Errorf("tokens %q and %q", a, b)
	}
}

func TestCodeFromRedirectRefusesWhatIsNotItsPage(t *testing.T) {
	const state = "state-1"
	page := authCodeRedirectURI + "?code=the-code&state=" + state
	if code, err := CodeFromRedirect(" "+page+"\n", state); err != nil || code != "the-code" {
		t.Fatalf("its own page: code %q, %v", code, err)
	}
	texts := map[string]string{
		"size": "empty or over 8192 bytes", "page": "not the address", "scheme": "does not start with https://",
		"fragment": "after # instead of ?", "state": "another sign-in attempt", "code": "holds no code",
	}
	for _, tc := range []struct{ name, pasted, state, reason string }{
		{"empty", " \n", state, "size"},
		{"too long", page + "&pad=" + strings.Repeat("a", maxRedirectPaste), state, "size"},
		{"plain http", "http://" + authCodeRedirectHost + authCodeRedirectPath + "?code=c&state=" + state, state, "scheme"},
		{"another host", "https://login.example.invalid" + authCodeRedirectPath + "?code=c&state=" + state, state, "page"},
		{"the host as a user part", "https://" + authCodeRedirectHost + "@login.example.invalid" + authCodeRedirectPath + "?code=c&state=" + state, state, "page"},
		{"a user part on the host", "https://someone@" + authCodeRedirectHost + authCodeRedirectPath + "?code=c&state=" + state, state, "page"},
		{"another path", "https://" + authCodeRedirectHost + "/common/oauth2/authorize?code=c&state=" + state, state, "page"},
		{"cut", "https://" + authCodeRedirectHost + "/common/oau", state, "page"},
		{"bytes url.Parse refuses", page + "\x7f", state, "page"},
		{"the address in another host's query", "https://login.example.invalid/?next=" + page, state, "page"},
		{"the address after a letter", "x" + page, state, "page"},
		{"the address escaped inside another", "https://login.example.invalid/?next=" + url.QueryEscape(page), state, "page"},
		{"no code", authCodeRedirectURI + "?state=" + state, state, "code"},
		{"another attempt's state", authCodeRedirectURI + "?code=c&state=state-2", state, "state"},
		{"a stale address before this attempt's", authCodeRedirectURI + "?code=old&state=state-0 " + page, state, "state"},
		{"no state", authCodeRedirectURI + "?code=c", state, "state"},
		{"a login never started", authCodeRedirectURI + "?code=c&state=", "", "state"},
		{"a fragment instead of a query", authCodeRedirectURI + "#code=c&state=" + state, state, "fragment"},
		{"a fragment in a sentence", "it says " + authCodeRedirectURI + "#code=c&state=" + state + " here", state, "fragment"},
		{"a query and a fragment", authCodeRedirectURI + "?x=1#code=c&state=" + state, state, "state"},
	} {
		code, err := CodeFromRedirect(tc.pasted, tc.state)
		var refused *PasteRefusedError
		if !errors.As(err, &refused) || code != "" || refused.Reason != tc.reason || !strings.Contains(err.Error(), texts[tc.reason]) {
			t.Errorf("%s: code %q, error %v, want reason %s", tc.name, code, err, tc.reason)
		} else if strings.Contains(err.Error(), "code=") || strings.Contains(err.Error(), "state=") || strings.Contains(err.Error(), "example") {
			t.Errorf("%s: the error repeats the paste: %v", tc.name, err)
		}
	}
	_, err := CodeFromRedirect(authCodeRedirectURI+"?error=access_denied&error_description=AADSTS50020%3A+User+account+alice%40example.org&state="+state, state)
	var refused *SignInRefusedError
	if !errors.As(err, &refused) || refused.Name != "access_denied" || refused.Code != "AADSTS50020" ||
		err.Error() != "sign-in refused by Microsoft: access_denied (AADSTS50020)" {
		t.Errorf("Microsoft's refusal: %v", err)
	}
}

func TestCodeFromRedirectFindsTheAddressInAPaste(t *testing.T) {
	const state = "state-1"
	page := authCodeRedirectURI + "?code=the-code&state=" + state
	for _, tc := range []struct{ name, pasted string }{
		{"bare", page},
		{"surrounding whitespace", " \n\t" + page + "\n "},
		{"a reply's quote above it", "> <@bot:example.org> Open the link and paste the address here\n\n" + page},
		{"in a sentence", "here it is: " + page + " thanks"},
		{"in angle brackets", "<" + page + ">"},
		{"a Markdown link's target", "[the address](" + page + ")"},
		{"a Markdown link's text and target", "[" + page + "](" + page + ")"},
		{"in parentheses", "(" + page + ")"},
		{"in double quotes", `"` + page + `"`},
		{"in single quotes", "'" + page + "'"},
		{"no scheme", authCodeRedirectHost + authCodeRedirectPath + "?code=the-code&state=" + state},
		{"another host's address before it", "https://login.example.invalid/x " + page},
		{"two of them, this attempt's first", page + " " + authCodeRedirectURI + "?code=old&state=state-0"},
	} {
		if code, err := CodeFromRedirect(tc.pasted, state); err != nil || code != "the-code" {
			t.Errorf("%s: code %q, %v", tc.name, code, err)
		}
	}
}

func TestSignInRefusedKeepsOnlyTheNameAndCode(t *testing.T) {
	for _, tc := range []struct{ name, description, want string }{
		{"access_denied", "AADSTS65004: User declined", "access_denied (AADSTS65004)"},
		{"invalid_grant", "", "invalid_grant"},
		{"invalid_grant", "no code here", "invalid_grant"},
		{"Bad Name", "AADSTS50020: User account alice@example.org", "other (AADSTS50020)"},
		{"", "", "other"},
		{"access_denied\nstep=complete", "", "other"},
		{strings.Repeat("a", 64), "", strings.Repeat("a", 64)},
		{strings.Repeat("a", 65), "", "other"},
		{"server_error", "AADSTS" + strings.Repeat("7", 12), "server_error (AADSTS777777777)"},
	} {
		if got := signInRefused(tc.name, tc.description).Error(); got != "sign-in refused by Microsoft: "+tc.want {
			t.Errorf("signInRefused(%q, %q) = %q, want %q", tc.name, tc.description, got, tc.want)
		}
	}
}

func TestExchangeAuthCodeChecksTheAnswer(t *testing.T) {
	const good = `{"access_token":"a","refresh_token":"r","id_token":"i","token_type":"Bearer","expires_in":3600}`
	var sent url.Values
	answer := func(body io.Reader) *http.Client {
		return &http.Client{Transport: roundTripFunc(func(r *http.Request) (*http.Response, error) {
			raw, err := io.ReadAll(r.Body)
			if err != nil {
				return nil, err
			}
			if sent, err = url.ParseQuery(string(raw)); err != nil {
				return nil, err
			}
			if r.URL.String() != "https://"+authCodeRedirectHost+"/organizations/oauth2/v2.0/token" {
				t.Errorf("token endpoint %s", r.URL)
			}
			return &http.Response{StatusCode: http.StatusOK, Header: http.Header{}, Body: io.NopCloser(body)}, nil
		})}
	}
	tok, err := ExchangeAuthCode(context.Background(), answer(strings.NewReader(good)), "", false, "the-code", "the-verifier")
	if err != nil || tok.AccessToken != "a" || tok.RefreshToken != "r" || tok.IDToken != "i" {
		t.Fatalf("good answer: %+v, %v", tok, err)
	}
	for _, kv := range [][2]string{
		{"grant_type", "authorization_code"}, {"code", "the-code"}, {"code_verifier", "the-verifier"},
		{"redirect_uri", authCodeRedirectURI}, {"client_id", WorkOAuthClientID}, {"scope", workOAuthScope},
	} {
		if got := sent.Get(kv[0]); got != kv[1] {
			t.Errorf("sent %s = %q, want %q", kv[0], got, kv[1])
		}
	}
	for _, tc := range []struct {
		name string
		body io.Reader
		want string
	}{
		{"refusal", strings.NewReader(`{"error":"invalid_grant","error_description":"AADSTS50020: User account alice@example.org"}`), "sign-in refused by Microsoft: invalid_grant (AADSTS50020)"},
		{"no access token", strings.NewReader(`{"refresh_token":"r","id_token":"i","token_type":"Bearer","expires_in":3600}`), "lacks"},
		{"no refresh token", strings.NewReader(`{"access_token":"a","id_token":"i","token_type":"Bearer","expires_in":3600}`), "lacks"},
		{"no id token", strings.NewReader(`{"access_token":"a","refresh_token":"r","token_type":"Bearer","expires_in":3600}`), "lacks"},
		{"another token type", strings.NewReader(`{"access_token":"a","refresh_token":"r","id_token":"i","token_type":"pop","expires_in":3600}`), "not Bearer"},
		{"no lifetime", strings.NewReader(`{"access_token":"a","refresh_token":"r","id_token":"i","token_type":"Bearer"}`), "lifetime 0 s"},
		{"a negative lifetime", strings.NewReader(`{"access_token":"a","refresh_token":"r","id_token":"i","token_type":"Bearer","expires_in":-1}`), "lifetime -1 s"},
		{"a lifetime past a day", strings.NewReader(`{"access_token":"a","refresh_token":"r","id_token":"i","token_type":"Bearer","expires_in":86401}`), "lifetime 86401 s"},
		{"a cut answer", strings.NewReader(good[:len(good)/2]), "decode token response"},
		{"an oversize answer", strings.NewReader(`{"access_token":"` + strings.Repeat("a", tokenResponseLimit) + `"}`), "over 1048576 bytes"},
		{"a read that fails", io.MultiReader(strings.NewReader(`{"access`), iotest.ErrReader(errors.New("connection reset"))), "read token response: connection reset"},
	} {
		tok, err := ExchangeAuthCode(context.Background(), answer(tc.body), "", false, "the-code", "the-verifier")
		if err == nil || tok != nil || !strings.Contains(err.Error(), tc.want) || strings.Contains(err.Error(), "alice") {
			t.Errorf("%s: %+v, error %v, want %q", tc.name, tok, err, tc.want)
		}
	}
}
