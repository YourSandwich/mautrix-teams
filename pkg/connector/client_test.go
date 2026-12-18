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
package connector

import (
	"context"
	"crypto/sha256"
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"net/url"
	"path/filepath"
	"slices"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"testing/synctest"
	"time"

	"github.com/coder/websocket"
	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/status"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

var (
	errUnanswered  = &url.Error{Op: "Post", URL: "https://login.example.invalid/token", Err: errors.New("connection refused")}
	errTrouterDown = fmt.Errorf("%w: register: trouter /v4/a: 503 busy", msteams.ErrTrouterStart)
	errRejected    = fmt.Errorf("refresh tokens: aad refresh: %w", msteams.ErrTokenInvalid)
)

type reconnectRun struct {
	results   []error
	attempts  int
	waits     []time.Duration
	states    []status.BridgeStateEvent
	onAttempt func()
	onWait    func() <-chan time.Time
	stop      context.CancelFunc
}

func (r *reconnectRun) connect(context.Context) error {
	r.attempts++
	if r.onAttempt != nil {
		r.onAttempt()
	}
	if r.attempts > len(r.results) {
		r.stop()
		return errors.New("an attempt the test did not script")
	}
	return r.results[r.attempts-1]
}

func (r *reconnectRun) after(d time.Duration) <-chan time.Time {
	r.waits = append(r.waits, d)
	if r.onWait != nil {
		return r.onWait()
	}
	fired := make(chan time.Time, 1)
	fired <- time.Time{}
	return fired
}

func (r *reconnectRun) run(ctx context.Context, first error) bool {
	ctx, r.stop = context.WithCancel(ctx)
	defer r.stop()
	return reconnect(ctx, first, r.connect, func(s status.BridgeState) { r.states = append(r.states, s.StateEvent) }, r.after)
}

func TestReconnectRetriesTransientFailures(t *testing.T) {
	r := &reconnectRun{results: []error{errTrouterDown, nil}}
	if !r.run(context.Background(), errUnanswered) {
		t.Fatal("not connected after the second retry succeeded")
	}
	transient := status.StateTransientDisconnect
	if r.attempts != 2 || !slices.Equal(r.waits, []time.Duration{5 * time.Second, 10 * time.Second}) ||
		!slices.Equal(r.states, []status.BridgeStateEvent{transient, transient}) {
		t.Errorf("attempts %d, waits %v, states %v; want 2, [5s 10s], two transient disconnects", r.attempts, r.waits, r.states)
	}
}

func TestReconnectWaitDoublesToItsCap(t *testing.T) {
	r := &reconnectRun{results: append(slices.Repeat([]error{errTrouterDown}, 8), nil)}
	if !r.run(context.Background(), errTrouterDown) {
		t.Fatal("not connected after the last attempt succeeded")
	}
	s, m := time.Second, time.Minute
	want := []time.Duration{5 * s, 10 * s, 20 * s, 40 * s, 80 * s, 160 * s, 5 * m, 5 * m, 5 * m}
	if r.attempts != 9 || !slices.Equal(r.waits, want) {
		t.Errorf("attempts %d, waits %v; want 9, %v", r.attempts, r.waits, want)
	}
}

func TestReconnectStopsOnRejectedCredentials(t *testing.T) {
	for _, tc := range []struct {
		name     string
		first    error
		results  []error
		attempts int
	}{
		{"refresh token refused", errRejected, nil, 0},
		{"no way to refresh", fmt.Errorf("refresh tokens: skype refresh: %w (and no refresh_token to recover)", msteams.ErrTokenExpired), nil, 0},
		{"no tokens", msteams.ErrUnauthorized, nil, 0},
		{"refused while Trouter starts", fmt.Errorf("%w: register: refresh skype for trouter: %w", msteams.ErrTrouterStart, msteams.ErrTokenInvalid), nil, 0},
		{"refused on a retry", errUnanswered, []error{errRejected}, 1},
	} {
		t.Run(tc.name, func(t *testing.T) {
			r := &reconnectRun{results: tc.results}
			if r.run(context.Background(), tc.first) {
				t.Fatal("connected with rejected credentials")
			}
			if r.attempts != tc.attempts || len(r.waits) != tc.attempts || r.states[len(r.states)-1] != status.StateBadCredentials {
				t.Errorf("attempts %d, waits %v, states %v; want %d attempts, then bad credentials", r.attempts, r.waits, r.states, tc.attempts)
			}
		})
	}
}

func TestReconnectLeavesOtherErrorsAsBefore(t *testing.T) {
	r := &reconnectRun{}
	if r.run(context.Background(), errors.New("refresh tokens: aad refresh: token endpoint: interaction_required: sign in again")) {
		t.Fatal("connected")
	}
	if r.attempts != 0 || len(r.waits) != 0 || !slices.Equal(r.states, []status.BridgeStateEvent{status.StateUnknownError}) {
		t.Errorf("attempts %d, waits %v, states %v; want none, none, one unknown error", r.attempts, r.waits, r.states)
	}
}

func TestReconnectStopsOnDisconnect(t *testing.T) {
	t.Run("while waiting", func(t *testing.T) {
		ctx, disconnect := context.WithCancel(context.Background())
		r := &reconnectRun{onWait: func() <-chan time.Time { disconnect(); return nil }}
		done := make(chan bool, 1)
		go func() { done <- r.run(ctx, errUnanswered) }()
		select {
		case connected := <-done:
			if connected || r.attempts != 0 {
				t.Errorf("connected %v after %d attempts; want neither", connected, r.attempts)
			}
		case <-time.After(10 * time.Second):
			t.Fatal("reconnect still waits after Disconnect")
		}
	})
	t.Run("while connecting", func(t *testing.T) {
		for _, result := range []error{&url.Error{Op: "Post", URL: "https://login.example.invalid/token", Err: context.Canceled}, nil} {
			ctx, disconnect := context.WithCancel(context.Background())
			r := &reconnectRun{results: []error{result}, onAttempt: disconnect}
			if r.run(ctx, errUnanswered) {
				t.Errorf("attempt returning %v: connected after Disconnect", result)
			}
			if r.attempts != 1 || !slices.Equal(r.states, []status.BridgeStateEvent{status.StateTransientDisconnect}) {
				t.Errorf("attempt returning %v: attempts %d, states %v; want 1 and the first transient disconnect only", result, r.attempts, r.states)
			}
		}
	})
}

func newOfflineClient(t *testing.T) (*TeamsClient, *msteams.Client) {
	t.Helper()
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000a", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	return &TeamsClient{Client: teams, UserLogin: &bridgev2.UserLogin{UserLogin: &database.UserLogin{ID: "login"}}}, teams
}

func firesAtOnce(time.Duration) <-chan time.Time {
	fired := make(chan time.Time, 1)
	fired <- time.Time{}
	return fired
}

func startsNothing(context.Context) {}

func TestDisconnectWaitsForAnAttemptToConnect(t *testing.T) {
	synctest.Test(t, func(t *testing.T) {
		client, teams := newOfflineClient(t)
		running, release := make(chan struct{}), make(chan struct{})
		attempts, closedFirst := 0, false
		attempt := func(ctx context.Context) error {
			if attempts++; attempts == 1 {
				return errUnanswered
			}
			close(running)
			<-ctx.Done()
			<-release
			select {
			case _, open := <-teams.Events():
				closedFirst = !open
			default:
			}
			return nil
		}
		client.connect(attempt, firesAtOnce, startsNothing)
		<-running
		disconnected := make(chan struct{})
		go func() {
			client.Disconnect()
			close(disconnected)
		}()
		synctest.Wait()
		// Error, not Fatal: the attempt is released either way, so the bubble ends.
		select {
		case <-disconnected:
			t.Error("Disconnect returned while an attempt to connect still ran")
		default:
		}
		close(release)
		<-disconnected
		if closedFirst {
			t.Error("Disconnect closed the client before the attempt returned")
		}
	})
}

func TestAttemptSucceedingAtDisconnectStartsNothing(t *testing.T) {
	for _, retry := range []bool{false, true} {
		client, _ := newOfflineClient(t)
		running := make(chan struct{})
		attempts, starts := 0, 0
		attempt := func(ctx context.Context) error {
			if attempts++; retry && attempts == 1 {
				return errUnanswered
			}
			close(running)
			<-ctx.Done()
			return nil
		}
		connected := make(chan struct{})
		go func() {
			client.connect(attempt, firesAtOnce, func(context.Context) { starts++ })
			close(connected)
		}()
		<-running
		client.Disconnect()
		<-connected
		if starts != 0 {
			t.Errorf("retry %v: started %d times after Disconnect, want none", retry, starts)
		}
	}
}

func TestConnectAgainEndsTheEarlierAttempts(t *testing.T) {
	client, _ := newOfflineClient(t)
	t.Cleanup(client.Disconnect)
	var first context.Context
	connected := make(chan struct{})
	go func() {
		client.connect(func(ctx context.Context) error { first = ctx; return errUnanswered },
			func(time.Duration) <-chan time.Time { return nil }, startsNothing)
		close(connected)
	}()
	select {
	case <-connected:
	case <-time.After(10 * time.Second):
		t.Fatal("Connect waits for its retries")
	}
	client.connect(func(context.Context) error { return errors.New("not transient") }, firesAtOnce, startsNothing)
	if first.Err() == nil {
		t.Error("the earlier attempts to connect still run after a second Connect")
	}
}

func TestConnectAfterDisconnectDoesNothing(t *testing.T) {
	client, _ := newOfflineClient(t)
	client.Disconnect()
	attempts := 0
	client.connect(func(context.Context) error { attempts++; return nil }, firesAtOnce, startsNothing)
	if attempts != 0 {
		t.Errorf("%d attempts to connect after Disconnect, want none", attempts)
	}
}

func TestRefusalReportsBadCredentialsAndStopsTheLoops(t *testing.T) {
	client, _ := newOfflineClient(t)
	t.Cleanup(client.Disconnect)
	var loops context.Context
	client.connect(func(context.Context) error { return nil }, firesAtOnce, func(ctx context.Context) { loops = ctx })
	refused := make(chan error, 1)
	refused <- errRejected
	var states []status.BridgeStateEvent
	client.reportRefusal(loops, refused, func(s status.BridgeState) { states = append(states, s.StateEvent) })
	if !slices.Equal(states, []status.BridgeStateEvent{status.StateBadCredentials}) {
		t.Errorf("reported %v, want bad credentials once", states)
	}
	if loops.Err() == nil {
		t.Error("the login's loops still run after the refusal")
	}
}

type fakeTeams struct {
	authz               []int
	refuse, trouterDown bool
	tenant              string
	nAuthz, nTokens     atomic.Int32
	mu                  sync.Mutex
	others              []string
}

func (f *fakeTeams) ServeHTTP(w http.ResponseWriter, r *http.Request) {
	switch {
	case r.URL.Path == "/api/authsvc/v1.0/authz":
		status := http.StatusUnauthorized
		if n := int(f.nAuthz.Add(1)) - 1; n < len(f.authz) {
			status = f.authz[n]
		}
		if status != http.StatusOK {
			w.WriteHeader(status)
			return
		}
		_, _ = io.WriteString(w, `{"tokens":{"skypeToken":"skype-new","expiresIn":3600}}`)
	case strings.HasSuffix(r.URL.Path, "/oauth2/v2.0/token"):
		f.nTokens.Add(1)
		w.Header().Set("Content-Type", "application/json")
		if f.refuse {
			w.WriteHeader(http.StatusBadRequest)
			_, _ = io.WriteString(w, `{"error":"invalid_grant","error_description":"refresh token revoked"}`)
			return
		}
		_, _ = io.WriteString(w, `{"access_token":"aad-rotated","refresh_token":"refresh-rotated","expires_in":3600}`)
	case r.URL.Path == "/v4/a":
		if f.trouterDown {
			http.Error(w, "busy", http.StatusServiceUnavailable)
			return
		}
		_, _ = io.WriteString(w, `{"socketio":"https://trouter.example.invalid/","surl":"https://trouter.example.invalid/surl/"}`)
	case r.URL.Path == "/socket.io/1/":
		_, _ = io.WriteString(w, "session:40:40:websocket")
	case strings.HasPrefix(r.URL.Path, "/socket.io/1/websocket/"):
		conn, err := websocket.Accept(w, r, nil)
		if err != nil {
			return
		}
		<-conn.CloseRead(r.Context()).Done()
	case strings.HasSuffix(r.URL.Path, "/beta/users/tenants") && f.tenant != "":
		_ = json.NewEncoder(w).Encode([]msteams.Tenant{{TenantID: "00000000-0000-0000-0000-00000000000b", DisplayName: f.tenant}})
	default:
		f.mu.Lock()
		f.others = append(f.others, r.URL.Path)
		f.mu.Unlock()
		w.WriteHeader(http.StatusUnauthorized)
	}
}

func (f *fakeTeams) otherRequests() []string {
	f.mu.Lock()
	defer f.mu.Unlock()
	return slices.Clone(f.others)
}

type toFake struct{ addr string }

func (f toFake) RoundTrip(r *http.Request) (*http.Response, error) {
	r = r.Clone(r.Context())
	r.URL.Scheme, r.URL.Host = "http", f.addr
	return http.DefaultTransport.RoundTrip(r)
}

type statusSink struct {
	fakeMatrix
	states chan status.BridgeState
}

func (s statusSink) SendBridgeStatus(_ context.Context, state *status.BridgeState) error {
	s.states <- *state
	return nil
}

func newStoredLogin(t *testing.T, f *fakeTeams, meta *UserLoginMetadata) (*TeamsClient, *bridgev2.Bridge, <-chan status.BridgeState) {
	t.Helper()
	ctx := context.Background()
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	states := make(chan status.BridgeState, 16)
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{}, statusSink{states: states}, &TeamsConnector{}, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	if err = br.DB.User.Insert(ctx, &database.User{MXID: "@owner:example.com"}); err != nil {
		t.Fatal(err)
	}
	login := &database.UserLogin{ID: "login", UserMXID: "@owner:example.com", Metadata: meta}
	if err = br.DB.UserLogin.Insert(ctx, login); err != nil {
		t.Fatal(err)
	}
	srv := httptest.NewServer(f)
	t.Cleanup(srv.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000a",
		AuthToken: meta.AuthToken, RefreshToken: meta.RefreshToken, Transport: toFake{srv.Listener.Addr().String()}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	ul := &bridgev2.UserLogin{UserLogin: login, Bridge: br}
	ul.BridgeState = br.NewBridgeStateQueue(ul)
	t.Cleanup(ul.BridgeState.Destroy)
	client := &TeamsClient{Main: &TeamsConnector{}, Client: teams, UserLogin: ul, reactions: make(chan msteams.Event, reactionQueueSize)}
	ul.Client = client
	t.Cleanup(client.Disconnect)
	return client, br, states
}

func TestConnectReportsARefusalAfterStart(t *testing.T) {
	f := &fakeTeams{authz: []int{http.StatusOK}, refuse: true}
	client, _, states := newStoredLogin(t, f, &UserLoginMetadata{AuthToken: "aad-access", RefreshToken: "refresh-stored", TenantName: "Example Org"})
	client.Connect(context.Background())
	var got []status.BridgeStateEvent
	for !slices.Contains(got, status.StateBadCredentials) {
		select {
		case s := <-states:
			got = append(got, s.StateEvent)
			if s.StateEvent == status.StateBadCredentials && s.Error != "msteams-invalid-auth" {
				t.Errorf("bad credentials with error %q, want msteams-invalid-auth", s.Error)
			}
		case <-time.After(10 * time.Second):
			t.Fatalf("states %v and no bad credentials 10 s after the refusal", got)
		}
	}
	if !slices.Equal(got, []status.BridgeStateEvent{status.StateConnected, status.StateBadCredentials}) {
		t.Errorf("states %v, want connected, then bad credentials", got)
	}
	if n := f.nTokens.Load(); n != 1 {
		t.Errorf("the refresh token went out %d times, want once", n)
	}
}

func TestFailedAttemptStoresRotatedTokens(t *testing.T) {
	f := &fakeTeams{authz: []int{http.StatusUnauthorized, http.StatusOK}, trouterDown: true}
	client, br, _ := newStoredLogin(t, f, &UserLoginMetadata{AuthToken: "aad-access", RefreshToken: "refresh-stored"})
	client.Connect(context.Background())
	stored, err := br.DB.UserLogin.GetByID(context.Background(), "login")
	if err != nil {
		t.Fatal(err)
	}
	if got := stored.Metadata.(*UserLoginMetadata).RefreshToken; got != "refresh-rotated" {
		t.Errorf("stored refresh token %q after the failed attempt, want the rotated one", got)
	}
	if others := f.otherRequests(); len(others) != 0 {
		t.Errorf("the failed attempt also asked for %v", others)
	}
}

func TestConnectStoresTheTenantName(t *testing.T) {
	f := &fakeTeams{authz: []int{http.StatusOK}, refuse: true, tenant: "Example Org"}
	client, br, _ := newStoredLogin(t, f, &UserLoginMetadata{AuthToken: "aad-access", RefreshToken: "refresh-stored"})
	client.Connect(context.Background())
	stored, err := br.DB.UserLogin.GetByID(context.Background(), "login")
	if err != nil {
		t.Fatal(err)
	}
	if got := stored.Metadata.(*UserLoginMetadata).TenantName; got != "Example Org" {
		t.Errorf("stored tenant name %q after connecting, want Example Org", got)
	}
}

func TestLoginBuildsTheStoredIDShapes(t *testing.T) {
	const work = "8:orgid:00000000-0000-0000-0000-00000000000a"
	if got := workMRI("00000000-0000-0000-0000-00000000000a"); got != work {
		t.Errorf("work login ID %s, want %s", got, work)
	}
	for _, tc := range []struct{ skypeID, want string }{
		{"live:.cid.0123456789abcdef", "8:live:.cid.0123456789abcdef"},
		{"jane.doe", "8:jane.doe"},
	} {
		if got, err := personalMRI(tc.skypeID); err != nil || got != tc.want {
			t.Errorf("personal login ID %s (error %v), want %s", got, err, tc.want)
		}
	}
	for _, skypeID := range []string{"", "orgid:00000000-0000-0000-0000-00000000000a"} {
		if got, err := personalMRI(skypeID); err == nil {
			t.Errorf("personal login ID %s from skype id %q, want a refusal", got, skypeID)
		}
	}
}

func TestReconnectKeepsTheLoginsAccountKind(t *testing.T) {
	for _, tc := range []struct {
		mri      string
		personal bool
	}{
		{"8:orgid:00000000-0000-0000-0000-00000000000a", false},
		{"8:live:.cid.0123456789abcdef", true},
		{"8:jane.doe", true},
	} {
		login := &bridgev2.UserLogin{UserLogin: &database.UserLogin{
			ID: teamsid.MakeUserLoginID(tc.mri), Metadata: &UserLoginMetadata{UserMRI: tc.mri},
		}}
		if got := clientConfig(login).Personal; got != tc.personal {
			t.Errorf("login %s reconnects as personal %v, want %v", tc.mri, got, tc.personal)
		}
	}
}

func TestStoredMetadataRowsKeepTheirShape(t *testing.T) {
	for _, tc := range []struct {
		meta  any
		fresh func() any
		row   string
	}{
		{&UserLoginMetadata{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000a", SkypeToken: "skype", AuthToken: "aad"},
			func() any { return &UserLoginMetadata{} },
			`{"user_mri":"8:orgid:00000000-0000-0000-0000-00000000000a","skype_token":"skype","auth_token":"aad"}`},
		{&UserLoginMetadata{TenantID: "tenant", UserMRI: "8:jane.doe", DisplayName: "Jane Doe", SkypeToken: "skype", AuthToken: "aad",
			RefreshToken: "refresh", ChatSvcBase: "https://chat.example", TenantName: "Example Org", TrouterEndpointID: "endpoint"},
			func() any { return &UserLoginMetadata{} },
			`{"tenant_id":"tenant","user_mri":"8:jane.doe","display_name":"Jane Doe","skype_token":"skype","auth_token":"aad","refresh_token":"refresh","chat_svc_base":"https://chat.example","tenant_name":"Example Org","trouter_endpoint_id":"endpoint"}`},
		{&PortalMetadata{}, func() any { return &PortalMetadata{} }, `{}`},
		{&PortalMetadata{ChatType: "group", TeamID: "19:team@thread.tacv2", IsMuted: true, UpcomingNotice: "$notice", UpcomingText: "Standup"},
			func() any { return &PortalMetadata{} },
			`{"chat_type":"group","team_id":"19:team@thread.tacv2","is_muted":true,"upcoming_notice":"$notice","upcoming_text":"Standup"}`},
	} {
		if row, err := (dbutil.JSON{Data: tc.meta}).Value(); err != nil || row != tc.row {
			t.Errorf("stored row %v (%v), want %s", row, err, tc.row)
		}
		loaded := tc.fresh()
		if err := (dbutil.JSON{Data: loaded}).Scan(tc.row); err != nil {
			t.Fatalf("row %s: %v", tc.row, err)
		}
		if again, err := (dbutil.JSON{Data: loaded}).Value(); err != nil || again != tc.row {
			t.Errorf("row %s loads and stores again as %v (%v)", tc.row, again, err)
		}
	}
}

func TestLoginFlowsAndTenantStepKeepTheirText(t *testing.T) {
	var got []string
	for _, flow := range (&TeamsConnector{}).GetLoginFlows() {
		got = append(got, flow.Name.String())
	}
	if want := []string{"Work or school account", "Work or school account (specific organisation)", "Personal Microsoft account",
		"Work or school account (browser sign-in)", "Personal Microsoft account (browser sign-in)"}; !slices.Equal(got, want) {
		t.Errorf("login flows %q, want %q", got, want)
	}
	step, err := (&TeamsDeviceCodeLogin{askForTenant: true}).Start(context.Background())
	if err != nil {
		t.Fatal(err)
	}
	field := step.UserInputParams.Fields[0]
	if !strings.HasPrefix(step.Instructions.String(), "Enter the Azure tenant GUID") || field.Name.String() != "Tenant" || field.Description.String() != "Leave empty for `common`." {
		t.Errorf("tenant step %q, field %q: %q", step.Instructions, field.Name, field.Description)
	}
}

// commandRoom is the homeserver for a command run; message statuses go nowhere.
type commandRoom struct{ fakeMatrix }

func (commandRoom) SendMessageStatus(context.Context, *bridgev2.MessageStatus, *bridgev2.MessageStatusEventInfo) {
}

// sentByBot stands in for the bridge bot and keeps its replies and the events it redacted.
type sentByBot struct {
	bridgev2.MatrixAPI
	replies  []string
	redacted []id.EventID
}

func (b *sentByBot) GetMXID() id.UserID { return "@bot:example.org" }

func (b *sentByBot) SendMessage(_ context.Context, _ id.RoomID, _ event.Type, content *event.Content, _ *bridgev2.MatrixSendExtra) (*mautrix.RespSendEvent, error) {
	switch parsed := content.Parsed.(type) {
	case *event.RedactionEventContent:
		b.redacted = append(b.redacted, parsed.Redacts)
	case *event.MessageEventContent:
		b.replies = append(b.replies, parsed.Body)
	}
	return &mautrix.RespSendEvent{EventID: id.EventID(fmt.Sprintf("$bot%d", len(b.replies)+len(b.redacted)))}, nil
}

func TestBrowserSignInPasteIsRedactedFromTheRoom(t *testing.T) {
	ctx := context.Background()
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	perms := bridgeconfig.PermissionConfig{"*": &bridgeconfig.Permissions{Commands: true, Login: true}}
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{Permissions: perms}, commandRoom{}, &TeamsConnector{}, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	bot := &sentByBot{}
	br.Bot = bot
	user, err := br.GetUserByMXID(ctx, "@alice:example.org")
	if err != nil {
		t.Fatal(err)
	}
	const room = id.RoomID("!management:example.org")
	br.Commands.Handle(ctx, room, "$login", user, "login "+LoginFlowIDAuthCode, "")
	const paste = "https://login.microsoftonline.com/common/oauth2/nativeclient?code=pasted-code&state=another-attempt"
	br.Commands.Handle(ctx, room, "$paste", user, paste, "")
	if !slices.Equal(bot.redacted, []id.EventID{"$paste"}) {
		t.Errorf("redacted %q, want the paste's event $paste", bot.redacted)
	}
	if len(bot.replies) == 0 || !strings.Contains(bot.replies[len(bot.replies)-1], "another sign-in attempt") {
		t.Errorf("the paste did not reach the login: replies %q", bot.replies)
	}
	for _, reply := range bot.replies {
		if strings.Contains(reply, "pasted-code") {
			t.Errorf("a reply repeats the pasted code: %q", reply)
		}
	}
}

func TestBrowserSignInStartBindsItsStateAndKeepsTheVerifier(t *testing.T) {
	l := &TeamsAuthCodeLogin{}
	step, err := l.Start(context.Background())
	if err != nil {
		t.Fatal(err)
	}
	instructions := step.Instructions.String()
	sum := sha256.Sum256([]byte(l.verifier))
	if l.state == "" || l.verifier == "" || !strings.Contains(instructions, "state="+l.state) ||
		!strings.Contains(instructions, "code_challenge="+base64.RawURLEncoding.EncodeToString(sum[:])) || strings.Contains(instructions, l.verifier) {
		t.Errorf("instructions %q for state %q", instructions, l.state)
	}
	if f := step.UserInputParams.Fields; len(f) != 1 || f[0].Type != bridgev2.LoginInputFieldTypeToken {
		t.Errorf("fields %+v, want one token field, which bridgev2 redacts", f)
	}
}

func TestBrowserSignInRefusalsSayHowToStartOver(t *testing.T) {
	const page = "https://login.microsoftonline.com/common/oauth2/nativeclient"
	for _, personal := range []bool{false, true} {
		flow := "`login auth_code`"
		if personal {
			flow = "`login auth_code_personal`"
		}
		for _, tc := range []struct{ name, pasted, why, logged string }{
			{"an empty paste", " ", "empty or over", `"reason":"size"`},
			{"another page", "https://login.example.invalid/pasted-marker?code=pasted-marker", "not the address", `"reason":"page"`},
			{"another scheme", "http://login.microsoftonline.com/common/oauth2/nativeclient?code=pasted-marker", "does not start with https://", `"reason":"scheme"`},
			{"a fragment", page + "#code=pasted-marker&state=state-of-the-attempt", "after # instead of ?", `"reason":"fragment"`},
			{"another attempt", page + "?code=pasted-marker&state=pasted-marker", "another sign-in attempt", `"reason":"state"`},
			{"no code", page + "?state=state-of-the-attempt", "holds no code", `"reason":"code"`},
			{"Microsoft's refusal", page + "?error=access_denied&state=state-of-the-attempt", "access_denied", `"ms_error":"access_denied"`},
		} {
			var logged strings.Builder
			l := &TeamsAuthCodeLogin{User: &bridgev2.User{Log: zerolog.New(&logged)}, personal: personal, state: "state-of-the-attempt", verifier: "v"}
			_, err := l.SubmitUserInput(context.Background(), map[string]string{"redirect_url": tc.pasted})
			if err == nil {
				t.Fatalf("%s: accepted", tc.name)
			}
			shown := err.Error()
			for _, want := range []string{tc.why, "This sign-in attempt has ended: send " + flow, "starts with `" + page + "?`"} {
				if !strings.Contains(shown, want) {
					t.Errorf("%s (personal %v): %q lacks %q", tc.name, personal, shown, want)
				}
			}
			line := logged.String()
			if !strings.Contains(line, tc.logged) || strings.Contains(line, "reason") != strings.HasPrefix(tc.logged, `"reason"`) {
				t.Errorf("%s: log %s, want %s and no other reason", tc.name, line, tc.logged)
			}
			for _, text := range []string{shown, line} {
				if strings.Contains(text, "pasted-marker") || strings.Contains(text, "state-of-the-attempt") || strings.Contains(text, "example") {
					t.Errorf("%s: %q repeats the paste", tc.name, text)
				}
			}
		}
	}
}

func TestBrowserSignInRefusalIsShownAndLoggedByName(t *testing.T) {
	const page = "https://login.microsoftonline.com/common/oauth2/nativeclient"
	const description = "&error_description=AADSTS50020%3A+User+account+alice%40example.org+%5Bx%5D(javascript%3Aalert)&state=state-of-the-attempt"
	for _, tc := range []struct{ name, error, shown, logged string }{
		{"an OAuth error name", "access_denied", "access_denied (AADSTS50020)", `"ms_error":"access_denied"`},
		{"a name of another shape", "Access%20denied%3B+step%3Dcomplete", "other (AADSTS50020)", `"ms_error":"other"`},
	} {
		var logged strings.Builder
		l := &TeamsAuthCodeLogin{User: &bridgev2.User{Log: zerolog.New(&logged)}, state: "state-of-the-attempt", verifier: "v"}
		_, err := l.SubmitUserInput(context.Background(), map[string]string{"redirect_url": page + "?error=" + tc.error + description})
		if want := "sign-in refused by Microsoft: " + tc.shown + ". "; err == nil || !strings.HasPrefix(err.Error(), want) {
			t.Errorf("%s: error %v, want it to start with %s", tc.name, err, want)
		}
		line := logged.String()
		for _, want := range []string{`"step":"redirect"`, tc.logged, `"aadsts":"AADSTS50020"`} {
			if !strings.Contains(line, want) {
				t.Errorf("%s: log %s lacks %s", tc.name, line, want)
			}
		}
		for _, gone := range []string{"alice", "User account", "state-of-the-attempt", "javascript", "complete"} {
			if strings.Contains(line, gone) || err != nil && strings.Contains(err.Error(), gone) {
				t.Errorf("%s: log %s or error %v holds %q from the paste", tc.name, line, err, gone)
			}
		}
	}
}

func TestResyncLoopPacesItsResyncs(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	defer cancel()
	t0 := time.Unix(1_700_000_000, 0)
	var clock atomic.Int64
	clock.Store(t0.UnixNano())
	now := func() time.Time { return time.Unix(0, clock.Load()) }
	advance := func(d time.Duration) { clock.Add(int64(d)) }
	type resync struct {
		at      time.Time
		pending int // signals left when it runs; the loop alone takes them, and it is busy here
	}
	signals, waits, fire, resynced := make(chan struct{}, 1), make(chan time.Duration), make(chan time.Time), make(chan resync)
	after := func(d time.Duration) <-chan time.Time { waits <- d; return fire }
	go resyncLoop(ctx, signals, now, after, func(context.Context) { resynced <- resync{now(), len(signals)} })
	resyncAfter := func(signalsWhileWaiting int) (time.Duration, resync) {
		t.Helper()
		signals <- struct{}{}
		d := <-waits
		for range signalsWhileWaiting {
			signals <- struct{}{}
		}
		advance(d)
		fire <- time.Time{}
		return d, <-resynced
	}

	if d, r := resyncAfter(0); d != resyncDelay || !r.at.Equal(t0.Add(resyncDelay)) {
		t.Errorf("the first signal: resync after %v at %v, want after the %v fold alone", d, r.at, resyncDelay)
	}
	advance(time.Minute)
	if d, r := resyncAfter(1); d != 4*time.Minute || !r.at.Equal(t0.Add(resyncDelay+minResyncGap)) || r.pending != 0 {
		t.Errorf("signals a minute after a resync: resync after %v at %v with %d left, want one at the %v gap's end covering both",
			d, r.at, r.pending, minResyncGap)
	}
	advance(time.Hour)
	if d, _ := resyncAfter(0); d != resyncDelay {
		t.Errorf("a reconnect long after the last resync: resync after %v, want at once after the %v fold alone", d, resyncDelay)
	}
}
