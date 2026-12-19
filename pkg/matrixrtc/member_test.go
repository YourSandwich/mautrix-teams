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
package matrixrtc

import (
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"io"
	"net"
	"net/http"
	"net/http/httptest"
	"net/url"
	"os"
	"slices"
	"strings"
	"sync"
	"syscall"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/event"
)

type fakeHomeserver struct {
	mu           sync.Mutex
	requests     []string
	bodies       []map[string]any
	delaySupport bool
}

func (f *fakeHomeserver) ServeHTTP(w http.ResponseWriter, r *http.Request) {
	raw, _ := io.ReadAll(r.Body)
	var body map[string]any
	_ = json.Unmarshal(raw, &body)
	f.mu.Lock()
	f.requests = append(f.requests, r.Method+" "+r.URL.Path+"?"+r.URL.RawQuery)
	f.bodies = append(f.bodies, body)
	f.mu.Unlock()
	switch {
	case r.URL.Query().Has("org.matrix.msc4140.delay") && !f.delaySupport:
		w.WriteHeader(http.StatusBadRequest)
		_, _ = w.Write([]byte(`{"errcode":"M_UNRECOGNIZED","error":"no"}`))
	case r.URL.Query().Has("org.matrix.msc4140.delay"):
		_, _ = w.Write([]byte(`{"delay_id":"d1"}`))
	case strings.Contains(r.URL.Path, "/delayed_events/"):
		_, _ = w.Write([]byte(`{}`))
	default:
		_, _ = w.Write([]byte(`{"event_id":"$member"}`))
	}
}

func newTestClient(t *testing.T, f *fakeHomeserver) *mautrix.Client {
	srv := httptest.NewServer(f)
	t.Cleanup(srv.Close)
	cli, err := mautrix.NewClient(srv.URL, "@ghost:hs", "token")
	if err != nil {
		t.Fatal(err)
	}
	return cli
}

func TestJoinAndLeave(t *testing.T) {
	f := &fakeHomeserver{delaySupport: true}
	cli := newTestClient(t, f)
	transport := Transport{Type: "livekit", ServiceURL: "https://hs/livekit/jwt/"}
	m, err := Join(context.Background(), cli, "!room:hs", "@ghost:hs", "TEAMSCALL", transport)
	if err != nil {
		t.Fatal(err)
	}
	if m.EventID != "$member" {
		t.Errorf("event id = %s", m.EventID)
	}
	if err := m.Leave(context.Background()); err != nil {
		t.Fatal(err)
	}
	f.mu.Lock()
	defer f.mu.Unlock()
	statePath := "/_matrix/client/v3/rooms/!room:hs/state/org.matrix.msc3401.call.member/_@ghost:hs_TEAMSCALL_m.call"
	want := []string{
		"PUT " + statePath + "?org.matrix.msc4140.delay=10000",
		"PUT " + statePath + "?",
		"POST /_matrix/client/unstable/org.matrix.msc4140/delayed_events/d1?",
	}
	if strings.Join(f.requests, "\n") != strings.Join(want, "\n") {
		t.Fatalf("requests:\n%s", strings.Join(f.requests, "\n"))
	}
	if len(f.bodies[0]) != 0 {
		t.Errorf("delayed leave body = %v", f.bodies[0])
	}
	member := f.bodies[1]
	focus, _ := member["focus_active"].(map[string]any)
	foci, _ := member["foci_preferred"].([]any)
	if member["application"] != "m.call" || member["call_id"] != "" || member["device_id"] != "TEAMSCALL" ||
		focus["focus_selection"] != "multi_sfu" || len(foci) != 1 || foci[0].(map[string]any)["livekit_service_url"] != transport.ServiceURL {
		t.Errorf("membership = %v", member)
	}
	if f.bodies[2]["action"] != "send" {
		t.Errorf("leave = %v", f.bodies[2])
	}
}

func TestCallContentsOnTheWire(t *testing.T) {
	f := &fakeHomeserver{delaySupport: true}
	cli := newTestClient(t, f)
	m, err := Join(context.Background(), cli, "!room:hs", "@ghost:hs", "TEAMSCALL", Transport{Type: "livekit", ServiceURL: "https://hs/livekit/jwt/"})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = m.Leave(context.Background()) })
	sent := time.UnixMilli(1790000000000)
	for _, c := range []struct {
		evt     event.Type
		content map[string]any
	}{
		{NotificationEvent, NotificationContent("$member", sent)},
		{NotificationEvent, RingContent("$member", sent, "@alice:hs")},
		{DeclineEvent, DeclineContent("$ring")},
	} {
		if _, err := cli.SendMessageEvent(context.Background(), "!room:hs", c.evt, c.content); err != nil {
			t.Fatal(err)
		}
	}
	f.mu.Lock()
	bodies := slices.Clone(f.bodies)
	f.mu.Unlock()
	if created, ok := bodies[1]["created_ts"].(float64); !ok || created <= 0 {
		t.Errorf("membership created_ts = %v", bodies[1]["created_ts"])
	}
	delete(bodies[1], "created_ts")
	for i, want := range []string{
		`{}`,
		`{"application":"m.call","call_id":"","device_id":"TEAMSCALL","expires":14400000,"foci_preferred":[{"livekit_service_url":"https://hs/livekit/jwt/","type":"livekit"}],"focus_active":{"focus_selection":"multi_sfu","type":"livekit"},"m.call.intent":"audio","membershipID":"@ghost:hs:TEAMSCALL","scope":"m.room"}`,
		`{"lifetime":30000,"m.call.intent":"audio","m.relates_to":{"event_id":"$member","rel_type":"m.reference"},"notification_type":"notification","sender_ts":1790000000000}`,
		`{"lifetime":60000,"m.call.intent":"audio","m.mentions":{"user_ids":["@alice:hs"]},"m.relates_to":{"event_id":"$member","rel_type":"m.reference"},"notification_type":"ring","sender_ts":1790000000000}`,
		`{"m.relates_to":{"event_id":"$ring","rel_type":"m.reference"}}`,
	} {
		if got, _ := json.Marshal(bodies[i]); string(got) != want {
			t.Errorf("body %d on the wire:\n%s\nwant\n%s", i, got, want)
		}
	}
}

func TestJoinWithoutDelayedEvents(t *testing.T) {
	f := &fakeHomeserver{}
	cli := newTestClient(t, f)
	m, err := Join(context.Background(), cli, "!room:hs", "@ghost:hs", "TEAMSCALL", Transport{Type: "livekit", ServiceURL: "https://hs/"})
	if err != nil {
		t.Fatal(err)
	}
	if err := m.Leave(context.Background()); err != nil {
		t.Fatal(err)
	}
	f.mu.Lock()
	defer f.mu.Unlock()
	if n := len(f.requests); n != 3 || !strings.HasPrefix(f.requests[2], "PUT ") || len(f.bodies[2]) != 0 {
		t.Errorf("requests %v, last body %v", f.requests, f.bodies[n-1])
	}
}

// joinRefusedDelay joins through a homeserver that refuses delayed events, logging at level, and returns the log.
func joinRefusedDelay(t *testing.T, level zerolog.Level) string {
	t.Helper()
	var out bytes.Buffer
	ctx := zerolog.New(&out).Level(level).WithContext(context.Background())
	m, err := Join(ctx, newTestClient(t, &fakeHomeserver{}), "!room:hs", "@ghost:hs", "TEAMSCALL", Transport{Type: "livekit", ServiceURL: "https://hs/"})
	if err != nil {
		t.Fatal(err)
	}
	_ = m.Leave(context.Background())
	return out.String()
}

func TestMemberWarningNamesTheMemberAtDebugOnly(t *testing.T) {
	for _, tc := range []struct {
		level  zerolog.Level
		wantID bool
	}{{zerolog.InfoLevel, false}, {zerolog.DebugLevel, true}} {
		logged := joinRefusedDelay(t, tc.level)
		if !strings.Contains(logged, `"level":"warn"`) || !strings.Contains(logged, "Homeserver refused a delayed leave") {
			t.Errorf("%s: no warning for the refused delayed leave: %s", tc.level, logged)
		}
		if strings.Contains(logged, `"member":"@ghost:hs"`) != tc.wantID {
			t.Errorf("%s: the member field in the log is %v, want %v: %s", tc.level, !tc.wantID, tc.wantID, logged)
		}
		if !tc.wantID && strings.Contains(logged, "@ghost:hs") {
			t.Errorf("%s: the member's id is in the log: %s", tc.level, logged)
		}
	}
}

func TestMemberWarningKeepsTheHomeserversTextAtDebug(t *testing.T) {
	for _, tc := range []struct {
		level    zerolog.Level
		wantText bool
	}{{zerolog.InfoLevel, false}, {zerolog.DebugLevel, true}} {
		logged := joinRefusedDelay(t, tc.level)
		if !strings.Contains(logged, `{"level":"warn","room_id":"!room:hs","error":"M_UNRECOGNIZED (HTTP 400)","message"`) {
			t.Errorf("%s: no warning naming the errcode and status alone: %s", tc.level, logged)
		}
		if strings.Contains(logged, "(HTTP 400): no") != tc.wantText {
			t.Errorf("%s: the homeserver's text in the log is %v, want %v: %s", tc.level, !tc.wantText, tc.wantText, logged)
		}
	}
}

func TestLogErrorNamesOnlyTheClass(t *testing.T) {
	request := func(cause error) error {
		return mautrix.HTTPError{Message: "request error", WrappedError: &url.Error{
			Op: "Put", URL: "https://hs.private.example/_matrix/client/v3/rooms/!r:hs/state/m.call/_@alice:hs_D", Err: cause,
		}}
	}
	refused := &net.OpError{Op: "dial", Net: "tcp", Addr: &net.TCPAddr{IP: net.IPv4(192, 0, 2, 7), Port: 8448},
		Err: &os.SyscallError{Syscall: "connect", Err: syscall.ECONNREFUSED}}
	for _, c := range []struct {
		err  error
		want string
	}{
		{mautrix.HTTPError{Response: &http.Response{StatusCode: 403}, RespError: &mautrix.RespError{ErrCode: "M_FORBIDDEN", Err: "alice may not"}}, "M_FORBIDDEN (HTTP 403)"},
		{mautrix.HTTPError{Response: &http.Response{StatusCode: 502}, ResponseBody: "<p>alice</p>"}, "HTTP 502"},
		{mautrix.HTTPError{Response: &http.Response{StatusCode: 200}, Message: "failed to unmarshal response body", ResponseBody: "alice"}, "failed to unmarshal response body (HTTP 200)"},
		{request(refused), "Put: dial tcp: connection refused"},
		{request(&net.OpError{Op: "dial", Net: "tcp", Err: &net.DNSError{Name: "hs.private.example", Err: "no such host", IsNotFound: true}}), "Put: lookup: no such host"},
		{request(&net.DNSError{Name: "hs.private.example", IsTimeout: true}), "Put: lookup: timeout"},
		{request(&net.DNSError{Name: "hs.private.example", IsTemporary: true}), "Put: lookup: temporary failure"},
		{request(&net.DNSError{Name: "hs.private.example"}), "Put: lookup: failed"},
		{request(context.DeadlineExceeded), "Put: context deadline exceeded"},
		{errors.New("plain"), "plain"},
	} {
		if got := LogError(c.err).Error(); got != c.want {
			t.Errorf("LogError(%T) = %q, want %q", c.err, got, c.want)
		}
	}
	if !errors.Is(LogError(request(refused)), syscall.ECONNREFUSED) {
		t.Error("the class of a refused dial no longer unwraps to its cause")
	}
}

func TestLiveKitToken(t *testing.T) {
	var got map[string]any
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodPost || r.URL.Path != "/livekit/jwt/sfu/get" {
			t.Errorf("unexpected %s %s", r.Method, r.URL.Path)
		}
		_ = json.NewDecoder(r.Body).Decode(&got)
		_, _ = w.Write([]byte(`{"url":"wss://lk.example","jwt":"token"}`))
	}))
	t.Cleanup(srv.Close)
	openID := &mautrix.RespOpenIDToken{AccessToken: "oid", ExpiresIn: 3600, MatrixServerName: "hs", TokenType: "Bearer"}
	url, token, err := LiveKitToken(context.Background(), srv.Client(), Transport{Type: "livekit", ServiceURL: srv.URL + "/livekit/jwt/"}, "!room:hs", "TEAMSCALL", openID)
	if err != nil || url != "wss://lk.example" || token != "token" {
		t.Fatalf("got %q %q %v", url, token, err)
	}
	oid, _ := got["openid_token"].(map[string]any)
	if got["room"] != "!room:hs" || got["device_id"] != "TEAMSCALL" || oid["access_token"] != "oid" || oid["matrix_server_name"] != "hs" {
		t.Errorf("body = %v", got)
	}
}
