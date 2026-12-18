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
	"bytes"
	"compress/gzip"
	"context"
	"encoding/base64"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"slices"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"time"

	"github.com/coder/websocket"
	"github.com/rs/zerolog"
)

const mutedRosterDelta = `{"type":"Delta","participants":{"8:orgid:00000000-0000-0000-0000-00000000000a":{
	"version":2,"state":"active","details":{"displayName":"Alice Example"},
	"endpoints":{"00000000-0000-0000-0000-00000000000b":{"endpointState":{"endpointStateSequenceNumber":2,"state":{"isMuted":true}},
		"call":{"mediaStreams":[{"type":"audio","label":"main-audio","sourceId":301,"direction":"sendrecv"}]}}}}}}`

func gzipBase64(t testing.TB, plain []byte, name string) string {
	t.Helper()
	var packed bytes.Buffer
	gz := gzip.NewWriter(&packed)
	gz.Name = name
	if _, err := gz.Write(plain); err != nil {
		t.Fatal(err)
	}
	if err := gz.Close(); err != nil {
		t.Fatal(err)
	}
	return base64.StdEncoding.EncodeToString(packed.Bytes())
}

func trouterTestConn(t *testing.T) *websocket.Conn {
	t.Helper()
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		conn, err := websocket.Accept(w, r, nil)
		if err != nil {
			return
		}
		defer conn.CloseNow()
		for {
			if _, _, err := conn.Read(r.Context()); err != nil {
				return
			}
		}
	}))
	t.Cleanup(srv.Close)
	conn, _, err := websocket.Dial(context.Background(), srv.URL, nil)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = conn.CloseNow() })
	return conn
}

func TestTrouterRosterBody(t *testing.T) {
	gzipped := gzipBase64(t, []byte(mutedRosterDelta), "")
	for name, req := range map[string]trouterRequest{
		"plain JSON":              {Body: mutedRosterDelta},
		"gzip without the header": {Body: gzipped},
		"gzip, header lowercase":  {Body: gzipped, Headers: map[string]string{"x-microsoft-skype-content-encoding": "gzip"}},
		"gzip, header as before":  {Body: gzipped, Headers: map[string]string{"X-Microsoft-Skype-Content-Encoding": "gzip"}},
		"gzip naming a file":      {Body: gzipBase64(t, []byte(mutedRosterDelta), "roster.json")},
	} {
		t.Run(name, func(t *testing.T) {
			c := newTestClient(t)
			call := &Call{c: c, surl: "https://trouter.test/v4/f/abc/", endpointID: "ep-1", roster: callRoster{changed: make(chan struct{}, 1)}}
			c.callsByEndpoint.Store(call.endpointID, call)
			req.ID, req.Method, req.URL = "1", http.MethodPost, call.callback("conversation/rosterUpdate/")
			payload, err := json.Marshal(req)
			if err != nil {
				t.Fatal(err)
			}
			c.handleTrouterFrame(context.Background(), trouterTestConn(t), nil, "", append([]byte("3:::"), payload...))
			want := Participant{MRI: "8:orgid:00000000-0000-0000-0000-00000000000a", DisplayName: "Alice Example", Muted: true, AudioSource: 301}
			if got := call.Roster(); !slices.Equal(got, []Participant{want}) {
				t.Errorf("roster = %+v, want %+v", got, want)
			}
		})
	}
}

func TestGunzipBase64Limit(t *testing.T) {
	plain := bytes.Repeat([]byte("roster "), trouterBodyLimit/7+1)[:trouterBodyLimit]
	body, err := gunzipBase64(gzipBase64(t, plain, ""))
	if err != nil || !bytes.Equal(body, plain) {
		t.Errorf("a body of exactly the limit: %d bytes, err %v", len(body), err)
	}
	body, err = gunzipBase64(gzipBase64(t, append(plain, 'x'), ""))
	if !errors.Is(err, errBodyTooLarge) || body != nil {
		t.Errorf("a body one byte over the limit: %d bytes, err %v", len(body), err)
	}
}

// The checksum is wrong on purpose: reading the stream whole would report it instead.
func TestGunzipBase64StopsAtLimit(t *testing.T) {
	packed, err := base64.StdEncoding.DecodeString(gzipBase64(t, make([]byte, 2*trouterBodyLimit), ""))
	if err != nil {
		t.Fatal(err)
	}
	packed[len(packed)-8] ^= 0xff
	if _, err := gunzipBase64(base64.StdEncoding.EncodeToString(packed)); !errors.Is(err, errBodyTooLarge) {
		t.Errorf("err = %v, want %v", err, errBodyTooLarge)
	}
}

func TestGunzipBase64Truncated(t *testing.T) {
	whole := gzipBase64(t, []byte(mutedRosterDelta), "")
	if !strings.HasPrefix(whole, gzipBase64Magic) {
		t.Fatalf("gzip in base64 starts %q", whole[:4])
	}
	for n := range len(whole) {
		if body, err := gunzipBase64(whole[:n]); err == nil {
			t.Fatalf("%d of %d characters unpacked to %q", n, len(whole), body)
		}
	}
}

func FuzzGunzipBase64(f *testing.F) {
	roster := gzipBase64(f, []byte(mutedRosterDelta), "")
	for _, seed := range []string{roster, roster[:4], roster[:len(roster)/2], roster[:len(roster)-1], gzipBase64(f, make([]byte, trouterBodyLimit+1), "")} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, s string) {
		body, err := gunzipBase64(s)
		switch {
		case err != nil && body != nil:
			t.Fatalf("an error (%v) and %d bytes of body", err, len(body))
		case err != nil:
			return
		case len(body) > trouterBodyLimit:
			t.Fatalf("%d bytes of body, over the limit", len(body))
		}
		packed, _ := base64.StdEncoding.DecodeString(s)
		gz, _ := gzip.NewReader(bytes.NewReader(packed))
		whole, _ := io.ReadAll(io.LimitReader(gz, int64(len(body))+1))
		if !bytes.Equal(whole, body) {
			t.Fatalf("%d bytes of body from a stream that holds more", len(body))
		}
	})
}

func TestConnectNamesATrouterFailure(t *testing.T) {
	authz := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(`{"tokens":{"skypeToken":"skype-new","expiresIn":3600}}`))
	}))
	t.Cleanup(authz.Close)
	busy := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		http.Error(w, "busy", http.StatusServiceUnavailable)
	}))
	t.Cleanup(busy.Close)
	connect := func(authzURL string) error {
		c, err := NewClient(ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000a", AuthToken: "aad-access", Logger: zerolog.Nop()})
		if err != nil {
			t.Fatalf("NewClient: %v", err)
		}
		t.Cleanup(func() { _ = c.Close() })
		c.authzURLForTest, c.trouterHostForTest = authzURL, busy.URL+"/"
		return c.Connect(context.Background())
	}

	if err := connect(authz.URL); !errors.Is(err, ErrTrouterStart) {
		t.Errorf("Trouter answering 503: %v, want ErrTrouterStart", err)
	}
	if err := connect(busy.URL); err == nil || errors.Is(err, ErrTrouterStart) {
		t.Errorf("authz answering 503: %v, want a token error that is not ErrTrouterStart", err)
	}
}

type fakeTeams struct {
	registers []int
	frames    [][]string
	holdOpen  bool
	// registrarFails[k] makes the registrar refuse the k-th registration; each completed one is sent on registrations.
	registrarFails              []bool
	registrations               chan int
	nTokens, nRegister, nSocket atomic.Int32
	nRegistrar                  atomic.Int32
}

// workRegistrarApps is how many registrar POSTs one registration of a work account makes.
const workRegistrarApps = 4

// registrarBody is what the fake registrar's refusal says: a control character first, and longer than the log cap.
var registrarBody = "\x01FIXTUREREGISTRARBODY" + strings.Repeat("b", 600)

func (f *fakeTeams) serve(t *testing.T) *httptest.Server {
	t.Helper()
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch {
		case r.URL.Path == "/token":
			f.nTokens.Add(1)
			w.Header().Set("Content-Type", "application/json")
			w.WriteHeader(http.StatusBadRequest)
			_, _ = io.WriteString(w, `{"error":"invalid_grant","error_description":"refresh token revoked"}`)
		case r.URL.Path == "/authz":
			_, _ = io.WriteString(w, `{"tokens":{"skypeToken":"skype-new","expiresIn":3600}}`)
		case r.URL.Path == "/v4/a":
			status := http.StatusServiceUnavailable
			if n := int(f.nRegister.Add(1)) - 1; n < len(f.registers) {
				status = f.registers[n]
			}
			if status != http.StatusOK {
				http.Error(w, "refused", status)
				return
			}
			_ = json.NewEncoder(w).Encode(trouterInfo{SocketIO: "http://" + r.Host + "/", SURL: "https://trouter.example.invalid/surl/"})
		case r.URL.Path == "/registrar":
			n := int(f.nRegistrar.Add(1)) - 1
			if reg := n / workRegistrarApps; reg < len(f.registrarFails) && f.registrarFails[reg] {
				http.Error(w, registrarBody, http.StatusServiceUnavailable)
			} else {
				w.WriteHeader(http.StatusOK)
			}
			if n%workRegistrarApps == workRegistrarApps-1 && f.registrations != nil {
				f.registrations <- n / workRegistrarApps
			}
		case r.URL.Path == "/socket.io/1/":
			_, _ = io.WriteString(w, "session:40:40:websocket")
		case strings.HasPrefix(r.URL.Path, "/socket.io/1/websocket/"):
			n := int(f.nSocket.Add(1)) - 1
			conn, err := websocket.Accept(w, r, nil)
			if err != nil {
				return
			}
			if n < len(f.frames) {
				for _, frame := range f.frames[n] {
					_ = conn.Write(r.Context(), websocket.MessageText, []byte(frame))
				}
			}
			if f.holdOpen {
				// Reads and drops what the bridge writes until it closes; CloseRead would end the socket at its first write.
				for {
					if _, _, err := conn.Read(r.Context()); err != nil {
						return
					}
				}
			}
			_ = conn.Close(websocket.StatusNormalClosure, "")
		default:
			http.NotFound(w, r)
		}
	}))
	t.Cleanup(srv.Close)
	return srv
}

func fakeTeamsClient(t *testing.T, f *fakeTeams, allowedWaits int) (*Client, *websocket.Conn, *trouterInfo, *[]time.Duration) {
	t.Helper()
	srv := f.serve(t)
	c := newTestClient(t)
	c.tokenEndpointForTest, c.authzURLForTest, c.trouterHostForTest = srv.URL+"/token", srv.URL+"/authz", srv.URL+"/"
	c.registrarURLForTest = srv.URL + "/registrar"
	c.refresh = "refresh-value"
	c.connected.Store(true)
	conn, info, err := c.trouterConnect(context.Background(), "endpoint")
	if err != nil {
		t.Fatalf("first Trouter session: %v", err)
	}
	return c, conn, info, countedWaits(c, allowedWaits)
}

func countedWaits(c *Client, allowed int) *[]time.Duration {
	waits := new([]time.Duration)
	c.trouterWait = func(d time.Duration) <-chan time.Time {
		*waits = append(*waits, d)
		if len(*waits) >= allowed {
			c.stopCancel()
			return nil
		}
		fired := make(chan time.Time, 1)
		fired <- time.Time{}
		return fired
	}
	return waits
}

func refusal(t *testing.T, c *Client) error {
	t.Helper()
	var err error
	select {
	case err = <-c.CredentialsRefused():
	default:
		t.Error("no refusal reached the connector")
	}
	select {
	case again := <-c.CredentialsRefused():
		t.Errorf("a second refusal reached the connector: %v", again)
	default:
	}
	if c.IsLoggedIn() {
		t.Error("the client counts as logged in after the refusal")
	}
	return err
}

func TestRefusedRefreshTokenIsPostedOnce(t *testing.T) {
	f := &fakeTeams{registers: []int{http.StatusOK}}
	c, conn, info, waits := fakeTeamsClient(t, f, 3)
	c.auth = &Token{Value: "auth-value", ExpiresAt: time.Unix(1, 0)}
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")

	if !slices.Equal(*waits, []time.Duration{trouterFirstWait}) {
		t.Errorf("Trouter waited %v, want one wait and no try after the refusal", *waits)
	}
	ctx := context.Background()
	for _, call := range []struct {
		name string
		do   func() error
	}{
		{"an API request", func() error { return c.doJSON(ctx, http.MethodGet, c.trouterHostForTest+"api", AuthBearer, nil, nil) }},
		{"a skype token", func() error { return c.RefreshSkypeToken(ctx) }},
		{"a scoped token", func() error { _, err := c.scopedToken(ctx, &c.graphAuth, c.RefreshGraphToken); return err }},
		{"Connect", func() error { return c.Connect(ctx) }},
	} {
		if err := call.do(); !errors.Is(err, ErrTokenInvalid) {
			t.Errorf("%s after the refusal: %v, want ErrTokenInvalid", call.name, err)
		}
	}
	if n := f.nTokens.Load(); n != 1 {
		t.Errorf("the refused refresh token went out %d times, want once", n)
	}
	if err := refusal(t, c); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("refusal %v, want ErrTokenInvalid", err)
	}
}

func TestARefusalElsewhereEndsTheTrouterSession(t *testing.T) {
	c, conn, info, waits := fakeTeamsClient(t, &fakeTeams{registers: []int{http.StatusOK}, holdOpen: true}, 1)
	c.auth = &Token{Value: "auth-value", ExpiresAt: time.Unix(1, 0)}
	ended := make(chan struct{})
	c.wg.Add(1)
	go func() {
		c.runTrouter(conn, info, "endpoint")
		close(ended)
	}()
	if err := c.doJSON(context.Background(), http.MethodGet, c.trouterHostForTest+"api", AuthBearer, nil, nil); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("API request: %v, want ErrTokenInvalid", err)
	}
	select {
	case <-ended:
	case <-time.After(10 * time.Second):
		t.Fatal("the Trouter session still runs 10 s after the refusal")
	}
	if len(*waits) != 0 {
		t.Errorf("Trouter waited %v after the refusal, want no try to reconnect", *waits)
	}
	if err := refusal(t, c); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("refusal %v, want ErrTokenInvalid", err)
	}
}

func TestRefusedRefreshTokenStopsEveryCaller(t *testing.T) {
	f := &fakeTeams{registers: []int{http.StatusOK}}
	c, _, _, _ := fakeTeamsClient(t, f, 1)
	c.auth = &Token{Value: "auth-value", ExpiresAt: time.Unix(1, 0)}
	ctx := context.Background()
	for range 2 {
		if err := c.doJSON(ctx, http.MethodGet, c.trouterHostForTest+"api", AuthBearer, nil, nil); !errors.Is(err, ErrTokenInvalid) {
			t.Errorf("API request: %v, want ErrTokenInvalid", err)
		}
	}
	if _, err := c.scopedToken(ctx, &c.presenceAuth, c.RefreshPresenceToken); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("scoped token after the refusal: %v, want ErrTokenInvalid", err)
	}
	if n := f.nTokens.Load(); n != 1 {
		t.Errorf("the refused refresh token went out %d times, want once", n)
	}
	if err := refusal(t, c); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("refusal %v, want ErrTokenInvalid", err)
	}
}

func TestTrouterGivesUpOnARefusedSkypeToken(t *testing.T) {
	f := &fakeTeams{registers: []int{http.StatusOK, http.StatusUnauthorized, http.StatusUnauthorized}}
	c, conn, info, waits := fakeTeamsClient(t, f, 3)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	if !slices.Equal(*waits, []time.Duration{trouterFirstWait}) {
		t.Errorf("Trouter waited %v, want one wait and no try after the refusal", *waits)
	}
	if n := f.nRegister.Load(); n != 3 {
		t.Errorf("%d registrations, want the first, the refused one and one after a new skype token", n)
	}
	if err := refusal(t, c); !errors.Is(err, ErrTokenExpired) {
		t.Errorf("refusal %v, want ErrTokenExpired", err)
	}
}

func TestTrouterReconnectWaitDoublesToItsCap(t *testing.T) {
	c, conn, _, waits := fakeTeamsClient(t, &fakeTeams{registers: []int{http.StatusOK}}, 9)
	_ = conn.CloseNow()
	if _, _, _, err := c.trouterReconnect("endpoint", trouterFirstWait); !errors.Is(err, context.Canceled) {
		t.Errorf("reconnect ended with %v, want the client's stop", err)
	}
	want := []time.Duration{5 * time.Second, 10 * time.Second, 20 * time.Second, 40 * time.Second,
		80 * time.Second, 160 * time.Second, 5 * time.Minute, 5 * time.Minute, 5 * time.Minute}
	if !slices.Equal(*waits, want) {
		t.Errorf("waits %v, want %v", *waits, want)
	}
}

func TestTrouterWaitStartsOverAfterASessionCameUp(t *testing.T) {
	c, conn, info, waits := fakeTeamsClient(t, &fakeTeams{
		registers: []int{http.StatusOK, http.StatusOK, http.StatusServiceUnavailable, http.StatusOK, http.StatusOK},
		frames:    [][]string{{"1::"}, {"1::", `6:::2+["pong"]`}, nil, {"1::", trouterTestRequest}},
	}, 5)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	want := []time.Duration{5 * time.Second, 5 * time.Second, 10 * time.Second, 20 * time.Second, 5 * time.Second}
	if !slices.Equal(*waits, want) {
		t.Errorf("waits %v, want %v", *waits, want)
	}
}

func TestTrouterWaitKeepsDoublingWhileTrouterNeverAnswers(t *testing.T) {
	connected := `5:1::{"name":"trouter.connected","args":[{"surl":"https://trouter.example.invalid/surl/"}]}`
	f := &fakeTeams{
		registers: []int{http.StatusOK, http.StatusOK, http.StatusOK, http.StatusOK, http.StatusOK, http.StatusOK},
		frames: [][]string{{"1::"}, {"1::", "2::"}, {"1::", "6:::1+[]"}, {"1::", "2::", "6:::1+[]"},
			{"1::", connected}, {"1::", connected, `5:2::{"name":"trouter.message_loss"}`}},
	}
	c, conn, info, waits := fakeTeamsClient(t, f, 6)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	want := []time.Duration{5 * time.Second, 10 * time.Second, 20 * time.Second, 40 * time.Second, 80 * time.Second, 160 * time.Second}
	if !slices.Equal(*waits, want) {
		t.Errorf("waits %v, want %v", *waits, want)
	}
	if n := f.nSocket.Load(); n != 6 {
		t.Errorf("%d sockets, want the first and one per try", n)
	}
}

const trouterTestRequest = `3:::{"id":1,"method":"POST","url":"https://trouter.example.invalid/surl/messaging","headers":{},"body":"{}"}`

func TestTrouterLogsOnceWhatShowedTheSessionUp(t *testing.T) {
	c, conn, info, _ := fakeTeamsClient(t, &fakeTeams{
		registers: []int{http.StatusOK, http.StatusOK},
		frames: [][]string{{"1::", `6:::2+["pong"]`, `6:::3+["pong"]`, trouterTestRequest},
			{"1::", trouterTestRequest, `6:::2+["pong"]`}},
	}, 2)
	logged := new(bytes.Buffer)
	c.log = zerolog.New(logged)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	var by []string
	for _, line := range logLines(t, logged) {
		if line.Message == "Trouter session confirmed up" {
			by = append(by, line.By)
		}
	}
	if want := []string{"pong", "request"}; !slices.Equal(by, want) {
		t.Errorf("sessions confirmed up by %q, want %q", by, want)
	}
}

type roundTripFunc func(*http.Request) (*http.Response, error)

func (f roundTripFunc) RoundTrip(r *http.Request) (*http.Response, error) { return f(r) }

func TestConnectAfterARefusalSendsNothing(t *testing.T) {
	f := &fakeTeams{registers: []int{http.StatusOK}}
	srv := f.serve(t)
	var requests atomic.Int32
	c := newTestClient(t)
	c.tokenEndpointForTest, c.authzURLForTest, c.trouterHostForTest = srv.URL+"/token", srv.URL+"/authz", srv.URL+"/"
	c.registrarURLForTest = srv.URL + "/registrar"
	c.http.Transport = roundTripFunc(func(r *http.Request) (*http.Response, error) {
		requests.Add(1)
		return http.DefaultTransport.RoundTrip(r)
	})
	c.refuseCredentials(ErrTokenExpired)

	if err := c.Connect(context.Background()); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("Connect after the refusal: %v, want ErrTokenInvalid", err)
	}
	if n := requests.Load(); n != 0 {
		t.Errorf("Connect after the refusal sent %d requests, want none", n)
	}
	if c.IsLoggedIn() {
		t.Error("the client counts as logged in after Connect")
	}
}

func TestTrouterTick(t *testing.T) {
	t0 := time.Unix(1_700_000_000, 0)
	pinged := 0
	ping := func() error { pinged++; return nil }
	var silent *trouterSilentError
	if err := trouterTick(t0.Add(trouterSilenceLimit+time.Second), t0, ping); !errors.As(err, &silent) ||
		silent.silent != trouterSilenceLimit+time.Second || pinged != 0 {
		t.Errorf("past the silence limit: %v after %d pings, want the session ended without a ping", err, pinged)
	}
	if err := trouterTick(t0.Add(trouterSilenceLimit), t0, ping); err != nil || pinged != 1 {
		t.Errorf("at the silence limit: %v after %d pings, want one ping", err, pinged)
	}
	broken := errors.New("broken pipe")
	if err := trouterTick(t0, t0, func() error { return broken }); !errors.Is(err, broken) {
		t.Errorf("a failed ping: %v, want the session ended with the write's error", err)
	}
}

// trouterScriptServer is a Trouter socket the test drives: it writes each string sent on send and passes on every
// message the bridge writes back.
func trouterScriptServer(t *testing.T) (conn *websocket.Conn, send chan<- string, got <-chan string) {
	t.Helper()
	frames, back := make(chan string), make(chan string, 64)
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		conn, err := websocket.Accept(w, r, nil)
		if err != nil {
			return
		}
		defer conn.CloseNow()
		go func() {
			for {
				_, data, err := conn.Read(r.Context())
				if err != nil {
					return
				}
				back <- string(data)
			}
		}()
		for {
			select {
			case <-r.Context().Done():
				return
			case frame := <-frames:
				_ = conn.Write(r.Context(), websocket.MessageText, []byte(frame))
			}
		}
	}))
	t.Cleanup(srv.Close)
	conn, _, err := websocket.Dial(context.Background(), srv.URL, nil)
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = conn.CloseNow() })
	return conn, frames, back
}

func TestTrouterSessionEndsWhenSilentAndAFrameResetsTheSilence(t *testing.T) {
	c := newTestClient(t)
	c.registrarURLForTest = "http://127.0.0.1:1/registrar"
	t0 := time.Unix(1_700_000_000, 0)
	var clock atomic.Int64
	at := func(d time.Duration) { clock.Store(t0.Add(d).UnixNano()) }
	at(0)
	c.trouterNow = func() time.Time { return time.Unix(0, clock.Load()) }
	ticks := make(chan time.Time)
	c.trouterTicks = func(d time.Duration) (<-chan time.Time, func()) {
		if d != trouterPingInterval {
			return nil, func() {}
		}
		return ticks, func() {}
	}
	conn, send, got := trouterScriptServer(t)
	ended := make(chan error, 1)
	go func() {
		_, err := c.trouterSession1(conn, &trouterInfo{SURL: "https://trouter.example.invalid/surl/"}, "endpoint", false)
		ended <- err
	}()
	await := func(want string) {
		t.Helper()
		for {
			select {
			case err := <-ended:
				t.Fatalf("the session ended (%v) before %q came back", err, want)
			case msg := <-got:
				if strings.Contains(msg, want) {
					return
				}
			}
		}
	}
	send <- "2::"
	await("2::")
	at(90 * time.Second)
	send <- "2::"
	await("2::")
	at(150 * time.Second)
	ticks <- time.Time{}
	await(`"name":"ping"`)
	at(191 * time.Second)
	ticks <- time.Time{}
	select {
	case ticks <- time.Time{}:
		t.Fatal("the ping ticker lived on past 101 s of silence")
	case err := <-ended:
		var silent *trouterSilentError
		if !errors.As(err, &silent) || silent.silent != 101*time.Second {
			t.Errorf("the session ended with %v, want it silent for 101 s since its last frame", err)
		}
	}
}

func TestTrouterSessionEndIsLoggedWithoutDetail(t *testing.T) {
	logged := new(bytes.Buffer)
	c := newTestClient(t)
	c.log = zerolog.New(logged)
	c.logTrouterSessionEnd(&trouterSilentError{silent: 101*time.Second + 400*time.Millisecond})
	c.logTrouterSessionEnd(fmt.Errorf("ping write: %w", io.ErrClosedPipe))
	c.logTrouterSessionEnd(nil)
	lines := logLines(t, logged)
	if len(lines) != 2 || lines[0].Message != "Trouter silent too long; reconnecting" || lines[0].Level != "warn" ||
		lines[0].SilentS != 101 || lines[1].Message != "Trouter session ended; reconnecting" {
		t.Errorf("logged %+v, want the silence with its seconds, then the other end", lines)
	}
}

func TestTrouterReconnectAsksForAResyncOnceUp(t *testing.T) {
	up := []string{"1::", `6:::2+["pong"]`}
	for _, tc := range []struct {
		name     string
		sessions int
		want     int
	}{{"the first session alone", 1, 0}, {"a session after a reconnect", 2, 1}} {
		c, conn, info, _ := fakeTeamsClient(t, &fakeTeams{registers: []int{http.StatusOK, http.StatusOK}, frames: [][]string{up, up}}, tc.sessions)
		c.wg.Add(1)
		c.runTrouter(conn, info, "endpoint")
		if n := len(c.resyncNeeded); n != tc.want {
			t.Errorf("%s: %d resync requests, want %d", tc.name, n, tc.want)
		}
	}
}

func TestTrouterSessionThatNeverRegisteredDoesNotStayUp(t *testing.T) {
	up := []string{"1::", `6:::2+["pong"]`}
	f := &fakeTeams{registers: []int{http.StatusOK, http.StatusOK, http.StatusOK, http.StatusOK},
		frames: [][]string{up, up, up, up}, registrarFails: []bool{true, true, true}}
	c, conn, info, waits := fakeTeamsClient(t, f, 4)
	c.resyncNeeded = make(chan struct{}, 8)
	logged := new(bytes.Buffer)
	c.log = zerolog.New(logged)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	if want := []time.Duration{5 * time.Second, 10 * time.Second, 20 * time.Second, 5 * time.Second}; !slices.Equal(*waits, want) {
		t.Errorf("waits %v, want the backoff growing while the registrar refuses and starting over after it took one", *waits)
	}
	ups := 0
	for _, line := range logLines(t, logged) {
		if line.Message == "Trouter session confirmed up" {
			ups++
		}
	}
	if n := f.nSocket.Load(); n != 4 || ups != 1 || len(c.resyncNeeded) != 1 {
		t.Errorf("%d sockets, %d sessions up, %d resyncs; want each refused registration to end its session, and one up and one resync",
			n, ups, len(c.resyncNeeded))
	}
}

// beforeDeadline fires at nine tenths of go test's -timeout, so a hang fails its test by name instead of ending the
// package; never with no deadline.
func beforeDeadline(t *testing.T) <-chan time.Time {
	deadline, ok := t.Deadline()
	if !ok {
		return nil
	}
	return time.After(time.Until(deadline) * 9 / 10)
}

// syncBuffer is a log the client's goroutines write while the test may read it.
type syncBuffer struct {
	mu  sync.Mutex
	buf bytes.Buffer
}

func (b *syncBuffer) Write(p []byte) (int, error) {
	b.mu.Lock()
	defer b.mu.Unlock()
	return b.buf.Write(p)
}

func (b *syncBuffer) String() string {
	b.mu.Lock()
	defer b.mu.Unlock()
	return b.buf.String()
}

func TestTrouterRenewalFailingOnceGivesOneNewSessionAndOneResync(t *testing.T) {
	f := &fakeTeams{registers: []int{http.StatusOK, http.StatusOK}, holdOpen: true,
		frames:         [][]string{{"1::", `6:::2+["pong"]`}, {"1::", `6:::2+["pong"]`}},
		registrarFails: []bool{false, true}, registrations: make(chan int, 8)}
	c, conn, info, waits := fakeTeamsClient(t, f, 2)
	c.resyncNeeded = make(chan struct{}, 8)
	logged := new(syncBuffer)
	c.log = zerolog.New(logged)
	renewals := make(chan time.Time)
	c.trouterTicks = func(d time.Duration) (<-chan time.Time, func()) {
		if d == trouterPingInterval {
			return nil, func() {}
		}
		return renewals, func() {}
	}
	c.wg.Add(1)
	done := make(chan struct{})
	go func() {
		c.runTrouter(conn, info, "endpoint")
		close(done)
	}()
	hang := beforeDeadline(t)
	registration := func(want int) {
		t.Helper()
		select {
		case reg := <-f.registrations:
			if reg != want {
				t.Fatalf("registration %d, want %d", reg, want)
			}
		case <-done:
			t.Fatalf("the Trouter loop ended before registration %d:\n%s", want, logged)
		case <-hang:
			t.Fatalf("no registration %d before the test's deadline:\n%s", want, logged)
		}
	}
	registration(0)
	select {
	case renewals <- time.Time{}:
	case <-hang:
		t.Fatalf("the renewal never asked for its tick:\n%s", logged)
	}
	registration(1)
	registration(2)
	select {
	case <-c.resyncNeeded:
	case <-done:
		t.Fatalf("the Trouter loop ended before the resync:\n%s", logged)
	case <-hang:
		t.Fatalf("no resync before the test's deadline:\n%s", logged)
	}
	c.stopCancel()
	select {
	case <-done:
	case <-hang:
		t.Fatalf("the Trouter loop did not end when stopped:\n%s", logged)
	}
	if n := f.nSocket.Load(); n != 2 || len(c.resyncNeeded) != 0 || !slices.Equal(*waits, []time.Duration{5 * time.Second}) {
		t.Errorf("%d sockets, %d more resyncs, waits %v; want the failed renewal to end its session, one new session and one resync",
			n, len(c.resyncNeeded), *waits)
	}
}

func TestTrouterRegistrationFailuresAreSeenWithoutTheirDetail(t *testing.T) {
	f := &fakeTeams{registrarFails: []bool{true}}
	srv := f.serve(t)
	authz := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		http.Error(w, "FIXTUREAUTHZBODY", http.StatusServiceUnavailable)
	}))
	t.Cleanup(authz.Close)
	logged := new(bytes.Buffer)
	c := newTestClient(t)
	c.log = zerolog.New(logged).Level(zerolog.DebugLevel)
	c.registrarURLForTest, c.authzURLForTest = srv.URL+"/registrar", authz.URL
	var refused *registrarStatusError
	if err := c.trouterRegisterTransports(context.Background(), "https://trouter.example.invalid/surl/", "endpoint"); !errors.As(err, &refused) ||
		refused.status != http.StatusServiceUnavailable {
		t.Errorf("a refusing registrar: %v, want its status", err)
	}
	c.skype = &Token{Value: "skype-value", ExpiresAt: time.Now().Add(-time.Hour)}
	if err := c.trouterRegisterTransports(context.Background(), "https://trouter.example.invalid/surl/", "endpoint"); err == nil {
		t.Error("a token that cannot be refreshed: registered anyway")
	}
	c.logTrouterSessionEnd(&trouterRegistrationError{step: "renewal", err: &registrarStatusError{app: "TeamsCDLWebWorker", status: 503}})
	var warned, refreshed, debugBodies, ended int
	for _, line := range logLines(t, logged) {
		switch {
		case line.Level == "warn" && line.Message == "Trouter registrar non-2xx" && line.Status == 503 && line.App != "":
			warned++
		case line.Level == "warn" && line.Message == "Trouter registration could not refresh its tokens" &&
			line.Step == "token refresh" && line.ErrorClass == "refresh failed":
			refreshed++
		case line.Level == "debug" && line.Message == "Trouter registrar non-2xx body" &&
			strings.HasPrefix(line.Body, "?FIXTUREREGISTRARBODY") && len(line.Body) <= maxLoggedBodyBytes:
			debugBodies++
		case line.Level == "warn" && line.Message == "Trouter registration failed; reconnecting" &&
			line.Step == "renewal" && line.App == "TeamsCDLWebWorker" && line.Status == 503:
			ended++
		}
	}
	if warned != workRegistrarApps || refreshed != 1 || debugBodies != workRegistrarApps || ended != 1 {
		t.Errorf("warned %d, refreshed %d, debug bodies %d, ended %d:\n%s", warned, refreshed, debugBodies, ended, logged)
	}
	for raw := range strings.Lines(logged.String()) {
		var level struct{ Level string }
		_ = json.Unmarshal([]byte(raw), &level)
		if level.Level != "debug" && (strings.Contains(raw, "FIXTURE") || strings.Contains(raw, "skype-value") || strings.Contains(raw, "auth-value")) {
			t.Errorf("a line above debug holds a body or a token: %s", raw)
		}
	}
}

func TestTrouterRegistrarAnswering3xxIsARefusal(t *testing.T) {
	registrar := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
		w.WriteHeader(http.StatusMultipleChoices)
	}))
	t.Cleanup(registrar.Close)
	authz := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
		http.Error(w, "unused", http.StatusServiceUnavailable)
	}))
	t.Cleanup(authz.Close)
	c := newTestClient(t)
	c.registrarURLForTest, c.authzURLForTest = registrar.URL+"/registrar", authz.URL
	var refused *registrarStatusError
	if err := c.trouterRegisterTransports(context.Background(), "https://trouter.example.invalid/surl/", "endpoint"); !errors.As(err, &refused) ||
		refused.status != http.StatusMultipleChoices {
		t.Errorf("a registrar answering 300: %v, want a refusal with its status", err)
	}
}

func TestTrouterOnlyTheMessagingAppsFailureFailsTheRegistration(t *testing.T) {
	for _, tc := range []struct {
		name, refused string
		drop, failed  bool
	}{
		{"a calling app refused", "SkypeSpacesCallAgent", false, false},
		{"a calling app's connection dropped", "NextGenCalling", true, false},
		{"the messaging app refused", "TeamsCDLWebWorker", false, true},
		{"the messaging app's connection dropped", "TeamsCDLWebWorker", true, true},
	} {
		t.Run(tc.name, func(t *testing.T) {
			registrar := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
				var body struct {
					ClientDescription struct {
						AppID string `json:"appId"`
					} `json:"clientDescription"`
				}
				_ = json.NewDecoder(r.Body).Decode(&body)
				hj, canDrop := w.(http.Hijacker)
				switch {
				case body.ClientDescription.AppID != tc.refused:
					w.WriteHeader(http.StatusOK)
				case tc.drop && canDrop:
					if conn, _, err := hj.Hijack(); err == nil {
						_ = conn.Close()
					}
				default:
					w.WriteHeader(http.StatusForbidden)
				}
			}))
			t.Cleanup(registrar.Close)
			authz := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				http.Error(w, "unused", http.StatusServiceUnavailable)
			}))
			t.Cleanup(authz.Close)
			c := newTestClient(t)
			c.registrarURLForTest, c.authzURLForTest = registrar.URL+"/registrar", authz.URL
			err := c.trouterRegisterTransports(context.Background(), "https://trouter.example.invalid/surl/", "endpoint")
			if (err != nil) != tc.failed {
				t.Errorf("registration error %v; want failed=%v", err, tc.failed)
			}
		})
	}
}

func TestLoggableBodyIsNeverLongerThanTheBody(t *testing.T) {
	bidi := []byte{0xe2, 0x80, 0xae}
	for name, body := range map[string][]byte{
		"invalid bytes": bytes.Repeat([]byte{0xff}, maxLoggedBodyBytes),
		"a cut rune":    append(bytes.Repeat([]byte("a"), maxLoggedBodyBytes-1), bidi[0]),
		"bidi controls": bytes.Repeat(bidi, maxLoggedBodyBytes/len(bidi)),
	} {
		if got := loggableBody(body); len(got) > len(body) || strings.ToValidUTF8(got, "") != got {
			t.Errorf("%s: %d bytes from %d, or not valid UTF-8", name, len(got), len(body))
		}
	}
}

func TestTrouterWaitStartsOverAfterARegisteredSessionsRenewalFails(t *testing.T) {
	up := []string{"1::", `6:::2+["pong"]`}
	f := &fakeTeams{registers: []int{http.StatusOK, http.StatusOK, http.StatusOK}, holdOpen: true,
		frames: [][]string{up, up, up}, registrarFails: []bool{true, true, false, true}, registrations: make(chan int, 8)}
	c, conn, info, waits := fakeTeamsClient(t, f, 3)
	c.resyncNeeded = make(chan struct{}, 8)
	logged := new(syncBuffer)
	c.log = zerolog.New(logged)
	renewals := make(chan time.Time)
	c.trouterTicks = func(d time.Duration) (<-chan time.Time, func()) {
		if d == trouterPingInterval {
			return nil, func() {}
		}
		return renewals, func() {}
	}
	c.wg.Add(1)
	done := make(chan struct{})
	go func() {
		c.runTrouter(conn, info, "endpoint")
		close(done)
	}()
	hang := beforeDeadline(t)
	for registered := false; !registered; {
		select {
		case reg := <-f.registrations:
			registered = reg == 2
		case <-done:
			t.Fatalf("the Trouter loop ended before the third session registered:\n%s", logged)
		case <-hang:
			t.Fatalf("no third registration before the test's deadline:\n%s", logged)
		}
	}
	// The third session counts as up only once its pong is read; a reconnected session asks for a resync then.
	select {
	case <-c.resyncNeeded:
	case <-done:
		t.Fatalf("the Trouter loop ended before the third session came up:\n%s", logged)
	case <-hang:
		t.Fatalf("the third session did not come up before the test's deadline:\n%s", logged)
	}
	select {
	case renewals <- time.Time{}:
	case <-hang:
		t.Fatalf("the renewal never asked for its tick:\n%s", logged)
	}
	select {
	case <-done:
	case <-hang:
		t.Fatalf("the Trouter loop did not end at its third wait:\n%s", logged)
	}
	if want := []time.Duration{5 * time.Second, 10 * time.Second, 5 * time.Second}; !slices.Equal(*waits, want) {
		t.Errorf("waits %v, want %v: two refusals at connect grow the wait, a renewal refused after a registered session starts it over",
			*waits, want)
	}
}
