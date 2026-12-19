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
	"context"
	"encoding/json"
	"errors"
	"net/http"
	"net/http/httptest"
	"net/url"
	"strconv"
	"strings"
	"syscall"
	"testing"
	"time"

	"github.com/rs/zerolog"
)

// aboveDebug is every logged line whose level is info or higher, as raw JSON.
func aboveDebug(t *testing.T, logged *bytes.Buffer) []string {
	t.Helper()
	var out []string
	for raw := range strings.Lines(logged.String()) {
		var line struct {
			Level string `json:"level"`
		}
		if err := json.Unmarshal([]byte(raw), &line); err != nil {
			t.Fatalf("log line %q: %v", raw, err)
		}
		if line.Level != "debug" && line.Level != "trace" {
			out = append(out, raw)
		}
	}
	return out
}

func TestTrouterUnpackFailureWarnsWithoutTheRequestURL(t *testing.T) {
	const private = "surl/private-path-7f3a"
	frame := `3:::{"id":1,"method":"POST","url":"https://trouter.example.invalid/` + private + `/messaging","headers":{},"body":"H4sI%%%"}`
	c, conn, info, _ := fakeTeamsClient(t, &fakeTeams{registers: []int{http.StatusOK}, frames: [][]string{{"1::", frame}}}, 1)
	logged := new(bytes.Buffer)
	c.log = zerolog.New(logged)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	warned := false
	for _, raw := range aboveDebug(t, logged) {
		warned = warned || strings.Contains(raw, "dropped a gzipped body")
		if strings.Contains(raw, private) {
			t.Errorf("a line above debug holds the request's URL: %s", raw)
		}
	}
	if !warned {
		t.Errorf("no warning for the body that didn't unpack in %q", logged.String())
	}
}

func TestTeamsErrorsNameTheStatusNotTheAddressOrTheAnswer(t *testing.T) {
	const path, answer = "/private/path-9c1e", "private-answer-2b7d"
	for _, status := range []int{http.StatusForbidden, http.StatusBadRequest, http.StatusInternalServerError} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
			w.WriteHeader(status)
			_, _ = w.Write([]byte(answer))
		}))
		logged := new(bytes.Buffer)
		c := newTestClient(t)
		c.log = zerolog.New(logged)
		err := c.doJSON(context.Background(), http.MethodGet, srv.URL+path, AuthNone, nil, nil)
		srv.Close()
		switch {
		case err == nil || strings.Contains(err.Error(), path) || strings.Contains(err.Error(), answer):
			t.Errorf("status %d: error %v, want neither the address nor the answer", status, err)
		case status == http.StatusForbidden && !errors.Is(err, ErrForbidden):
			t.Errorf("status 403: error %v is not ErrForbidden", err)
		case status != http.StatusForbidden && !strings.Contains(err.Error(), strconv.Itoa(status)):
			t.Errorf("status %d: error %v does not name the status", status, err)
		case !strings.Contains(logged.String(), answer):
			t.Errorf("status %d: the debug log %q lost the answer", status, logged.String())
		}
	}
}

func TestDownloadErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const host, item, answer = "contoso-my.sharepoint.com", "private-item-5c2e", "private-answer-8f1d"
	file := SharedFile{Name: "x.pdf", ItemID: item, FileURL: "https://" + host + "/personal/a_contoso_com/Documents/x.pdf",
		ShareURL: "https://" + host + "/:b:/g/personal/a_contoso_com/private-share-3a1b"}
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, status := range []int{http.StatusBadRequest, http.StatusInternalServerError, 0} {
		addr := closed.Listener.Addr().String()
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(answer))
			}))
			defer srv.Close()
			addr = srv.Listener.Addr().String()
		}
		logged := new(bytes.Buffer)
		c := newTestClient(t)
		c.log = zerolog.New(logged)
		c.http.Transport = roundTripFunc(func(r *http.Request) (*http.Response, error) {
			r = r.Clone(r.Context())
			r.URL.Scheme, r.URL.Host = "http", addr
			return http.DefaultTransport.RoundTrip(r)
		})
		c.graphAuth = &Token{Value: "graph-value", ExpiresAt: time.Now().Add(time.Hour)}
		c.sharePointAuth = map[string]*Token{host: {Value: "sharepoint-value", ExpiresAt: time.Now().Add(time.Hour)}}
		_, _, err := c.FetchSharedFile(context.Background(), file)
		switch {
		case err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "contoso") ||
			strings.Contains(err.Error(), item) || strings.Contains(err.Error(), answer):
			t.Errorf("status %d: error %v, want neither an address nor the answer", status, err)
		case status > 0 && !strings.Contains(err.Error(), strconv.Itoa(status)):
			t.Errorf("status %d: error %v does not name the status", status, err)
		case status > 0 && !strings.Contains(logged.String(), answer):
			t.Errorf("status %d: the debug log %q lost the answer", status, logged.String())
		}
	}
}

func TestTranscriptErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const answer = "private-answer-0e4b"
	refusing := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
		w.WriteHeader(http.StatusInternalServerError)
		_, _ = w.Write([]byte(answer))
	}))
	defer refusing.Close()
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for name, endpoint := range map[string]string{
		"a malformed address": "https://private-host-1f2e/recap/%zz",
		"a refusal":           refusing.URL + "/private-path-1f2e/content",
		"no connection":       closed.URL + "/private-path-1f2e/content",
	} {
		c := newTestClient(t)
		u, _ := url.Parse(strings.Replace(endpoint, "%zz", "", 1))
		c.sharePointAuth = map[string]*Token{u.Host: {Value: "sharepoint-value", ExpiresAt: time.Now().Add(time.Hour)}}
		_, err := c.fetchTranscript(context.Background(), endpoint)
		if err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "1f2e") || strings.Contains(err.Error(), answer) {
			t.Errorf("%s: error %v, want neither the address nor the answer", name, err)
		}
	}
}

func TestPresenceErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const answer = "private-answer-9a3d"
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, status := range []int{http.StatusBadRequest, http.StatusInternalServerError, 0} {
		base := closed.URL
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(answer))
			}))
			defer srv.Close()
			base = srv.URL
		}
		logged := new(bytes.Buffer)
		c := newTestClient(t)
		c.log = zerolog.New(logged)
		c.presenceAuth = &Token{Value: "presence-value", ExpiresAt: time.Now().Add(time.Hour)}
		c.presenceBase = base
		_, err := c.GetPresence(context.Background(), []string{"8:orgid:00000000-0000-0000-0000-00000000000c"})
		switch {
		case err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "getpresence") || strings.Contains(err.Error(), answer):
			t.Errorf("status %d: error %v, want neither the address nor the answer", status, err)
		case status > 0 && !strings.Contains(err.Error(), strconv.Itoa(status)):
			t.Errorf("status %d: error %v does not name the status", status, err)
		case status > 0 && !strings.Contains(logged.String(), answer):
			t.Errorf("status %d: the debug log %q lost the answer", status, logged.String())
		}
	}
}

// redirectedClient is a test client whose requests to any host reach addr, with every token of its own set.
func redirectedClient(t *testing.T, logged *bytes.Buffer, addr string) *Client {
	t.Helper()
	c := newTestClient(t)
	c.log = zerolog.New(logged)
	c.http.Transport = roundTripFunc(func(r *http.Request) (*http.Response, error) {
		r = r.Clone(r.Context())
		r.URL.Scheme, r.URL.Host = "http", addr
		return http.DefaultTransport.RoundTrip(r)
	})
	later := time.Now().Add(time.Hour)
	c.csaAuth, c.searchAuth, c.delveAuth = &Token{Value: "csa", ExpiresAt: later}, &Token{Value: "search", ExpiresAt: later},
		&Token{Value: "delve", ExpiresAt: later}
	return c
}

func TestContactsErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const answer = "private-answer-77aa"
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	calls := map[string]func(ctx context.Context, c *Client) error{
		"teams list": func(ctx context.Context, c *Client) error {
			_, err := c.listTeamsRequest(ctx, "https://teams.microsoft.com/private-path-77aa/teams")
			return err
		},
		"picture": func(ctx context.Context, c *Client) error {
			_, _, err := c.fetchPicture(ctx, "/private-picture-77aa/$value")
			return err
		},
		"people search": func(ctx context.Context, c *Client) error {
			_, err := c.SearchUsers(ctx, "private-query-77aa")
			return err
		},
		"person card": func(ctx context.Context, c *Client) error {
			_, err := c.FetchPersonCard(ctx, "8:orgid:private-person-77aa")
			return err
		},
	}
	for _, status := range []int{http.StatusBadRequest, http.StatusInternalServerError, 0} {
		addr := closed.Listener.Addr().String()
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(answer))
			}))
			defer srv.Close()
			addr = srv.Listener.Addr().String()
		}
		for name, call := range calls {
			logged := new(bytes.Buffer)
			err := call(context.Background(), redirectedClient(t, logged, addr))
			switch {
			case err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "77aa"):
				t.Errorf("%s, status %d: error %v, want neither the address nor the answer", name, status, err)
			case status > 0 && !strings.Contains(err.Error(), strconv.Itoa(status)):
				t.Errorf("%s, status %d: error %v does not name the status", name, status, err)
			case status > 0 && !strings.Contains(logged.String(), answer):
				t.Errorf("%s, status %d: the debug log %q lost the answer", name, status, logged.String())
			}
		}
	}
}

func TestTrouterRequestErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const answer = "private-answer-55b1"
	info := &trouterInfo{SocketIO: "https://private-socket-55b1.trouter.example/"}
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, status := range []int{http.StatusBadRequest, http.StatusInternalServerError, http.StatusOK, 0} {
		addr := closed.Listener.Addr().String()
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(":" + answer))
			}))
			defer srv.Close()
			addr = srv.Listener.Addr().String()
		}
		logged := new(bytes.Buffer)
		c := redirectedClient(t, logged, addr)
		_, regErr := c.trouterRegisterOnce(context.Background(), "endpoint-55b1")
		_, sessionErr := c.trouterSession(context.Background(), info, "endpoint-55b1")
		c.registrarURLForTest = "https://registrar.example/private-registrar-55b1"
		transportErr := c.trouterRegisterTransports(context.Background(), "https://surl.example/private-surl-55b1/", "endpoint-55b1")
		for name, err := range map[string]error{"registration": regErr, "session": sessionErr, "transports": transportErr} {
			if status == http.StatusOK && name != "session" {
				continue
			}
			if err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "55b1") {
				t.Errorf("%s, status %d: error %v, want neither an address nor the answer", name, status, err)
			}
		}
		for _, raw := range aboveDebug(t, logged) {
			if strings.Contains(raw, "://") || strings.Contains(raw, "55b1") {
				t.Errorf("status %d: a line above debug holds an address or the answer: %s", status, raw)
			}
		}
	}
}

func TestSignInErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const refusal = `{"error":"invalid_request","error_description":"AADSTS90002: private-desc-31c7 for a@private-31c7.example"}`
	answering := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
		w.WriteHeader(http.StatusBadRequest)
		_, _ = w.Write([]byte(refusal))
	}))
	defer answering.Close()
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, srv := range []*httptest.Server{answering, closed} {
		addr := srv.Listener.Addr().String()
		redirected := &http.Client{Transport: roundTripFunc(func(r *http.Request) (*http.Response, error) {
			r = r.Clone(r.Context())
			r.URL.Scheme, r.URL.Host = "http", addr
			return http.DefaultTransport.RoundTrip(r)
		})}
		logged := new(bytes.Buffer)
		c := redirectedClient(t, logged, addr)
		c.refresh = "refresh-value"
		c.tokenEndpointForTest, c.authzURLForTest = "https://login.example/private-31c7/token", "https://authz.example/private-31c7"
		_, refreshErr := c.refreshScope(context.Background(), "https://private-31c7.example/.default", "", false)
		skypeErr := c.requestSkypeToken(context.Background(), "bearer-value")
		_, startErr := StartDeviceCode(context.Background(), redirected, "00000000-0000-0000-0000-0000000000aa", false)
		_, pollErr := PollDeviceCode(context.Background(), redirected, "00000000-0000-0000-0000-0000000000aa", false, "device-code", time.Millisecond)
		_, exchangeErr := ExchangeAuthCode(context.Background(), redirected, "00000000-0000-0000-0000-0000000000aa", false, "code", "verifier")
		for name, err := range map[string]error{"scope refresh": refreshErr, "skype token": skypeErr, "device code": startErr,
			"device code poll": pollErr, "code exchange": exchangeErr} {
			if err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "31c7") {
				t.Errorf("%s via %s: error %v, want neither an address nor the answer", name, addr, err)
			}
		}
		if srv == answering && !strings.Contains(refreshErr.Error(), "invalid_request (AADSTS90002)") {
			t.Errorf("the scope refresh's error %v lost the error's name or code", refreshErr)
		}
	}
}

func TestRequestErrorsNameNeitherTheAddressNorTheAnswer(t *testing.T) {
	const answer = "private-answer-6e2f"
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, status := range []int{http.StatusBadRequest, http.StatusInternalServerError, http.StatusUnauthorized, 0} {
		addr := closed.Listener.Addr().String()
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(answer))
			}))
			defer srv.Close()
			addr = srv.Listener.Addr().String()
		}
		logged := new(bytes.Buffer)
		c := redirectedClient(t, logged, addr)
		c.ic3Auth = &Token{Value: "ic3-value", ExpiresAt: time.Now().Add(time.Hour)}
		call := &Call{c: c, surl: "https://t/s/", endpointID: "ep-1"}
		_, callErr := call.send(context.Background(), http.MethodPost, "https://calls.example/private-path-6e2f", "msg-1", false, []byte("{}"), nil)
		errs := map[string]error{"call": callErr}
		if status == 0 {
			errs["teams api"] = c.doJSON(context.Background(), http.MethodGet, "https://teams.example/private-path-6e2f", AuthNone, nil, nil)
			_, errs["ams upload"] = c.uploadAMS(context.Background(), "19:private-6e2f@thread.v2", "a.png", "image/png", []byte("x"), "skype-value")
		}
		for name, err := range errs {
			if err == nil || strings.Contains(err.Error(), "://") || strings.Contains(err.Error(), "6e2f") {
				t.Errorf("%s, status %d: error %v, want neither an address nor the answer", name, status, err)
			}
		}
		if status == http.StatusUnauthorized && !errors.Is(callErr, ErrTokenExpired) {
			t.Errorf("status 401: the call's error %v is not ErrTokenExpired", callErr)
		}
	}
}

func TestBearerErrorsNameNeitherTheFileNorTheAnswer(t *testing.T) {
	const name, answer = "private-name-4e1a.pdf", "private-answer-6d0c"
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for _, status := range []int{http.StatusForbidden, http.StatusBadRequest, http.StatusInternalServerError, 0} {
		base := closed.URL
		if status != 0 {
			srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(status)
				_, _ = w.Write([]byte(answer))
			}))
			defer srv.Close()
			base = srv.URL
		}
		err := newTestClient(t).bearerJSON(context.Background(), http.MethodPut, base+"/drive/root:/Files/"+name+":/content", "token-value",
			strings.NewReader("data"), "application/octet-stream", nil)
		switch {
		case err == nil || strings.Contains(err.Error(), name) || strings.Contains(err.Error(), answer):
			t.Errorf("status %d: error %v, want neither the file's name nor the answer", status, err)
		case status == http.StatusForbidden && !errors.Is(err, ErrForbidden):
			t.Errorf("status 403: error %v is not ErrForbidden", err)
		case status > 0 && status != http.StatusForbidden && !strings.Contains(err.Error(), strconv.Itoa(status)):
			t.Errorf("status %d: error %v does not name the status", status, err)
		}
	}
}

func TestARefusedRequestNamesTheCauseNotTheAddress(t *testing.T) {
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	addr := closed.Listener.Addr().String()
	toClosed := &http.Client{Transport: roundTripFunc(func(r *http.Request) (*http.Response, error) {
		r = r.Clone(r.Context())
		r.URL.Scheme, r.URL.Host = "http", addr
		return http.DefaultTransport.RoundTrip(r)
	})}
	for _, row := range []struct {
		want string
		call func(ctx context.Context, log zerolog.Logger) error
	}{
		{"Get: dial tcp: connection refused", func(ctx context.Context, log zerolog.Logger) error {
			c := newTestClient(t)
			c.log = log
			return c.doJSON(ctx, http.MethodGet, closed.URL+"/private-path-61c0", AuthNone, nil, nil)
		}},
		{"devicecode: Post: dial tcp: connection refused", func(ctx context.Context, log zerolog.Logger) error {
			_, err := StartDeviceCode(log.WithContext(ctx), toClosed, "private-tenant-61c0", false)
			return err
		}},
	} {
		logged := new(bytes.Buffer)
		err := row.call(context.Background(), zerolog.New(logged))
		switch {
		case err == nil || err.Error() != row.want:
			t.Errorf("error %v, want %q", err, row.want)
		case !errors.Is(err, syscall.ECONNREFUSED):
			t.Errorf("error %v does not unwrap to the refusal", err)
		case len(aboveDebug(t, logged)) > 0 || !strings.Contains(logged.String(), addr):
			t.Errorf("%s: logged %q, want the address on debug lines only", row.want, logged.String())
		}
	}
}
