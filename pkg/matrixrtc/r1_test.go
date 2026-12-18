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
	"context"
	"errors"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"

	"maunium.net/go/mautrix"
)

var r1OpenID = &mautrix.RespOpenIDToken{AccessToken: "oid", ExpiresIn: 3600, MatrixServerName: "hs", TokenType: "Bearer"}

// r1Wire counts the requests that reach it and answers none, so a refusal shows that no token left.
type r1Wire struct{ requests int }

func (w *r1Wire) RoundTrip(*http.Request) (*http.Response, error) {
	w.requests++
	return nil, errors.New("r1Wire answers nothing")
}

func TestR1TheTokenGoesOnlyToAnAbsoluteHTTPSURL(t *testing.T) {
	for _, tc := range []struct{ name, serviceURL string }{
		{"plain http", "http://lk.r1.example/livekit/jwt/"},
		{"no scheme", "lk.r1.example/livekit/jwt/"},
		{"a relative path", "/livekit/jwt/"},
		{"an empty host", "https:///livekit/jwt/"},
		{"a port without a host", "https://:443/livekit/jwt/"},
		{"https without slashes", "https:lk.r1.example/livekit/jwt/"},
		{"empty", ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			wire := &r1Wire{}
			_, _, err := LiveKitToken(context.Background(), &http.Client{Transport: wire},
				Transport{Type: "livekit", ServiceURL: tc.serviceURL}, "!room:hs", "TEAMSCALL", r1OpenID)
			if !errors.Is(err, ErrInsecureServiceURL) || wire.requests != 0 {
				t.Errorf("%v after %d requests; want ErrInsecureServiceURL and none", err, wire.requests)
			}
			if err != nil && strings.Contains(err.Error(), "livekit/jwt") {
				t.Errorf("the error carries the URL: %v", err)
			}
		})
	}
}

func TestR1AnHTTPSURLInAnyCaseStillGetsItsToken(t *testing.T) {
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodPost || r.URL.Path != "/livekit/jwt/sfu/get" {
			t.Errorf("unexpected %s %s", r.Method, r.URL.Path)
		}
		_, _ = w.Write([]byte(`{"url":"wss://lk.example","jwt":"token"}`))
	}))
	t.Cleanup(srv.Close)
	rest := strings.TrimPrefix(srv.URL, "https") + "/livekit/jwt/"
	for _, scheme := range []string{"https", "HTTPS", "HtTpS"} {
		t.Run(scheme, func(t *testing.T) {
			url, token, err := LiveKitToken(context.Background(), srv.Client(),
				Transport{Type: "livekit", ServiceURL: scheme + rest}, "!room:hs", "TEAMSCALL", r1OpenID)
			if err != nil || url != "wss://lk.example" || token != "token" {
				t.Errorf("got %q %q %v", url, token, err)
			}
		})
	}
}
