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
	"encoding/json"
	"errors"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"
)

const r1bAnswer = `{"url":"wss://lk.example","jwt":"token"}`

func TestR1bARedirectToPlainHTTPIsNotFollowed(t *testing.T) {
	var reached atomic.Int32
	target := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		reached.Add(1)
		_, _ = w.Write([]byte(r1bAnswer))
	}))
	t.Cleanup(target.Close)
	for _, status := range []int{http.StatusTemporaryRedirect, http.StatusPermanentRedirect, http.StatusFound} {
		t.Run(http.StatusText(status), func(t *testing.T) {
			srv := httptest.NewTLSServer(http.RedirectHandler(target.URL+"/livekit/jwt/sfu/get", status))
			t.Cleanup(srv.Close)
			_, _, err := LiveKitToken(context.Background(), srv.Client(),
				Transport{Type: "livekit", ServiceURL: srv.URL + "/livekit/jwt/"}, "!room:hs", "TEAMSCALL", r1OpenID)
			if !errors.Is(err, ErrInsecureServiceURL) || reached.Load() != 0 {
				t.Errorf("%v with %d requests at the http target; want ErrInsecureServiceURL and none", err, reached.Load())
			}
			if err != nil && (strings.Contains(err.Error(), target.Listener.Addr().String()) ||
				strings.Contains(err.Error(), srv.Listener.Addr().String())) {
				t.Errorf("the error names an address: %v", err)
			}
		})
	}
}

func TestR1bARedirectToHTTPSStillCarriesTheToken(t *testing.T) {
	var got map[string]any
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/old/sfu/get":
			http.Redirect(w, r, "/livekit/jwt/sfu/get", http.StatusTemporaryRedirect)
		case "/livekit/jwt/sfu/get":
			_ = json.NewDecoder(r.Body).Decode(&got)
			_, _ = w.Write([]byte(r1bAnswer))
		default:
			t.Errorf("unexpected %s %s", r.Method, r.URL.Path)
		}
	}))
	t.Cleanup(srv.Close)
	url, token, err := LiveKitToken(context.Background(), srv.Client(),
		Transport{Type: "livekit", ServiceURL: srv.URL + "/old/"}, "!room:hs", "TEAMSCALL", r1OpenID)
	oid, _ := got["openid_token"].(map[string]any)
	if err != nil || url != "wss://lk.example" || token != "token" || oid["access_token"] != "oid" {
		t.Errorf("got %q %q %v, body %v", url, token, err, got)
	}
}

func TestR1bARedirectLoopStopsAfterTenRequests(t *testing.T) {
	var requests atomic.Int32
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		// Past Go's limit of ten the loop ends with a token, so a policy without the limit shows as a success.
		if requests.Add(1) > 12 {
			_, _ = w.Write([]byte(r1bAnswer))
			return
		}
		http.Redirect(w, r, r.URL.Path, http.StatusTemporaryRedirect)
	}))
	t.Cleanup(srv.Close)
	_, _, err := LiveKitToken(context.Background(), srv.Client(),
		Transport{Type: "livekit", ServiceURL: srv.URL + "/livekit/jwt/"}, "!room:hs", "TEAMSCALL", r1OpenID)
	if err == nil || requests.Load() != 10 {
		t.Errorf("%v after %d requests; want an error after 10", err, requests.Load())
	}
}

var errR1bWire = errors.New("r1b wire down")

type r1bWire struct{}

func (r1bWire) RoundTrip(*http.Request) (*http.Response, error) { return nil, errR1bWire }

func TestR1bAFailedPostKeepsItsCauseAndNamesNoURL(t *testing.T) {
	_, _, err := LiveKitToken(context.Background(), &http.Client{Transport: r1bWire{}},
		Transport{Type: "livekit", ServiceURL: "https://lk.r1b.example/livekit/jwt/"}, "!room:hs", "TEAMSCALL", r1OpenID)
	if !errors.Is(err, errR1bWire) || strings.Contains(err.Error(), "lk.r1b.example") {
		t.Errorf("%v; want the wire's error without the URL", err)
	}
}
