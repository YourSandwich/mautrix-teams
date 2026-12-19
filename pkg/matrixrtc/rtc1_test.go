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
	"net/http"
	"net/http/httptest"
	"strings"
	"syscall"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix"
)

const rtc1WellKnown = `{"org.matrix.msc4143.rtc_foci":[{"type":"livekit","livekit_service_url":"https://hs.example/well-known-jwt"}]}`

// rtc1Homeserver serves the stable transports endpoint with transports (status 200 unless given) and .well-known
// with wellKnown (404 when empty), over TLS as DiscoverTransport needs.
func rtc1Homeserver(t *testing.T, status int, transports, wellKnown string) (*mautrix.Client, *http.Client, string) {
	t.Helper()
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/_matrix/client/v1/rtc/transports":
			w.WriteHeader(status)
			_, _ = w.Write([]byte(transports))
		case "/.well-known/matrix/client":
			if wellKnown == "" {
				w.WriteHeader(http.StatusNotFound)
				return
			}
			_, _ = w.Write([]byte(wellKnown))
		default:
			t.Errorf("unexpected %s %s", r.Method, r.URL.Path)
			w.WriteHeader(http.StatusNotFound)
		}
	}))
	t.Cleanup(srv.Close)
	cli, err := mautrix.NewClient(srv.URL, "@bot:hs.example", "token")
	if err != nil {
		t.Fatal(err)
	}
	cli.Client = srv.Client()
	return cli, srv.Client(), srv.Listener.Addr().String()
}

func TestRtc1WellKnownReadStaysAsItIs(t *testing.T) {
	_, client, serverName := rtc1Homeserver(t, http.StatusOK, "", rtc1WellKnown)
	got, err := DiscoverTransport(context.Background(), client, serverName)
	if err != nil || got != (Transport{Type: "livekit", ServiceURL: "https://hs.example/well-known-jwt"}) {
		t.Errorf("DiscoverTransport: %+v, %v", got, err)
	}
}

func TestRtc1TheStableTransportsEndpointComesFirst(t *testing.T) {
	const listed = "https://hs.example/listed-jwt"
	for _, tc := range []struct {
		name, transports string
		status           int
		want, source     string
	}{
		{"spec v1.20's shape with a livekit transport", `{"transports":[{"type":"org.example.transport","org.example.url":"wss://x"},` +
			`{"type":"livekit","livekit_service_url":"` + listed + `"}]}`, http.StatusOK, listed, SourceRTCTransports},
		{"a null entry before it", `{"transports":[null,{"type":"livekit","livekit_service_url":"` + listed + `"}]}`,
			http.StatusOK, listed, SourceRTCTransports},
		{"no livekit transport", `{"transports":[{"type":"org.example.transport","livekit_service_url":"https://hs.example/other"}]}`,
			http.StatusOK, "https://hs.example/well-known-jwt", SourceWellKnown},
		{"a livekit transport without its url", `{"transports":[{"type":"livekit"}]}`,
			http.StatusOK, "https://hs.example/well-known-jwt", SourceWellKnown},
		{"mautrix's key alone", `{"rtc_transports":[{"type":"livekit","livekit_service_url":"` + listed + `"}]}`,
			http.StatusOK, "https://hs.example/well-known-jwt", SourceWellKnown},
		{"no such endpoint", `{"errcode":"M_UNRECOGNIZED","error":"Unrecognized request"}`,
			http.StatusNotFound, "https://hs.example/well-known-jwt", SourceWellKnown},
	} {
		t.Run(tc.name, func(t *testing.T) {
			cli, client, serverName := rtc1Homeserver(t, tc.status, tc.transports, rtc1WellKnown)
			got, source, err := FindTransport(context.Background(), cli, client, serverName)
			if err != nil || got != (Transport{Type: "livekit", ServiceURL: tc.want}) || source != tc.source {
				t.Errorf("%+v from %q, %v; want %s from %q", got, source, err, tc.want, tc.source)
			}
		})
	}
}

func TestRtc1AFailedWellKnownReadNamesTheCauseNotTheServer(t *testing.T) {
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	serverName := closed.Listener.Addr().String()
	var logged bytes.Buffer
	_, err := DiscoverTransport(zerolog.New(&logged).WithContext(context.Background()), http.DefaultClient, serverName)
	var line struct{ Level, Error string }
	switch {
	case err == nil || err.Error() != "Get: dial tcp: connection refused":
		t.Errorf("DiscoverTransport: %v, want the cause's class only", err)
	case !errors.Is(err, syscall.ECONNREFUSED):
		t.Errorf("DiscoverTransport: %v does not unwrap to the refusal", err)
	case json.Unmarshal(logged.Bytes(), &line) != nil || line.Level != "debug" || !strings.Contains(line.Error, serverName):
		t.Errorf("logged %q, want the whole error on one debug line", logged.String())
	}
}

func TestRtc1NoTransportAnywhereIsAnError(t *testing.T) {
	cli, client, serverName := rtc1Homeserver(t, http.StatusOK, `{"transports":[]}`, "")
	if got, _, err := FindTransport(context.Background(), cli, client, serverName); err == nil {
		t.Errorf("FindTransport: %+v and no error; want one", got)
	}
}
