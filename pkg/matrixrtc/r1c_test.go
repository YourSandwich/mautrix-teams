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
	"crypto/tls"
	"errors"
	"net"
	"net/http"
	"net/http/httptest"
	"os"
	"strings"
	"syscall"
	"testing"

	"github.com/rs/zerolog"
)

const r1cHost = "lk.r1c.example"

var r1cAddr = &net.TCPAddr{IP: net.IPv4(192, 0, 2, 7), Port: 8443}

type r1cWire struct{ err error }

func (w r1cWire) RoundTrip(*http.Request) (*http.Response, error) { return nil, w.err }

// r1cToken posts for a token with a debug logger in ctx and returns what was logged and the error.
func r1cToken(ctx context.Context, client *http.Client, serviceURL string) (string, error) {
	var logged bytes.Buffer
	ctx = zerolog.New(&logged).Level(zerolog.DebugLevel).WithContext(ctx)
	_, _, err := LiveKitToken(ctx, client, Transport{Type: "livekit", ServiceURL: serviceURL}, "!room:hs", "TEAMSCALL",
		r1OpenID)
	return logged.String(), err
}

// r1cCheck wants the class's fixed text, the cause kept for errors.Is, one debug line naming the class and the
// cause's type (causeType, when given), and none of the never strings in the error's text or the log.
func r1cCheck(t *testing.T, logged string, err error, class string, cause error, causeType string, never ...string) {
	t.Helper()
	if want := "post sfu/get: " + class; err == nil || err.Error() != want {
		t.Fatalf("got %v; want %q", err, want)
	}
	if cause != nil && !errors.Is(err, cause) {
		t.Errorf("%v does not keep its cause %v", err, cause)
	}
	if strings.Count(logged, "\n") != 1 || !strings.Contains(logged, `"level":"debug"`) ||
		!strings.Contains(logged, `"class":"`+class+`"`) || !strings.Contains(logged, `"cause_type":"`+causeType) {
		t.Errorf("logged %q; want one debug line with the class and the cause's type %q", logged, causeType)
	}
	for _, s := range never {
		if strings.Contains(err.Error(), s) || strings.Contains(logged, s) {
			t.Errorf("the error %v or the log %q names %q", err, logged, s)
		}
	}
}

func TestR1cAFailedTokenRequestNamesItsClassAndNoAddress(t *testing.T) {
	dnsErr := &net.DNSError{Err: "no such host", Name: r1cHost, IsNotFound: true}
	for _, c := range []struct {
		name, class string
		wire, cause error
	}{
		{"a refused connection", "the connection to the service failed",
			&net.OpError{Op: "dial", Net: "tcp", Addr: r1cAddr, Err: syscall.ECONNREFUSED}, syscall.ECONNREFUSED},
		{"a name that does not resolve", "the service's name did not resolve",
			&net.OpError{Op: "dial", Net: "tcp", Err: dnsErr}, dnsErr},
		{"a dial that timed out", "the request timed out",
			&net.OpError{Op: "dial", Net: "tcp", Addr: r1cAddr, Err: os.ErrDeadlineExceeded}, os.ErrDeadlineExceeded},
	} {
		t.Run(c.name, func(t *testing.T) {
			logged, err := r1cToken(context.Background(), &http.Client{Transport: r1cWire{c.wire}},
				"https://"+r1cHost+":8443/lk/")
			r1cCheck(t, logged, err, c.class, c.cause, "*net.OpError", r1cHost, r1cAddr.String(), "192.0.2.7")
		})
	}
}

func TestR1cAFailureAtARealServiceNamesItsClassAndNoAddress(t *testing.T) {
	srv := httptest.NewTLSServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/bad-location/sfu/get":
			w.Header().Set("Location", "https://"+r1cHost+"/%zz")
			w.WriteHeader(http.StatusTemporaryRedirect)
		case "/to-http/sfu/get":
			http.Redirect(w, r, "http://"+r1cHost+"/sfu/get", http.StatusTemporaryRedirect)
		default:
			_, _ = w.Write([]byte(r1bAnswer))
		}
	}))
	t.Cleanup(srv.Close)
	addr := srv.Listener.Addr().String()
	_, port, _ := net.SplitHostPort(addr)
	t.Run("a Location that does not parse", func(t *testing.T) {
		logged, err := r1cToken(context.Background(), srv.Client(), srv.URL+"/bad-location/")
		r1cCheck(t, logged, err, "the request to the service failed", nil, "", r1cHost, addr, ":"+port)
	})
	t.Run("a redirect to http", func(t *testing.T) {
		logged, err := r1cToken(context.Background(), srv.Client(), srv.URL+"/to-http/")
		r1cCheck(t, logged, err, "a redirect was not to an https URL with a host", ErrInsecureServiceURL, "",
			r1cHost, addr, ":"+port)
	})
	t.Run("a canceled request", func(t *testing.T) {
		ctx, cancel := context.WithCancel(context.Background())
		cancel()
		logged, err := r1cToken(ctx, srv.Client(), srv.URL+"/lk/")
		r1cCheck(t, logged, err, "the request was canceled", context.Canceled, "", addr, ":"+port)
	})
	t.Run("a certificate for another name", func(t *testing.T) {
		tr := srv.Client().Transport.(*http.Transport).Clone()
		tr.DialContext = func(ctx context.Context, network, _ string) (net.Conn, error) {
			var d net.Dialer
			return d.DialContext(ctx, network, addr)
		}
		logged, err := r1cToken(context.Background(), &http.Client{Transport: tr}, "https://"+r1cHost+"/lk/")
		r1cCheck(t, logged, err, "the service's certificate was refused", nil, "*tls.CertificateVerificationError",
			r1cHost, addr, ":"+port)
		var certErr *tls.CertificateVerificationError
		if !errors.As(err, &certErr) {
			t.Errorf("%v does not keep its certificate error", err)
		}
	})
}
