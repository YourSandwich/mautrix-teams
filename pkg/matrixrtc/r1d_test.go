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
	"io"
	"net"
	"net/http"
	"strings"
	"syscall"
	"testing"
)

type r1dAnswer struct {
	status int
	body   io.Reader
}

func (a r1dAnswer) RoundTrip(req *http.Request) (*http.Response, error) {
	return &http.Response{StatusCode: a.status, Header: http.Header{}, Body: io.NopCloser(a.body), Request: req}, nil
}

// r1dBreak gives its text, then fails as a connection to r1cAddr that was reset.
type r1dBreak struct{ text *strings.Reader }

func (b r1dBreak) Read(p []byte) (int, error) {
	if b.text.Len() > 0 {
		return b.text.Read(p)
	}
	return 0, &net.OpError{Op: "read", Net: "tcp", Addr: r1cAddr, Err: syscall.ECONNRESET}
}

func TestR1dAFailedAnswerNamesNoServiceDetail(t *testing.T) {
	var (
		syntaxErr *json.SyntaxError
		typeErr   *json.UnmarshalTypeError
	)
	for _, c := range []struct {
		name, class string
		answer      r1dAnswer
		cause       func(error) bool
	}{
		{"an error status", "the service answered 502",
			r1dAnswer{http.StatusBadGateway, strings.NewReader("502 from " + r1cHost + " at " + r1cAddr.String())},
			func(error) bool { return true }},
		{"an answer that breaks off", "the connection to the service failed",
			r1dAnswer{http.StatusOK, r1dBreak{strings.NewReader(`{"url":"wss://`)}},
			func(err error) bool { return errors.Is(err, syscall.ECONNRESET) }},
		{"an answer that is no JSON", "the service's answer is not the expected JSON",
			r1dAnswer{http.StatusOK, strings.NewReader("<html>" + r1cHost + "</html>")},
			func(err error) bool { return errors.As(err, &syntaxErr) }},
		{"an answer of the wrong JSON type", "the service's answer is not the expected JSON",
			r1dAnswer{http.StatusOK, strings.NewReader(`{"url":5,"jwt":"` + r1cHost + `"}`)},
			func(err error) bool { return errors.As(err, &typeErr) }},
	} {
		t.Run(c.name, func(t *testing.T) {
			logged, err := r1cToken(context.Background(), &http.Client{Transport: c.answer}, "https://"+r1cHost+"/lk/")
			if want := "post sfu/get: " + c.class; err == nil || err.Error() != want {
				t.Fatalf("got %v; want %q", err, want)
			}
			if !c.cause(err) {
				t.Errorf("%v does not keep its cause", err)
			}
			for _, s := range []string{r1cHost, r1cAddr.String(), "192.0.2.7"} {
				if strings.Contains(err.Error(), s) || strings.Contains(logged, s) {
					t.Errorf("the error %v or the log %q names %q", err, logged, s)
				}
			}
		})
	}
}
