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
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"slices"
	"sync"
	"testing"
	"time"
)

// r23Controller serves a call's updateEndpointState and the token endpoint,
// and records the bearer and body of each controller request.
type r23Controller struct {
	reject        func(bearer string) bool
	refuseRefresh bool

	mu        sync.Mutex
	bearers   []string
	bodies    []string
	refreshes int
}

func (f *r23Controller) seen() (bearers, bodies []string, refreshes int) {
	f.mu.Lock()
	defer f.mu.Unlock()
	return slices.Clone(f.bearers), slices.Clone(f.bodies), f.refreshes
}

func newR23Call(t *testing.T, f *r23Controller) (context.Context, *Client, *Call) {
	t.Helper()
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		switch r.URL.Path {
		case "/token":
			f.mu.Lock()
			f.refreshes++
			n := f.refreshes
			f.mu.Unlock()
			if f.refuseRefresh {
				w.WriteHeader(http.StatusBadRequest)
				fmt.Fprint(w, `{"error":"invalid_grant","error_description":"refused"}`)
				return
			}
			fmt.Fprintf(w, `{"access_token":"ic3-new-%d","expires_in":3600}`, n)
		case "/cc/1/updateEndpointState":
			body, _ := io.ReadAll(r.Body)
			bearer := r.Header.Get("Authorization")
			f.mu.Lock()
			f.bearers = append(f.bearers, bearer)
			f.bodies = append(f.bodies, string(body))
			f.mu.Unlock()
			if f.reject != nil && f.reject(bearer) {
				http.Error(w, `{"errorCode":401}`, http.StatusUnauthorized)
			}
		default:
			t.Errorf("unexpected %s", r.URL)
		}
	}))
	t.Cleanup(srv.Close)
	c := newClientAt(t, "http://unused")
	c.tokenEndpointForTest, c.refresh = srv.URL+"/token", "refresh-value"
	c.ic3Auth = &Token{Value: "ic3-old", ExpiresAt: time.Now().Add(time.Hour)}
	surl := "https://trouter.test/v4/f/abc/"
	c.trouterSURL.Store(&surl)
	c.calling = callingEndpoints{conversationURL: srv.URL + "/epconv", region: "emea", partition: "emea02"}
	ctx, cancel := context.WithTimeout(context.Background(), 5*time.Second)
	t.Cleanup(cancel)
	call, err := c.newCall(ctx, "")
	if err != nil {
		t.Fatal(err)
	}
	call.controller = srv.URL + "/cc/1"
	return ctx, c, call
}

func setIC3(c *Client, tok *Token) {
	c.tokenLock.Lock()
	c.ic3Auth = tok
	c.tokenLock.Unlock()
}

func TestR23MuteTakesTheTokenCurrentAtTheRequest(t *testing.T) {
	f := &r23Controller{}
	ctx, c, call := newR23Call(t, f)
	setIC3(c, &Token{Value: "ic3-current", ExpiresAt: time.Now().Add(time.Hour)})
	if err := call.SetMuted(ctx, true); err != nil {
		t.Fatal(err)
	}
	if bearers, _, refreshes := f.seen(); !slices.Equal(bearers, []string{"Bearer ic3-current"}) || refreshes != 0 {
		t.Errorf("bearers %v after %d refreshes, want the current token and no refresh", bearers, refreshes)
	}
}

func TestR23MuteRefreshesATokenThatExpiredDuringTheCall(t *testing.T) {
	f := &r23Controller{}
	ctx, c, call := newR23Call(t, f)
	setIC3(c, &Token{Value: "ic3-old", ExpiresAt: time.Now().Add(-time.Minute)})
	if err := call.SetMuted(ctx, true); err != nil {
		t.Fatal(err)
	}
	if bearers, _, refreshes := f.seen(); !slices.Equal(bearers, []string{"Bearer ic3-new-1"}) || refreshes != 1 {
		t.Errorf("bearers %v after %d refreshes, want one refresh and its token", bearers, refreshes)
	}
}

func TestR23MuteRefreshesOnceAfterA401AndResendsTheSameUpdate(t *testing.T) {
	f := &r23Controller{reject: func(bearer string) bool { return bearer == "Bearer ic3-old" }}
	ctx, _, call := newR23Call(t, f)
	if err := call.SetMuted(ctx, true); err != nil {
		t.Fatal(err)
	}
	bearers, bodies, refreshes := f.seen()
	if !slices.Equal(bearers, []string{"Bearer ic3-old", "Bearer ic3-new-1"}) || refreshes != 1 {
		t.Errorf("bearers %v after %d refreshes, want the old token, one refresh, the new token", bearers, refreshes)
	}
	if len(bodies) != 2 || bodies[0] != bodies[1] {
		t.Errorf("bodies %q, want the same update sent twice", bodies)
	}
}

func TestR23MuteStopsAfterTheSecond401(t *testing.T) {
	f := &r23Controller{reject: func(string) bool { return true }}
	ctx, _, call := newR23Call(t, f)
	if err := call.SetMuted(ctx, true); !errors.Is(err, ErrTokenExpired) {
		t.Errorf("err = %v, want ErrTokenExpired", err)
	}
	if bearers, _, refreshes := f.seen(); len(bearers) != 2 || refreshes != 1 {
		t.Errorf("%d requests after %d refreshes, want 2 after 1", len(bearers), refreshes)
	}
}

func TestR23MuteStopsWhenTheRefreshIsRefused(t *testing.T) {
	f := &r23Controller{reject: func(string) bool { return true }, refuseRefresh: true}
	ctx, _, call := newR23Call(t, f)
	if err := call.SetMuted(ctx, true); !errors.Is(err, ErrTokenInvalid) {
		t.Errorf("err = %v, want ErrTokenInvalid", err)
	}
	if bearers, _, refreshes := f.seen(); len(bearers) != 1 || refreshes != 1 {
		t.Errorf("%d requests after %d refreshes, want 1 after 1", len(bearers), refreshes)
	}
}
