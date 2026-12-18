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
	"encoding/json"
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync"
	"sync/atomic"
	"testing"
	"time"
)

func newPresenceTestClient(t *testing.T, handler http.HandlerFunc) *Client {
	t.Helper()
	srv := httptest.NewServer(handler)
	t.Cleanup(srv.Close)
	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", TrouterEndpointID: "saved-epid"})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.presenceAuth = &Token{Value: "presence", ExpiresAt: time.Now().Add(time.Hour)}
	c.presenceBase = srv.URL
	return c
}

func TestR20GetPresenceReadsTheCurrentPresenceInBatches(t *testing.T) {
	var mu sync.Mutex
	var batches []int
	c := newPresenceTestClient(t, func(w http.ResponseWriter, r *http.Request) {
		if r.Method != http.MethodPost || r.URL.Path != "/v1/presence/getpresence/" || r.Header.Get("Authorization") != "Bearer presence" {
			t.Errorf("read %s %s, authorization %q", r.Method, r.URL.Path, r.Header.Get("Authorization"))
		}
		var ask []map[string]string
		if err := json.NewDecoder(r.Body).Decode(&ask); err != nil {
			t.Errorf("read body: %v", err)
		}
		mu.Lock()
		batches = append(batches, len(ask))
		mu.Unlock()
		answer := []map[string]any{
			{"mri": "", "presence": map[string]any{"availability": "Available"}},
			{"mri": "8:orgid:no-availability", "presence": map[string]any{"activity": "Available"}},
		}
		for _, a := range ask {
			p := map[string]any{"availability": "Available", "activity": "Available"}
			if a["mri"] == "8:orgid:1" {
				p = map[string]any{"availability": "Busy", "activity": "InAMeeting",
					"note": map[string]any{"message": "<p>back at 3</p>"}, "calendarData": map[string]any{"isOutOfOffice": true}}
			}
			answer = append(answer, map[string]any{"mri": a["mri"], "presence": p})
		}
		_ = json.NewEncoder(w).Encode(answer)
	})

	mris := make([]string, 700)
	for i := range mris {
		mris[i] = fmt.Sprintf("8:orgid:%d", i)
	}
	got, err := c.GetPresence(context.Background(), mris)
	if err != nil {
		t.Fatal(err)
	}
	mu.Lock()
	if fmt.Sprint(batches) != "[650 50]" {
		t.Errorf("batches %v, want [650 50]", batches)
	}
	mu.Unlock()
	if len(got) != len(mris) {
		t.Fatalf("%d presences, want %d: entries without an MRI or an availability are left out", len(got), len(mris))
	}
	want := Presence{MRI: "8:orgid:1", Availability: "Busy", Activity: "InAMeeting", Note: "back at 3", OutOfOffice: true}
	if got[1] != want {
		t.Errorf("presence %+v, want %+v", got[1], want)
	}
}

func TestR20GetPresenceWithNoIDsAsksNothing(t *testing.T) {
	var requests atomic.Int32
	c := newPresenceTestClient(t, func(http.ResponseWriter, *http.Request) { requests.Add(1) })
	got, err := c.GetPresence(context.Background(), nil)
	if err != nil || got != nil || requests.Load() != 0 {
		t.Errorf("presences %v, error %v, %d requests; want none of each", got, err, requests.Load())
	}
}

func TestR20GetPresenceRefusesBadAnswers(t *testing.T) {
	for name, answer := range map[string]struct {
		status int
		body   string
	}{
		"server error":    {http.StatusInternalServerError, "busy"},
		"not json":        {http.StatusOK, "not json"},
		"an object":       {http.StatusOK, `{"presence":[]}`},
		"truncated":       {http.StatusOK, `[{"mri":"8:orgid:1","presence":{"availability":"Av`},
		"over the cap":    {http.StatusOK, "[" + strings.Repeat(" ", presenceAnswerMaxBytes) + "]"},
		"a wrong type":    {http.StatusOK, `[{"mri":1,"presence":{"availability":"Available"}}]`},
		"an empty answer": {http.StatusOK, ""},
	} {
		t.Run(name, func(t *testing.T) {
			c := newPresenceTestClient(t, func(w http.ResponseWriter, _ *http.Request) {
				w.WriteHeader(answer.status)
				_, _ = w.Write([]byte(answer.body))
			})
			if got, err := c.GetPresence(context.Background(), []string{"8:orgid:1"}); err == nil || got != nil {
				t.Errorf("presences %v, error %v; want an error and no presence", got, err)
			}
		})
	}
}

func TestR20PresenceAnswerAtTheCapIsRead(t *testing.T) {
	answer := `[{"mri":"8:orgid:1","presence":{"availability":"Away"}}]`
	body := answer + strings.Repeat(" ", presenceAnswerMaxBytes-len(answer))
	c := newPresenceTestClient(t, func(w http.ResponseWriter, _ *http.Request) { _, _ = w.Write([]byte(body)) })
	got, err := c.GetPresence(context.Background(), []string{"8:orgid:1"})
	if err != nil || len(got) != 1 || got[0].Availability != "Away" {
		t.Errorf("presences %v, error %v; want the one entry of an answer exactly at the cap", got, err)
	}
}

func FuzzR20PresenceAnswer(f *testing.F) {
	f.Add([]byte(`[{"mri":"8:orgid:1","etag":"A","presence":{"availability":"Busy","note":{"message":"<b>x</b>"}}}]`))
	f.Add([]byte(`[{"mri":"8:orgid:1"},{"presence":{"availability":"Busy"}},null,{}]`))
	f.Add([]byte(`[`))
	f.Add([]byte(`null`))
	f.Fuzz(func(t *testing.T, data []byte) {
		got, err := parsePresenceAnswer(data)
		if err != nil && got != nil {
			t.Errorf("error %v with presences %v", err, got)
		}
		for _, p := range got {
			if p.MRI == "" || p.Availability == "" {
				t.Errorf("presence without an MRI or an availability: %+v", p)
			}
		}
	})
}

func TestR20RenewalLoopResubscribesOnItsTimer(t *testing.T) {
	posts := make(chan int, 4)
	c := newPresenceTestClient(t, func(_ http.ResponseWriter, r *http.Request) {
		var body struct {
			Add []map[string]string `json:"subscriptionsToAdd"`
		}
		_ = json.NewDecoder(r.Body).Decode(&body)
		posts <- len(body.Add)
	})
	surl := "https://trouter.test/v4/f/abc/"
	c.trouterSURL.Store(&surl)
	ticks := make(chan time.Time)
	var asked atomic.Int64
	c.trouterTicks = func(d time.Duration) (<-chan time.Time, func()) {
		asked.Store(int64(d))
		return ticks, func() {}
	}
	if err := c.SubscribePresence(context.Background(), []string{"8:orgid:1", "8:orgid:2", "8:orgid:3"}); err != nil {
		t.Fatal(err)
	}
	if n := receiveWithin(t, posts, "the first subscription"); n != 3 {
		t.Fatalf("first subscription named %d ids, want 3", n)
	}

	ctx, cancel := context.WithCancel(context.Background())
	t.Cleanup(cancel)
	ended := make(chan struct{})
	go func() {
		c.PresenceRenewalLoop(ctx)
		close(ended)
	}()
	select {
	case ticks <- time.Time{}:
	case <-time.After(10 * time.Second):
		t.Fatal("the renewal loop does not listen on its timer")
	}
	if n := receiveWithin(t, posts, "the renewal"); n != 3 {
		t.Errorf("renewal named %d ids, want all 3 subscribed", n)
	}
	if got := time.Duration(asked.Load()); got != 30*time.Minute {
		t.Errorf("renewal interval %v, want 30m", got)
	}
	cancel()
	receiveWithin(t, ended, "the loop's end after its context ended")
}

func TestR20RenewalLoopEndsWithTheClient(t *testing.T) {
	c := newPresenceTestClient(t, func(http.ResponseWriter, *http.Request) {})
	c.trouterTicks = func(time.Duration) (<-chan time.Time, func()) { return nil, func() {} }
	ended := make(chan struct{})
	go func() {
		c.PresenceRenewalLoop(context.Background())
		close(ended)
	}()
	_ = c.Close()
	receiveWithin(t, ended, "the loop's end after Close")
}

func receiveWithin[T any](t *testing.T, ch chan T, what string) T {
	t.Helper()
	select {
	case v := <-ch:
		return v
	case <-time.After(10 * time.Second):
		t.Fatalf("no %s within 10 s", what)
	}
	var zero T
	return zero
}
