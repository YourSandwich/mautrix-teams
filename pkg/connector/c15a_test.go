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
package connector

import (
	"context"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"
	"time"
)

func TestCustomEmojiFailureIsForgottenAfterItsMemory(t *testing.T) {
	const flaky = "0-weu-d1-0123456789abcdef0123456789abcdef"
	var flakyAsks, downAsks atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.URL.Path != "/v1/objects/"+flaky+"/views/emoji" {
			downAsks.Add(1)
			w.WriteHeader(http.StatusServiceUnavailable)
			return
		}
		if flakyAsks.Add(1) == 1 {
			w.WriteHeader(http.StatusServiceUnavailable)
			return
		}
		_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
	}))
	t.Cleanup(srv.Close)
	client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	start := time.Date(2026, 12, 18, 22, 0, 0, 0, time.UTC)
	clock := start
	client.Main.customEmoji.now = func() time.Time { return clock }
	for _, step := range []struct {
		name                string
		at                  time.Duration
		objectID            string
		picture             bool
		flakyAsks, downAsks int32
	}{
		{"the service failing once", 0, flaky, false, 1, 0},
		{"within the failure's memory", customEmojiFailureMemory - 1, flaky, false, 1, 0},
		{"at the memory's end", customEmojiFailureMemory, flaky, true, 2, 0},
		{"a new failure after the end", customEmojiFailureMemory, "0-down", false, 2, 1},
		{"within the new failure's memory", 2*customEmojiFailureMemory - 1, "0-down", false, 2, 1},
	} {
		clock = start.Add(step.at)
		got := convertedText(context.Background(), t, client, customEmojiImg("e", step.objectID))
		if picture := strings.Contains(got.FormattedBody, "data-mx-emoticon"); picture != step.picture ||
			flakyAsks.Load() != step.flakyAsks || downAsks.Load() != step.downAsks {
			t.Errorf("%s: picture %v after %d and %d requests; want %v after %d and %d", step.name, picture,
				flakyAsks.Load(), downAsks.Load(), step.picture, step.flakyAsks, step.downAsks)
		}
	}
}

func TestCustomEmojiMessageWaitsOnceForItsBound(t *testing.T) {
	var requests atomic.Int32
	release := make(chan struct{})
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		select {
		case <-r.Context().Done():
		case <-release:
		}
	}))
	t.Cleanup(srv.Close)
	t.Cleanup(func() { close(release) })
	client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	got := convertedText(context.Background(), t, client, customEmojiImg("first", "0-hang1")+customEmojiImg("second", "0-hang2"))
	if n := requests.Load(); n != 1 || got.Body != ":first::second:" {
		t.Errorf("%d requests, body %q; want one request within the message's bound and both emoji as text", n, got.Body)
	}
}
