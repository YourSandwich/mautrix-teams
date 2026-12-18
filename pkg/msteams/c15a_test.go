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
	"errors"
	"io"
	"net/http"
	"slices"
	"strings"
	"testing"

	"github.com/rs/zerolog"
)

func TestCustomEmojiURLTakesOnlyTheObjectsExactView(t *testing.T) {
	const object = "0-weu-d1-0123456789abcdef0123456789abcdef"
	views := "https://eu-prod.asyncgw.teams.microsoft.com/v1/objects/" + object + "/views/"
	regional := "https://at-prod.asyncgw.teams.microsoft.com/v1/objects/" + object + "/views/imgt2_anim"
	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", Endpoints: Endpoints{AMSBase: "https://at-prod.asyncgw.teams.microsoft.com"}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	for _, tc := range []struct{ name, src, want string }{
		{"the object's view", views + "imgo", views + "imgo"},
		{"a view of 64 characters", views + strings.Repeat("a", 64), views + strings.Repeat("a", 64)},
		{"a fragment, never sent", views + "imgo#x", views + "imgo"},
		{"dot segments to another object", views + "../../0-other/views/imgo", regional},
		{"escaped dot segments", views + "%2e%2e/%2e%2e/0-other/views/imgo", regional},
		{"escaped dot segments in capitals", views + "%2E%2E/%2E%2E/0-other/views/imgo", regional},
		{"an escaped slash", views + "imgo%2f..%2f..%2f0-other", regional},
		{"one dot", views + ".", regional},
		{"a slash after the view", views + "imgo/", regional},
		{"a deeper path", views + "imgo/x", regional},
		{"a query", views + "imgo?x=1", regional},
		{"no view", views, regional},
		{"a view of 65 characters", views + strings.Repeat("a", 65), regional},
		{"a view with a dash", views + "imgt2-anim", regional},
	} {
		if got := c.customEmojiURL(object, tc.src); got != tc.want {
			t.Errorf("%s: %s, want %s", tc.name, got, tc.want)
		}
	}
}

func TestFetchCustomEmojiFallsBackToTheRegionalAddress(t *testing.T) {
	const object = "0-weu-d1-0123456789abcdef0123456789abcdef"
	png := append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 56)...)
	own := "https://eu-prod.asyncgw.teams.microsoft.com/v1/objects/" + object + "/views/imgo"
	regional := "https://at-prod.asyncgw.teams.microsoft.com/v1/objects/" + object + "/views/imgt2_anim"
	gaveUp, stop := context.WithCancel(context.Background())
	stop()
	for _, tc := range []struct {
		name, src string
		ctx       context.Context
		serves    map[string]bool
		requests  []string
		want      error
	}{
		{"the message's own address serves it", own, context.Background(), map[string]bool{own: true, regional: true}, []string{own}, nil},
		{"the message's own address fails", own, context.Background(), map[string]bool{regional: true}, []string{own, regional}, nil},
		{"both fail", own, context.Background(), map[string]bool{}, []string{own, regional}, ErrNotFound},
		{"no address of the message's own", "https://media.example.org/x", context.Background(), map[string]bool{}, []string{regional}, ErrNotFound},
		{"the caller gave up", own, gaveUp, map[string]bool{regional: true}, []string{own}, ErrNotFound},
	} {
		var requests []string
		c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", SkypeToken: "skype-value", Logger: zerolog.Nop(),
			Endpoints: Endpoints{AMSBase: "https://at-prod.asyncgw.teams.microsoft.com"},
			Transport: roundTripFunc(func(r *http.Request) (*http.Response, error) {
				requests = append(requests, r.URL.String())
				if !tc.serves[r.URL.String()] {
					return &http.Response{StatusCode: http.StatusNotFound, Body: http.NoBody, Request: r}, nil
				}
				return &http.Response{StatusCode: http.StatusOK, Body: io.NopCloser(bytes.NewReader(png)), Request: r}, nil
			})})
		if err != nil {
			t.Fatal(err)
		}
		data, mimeType, err := c.FetchCustomEmoji(tc.ctx, object, tc.src)
		_ = c.Close()
		switch {
		case !slices.Equal(requests, tc.requests):
			t.Errorf("%s: requests %v, want %v", tc.name, requests, tc.requests)
		case tc.want != nil:
			if !errors.Is(err, tc.want) || data != nil {
				t.Errorf("%s: %v, %d bytes; want %v", tc.name, err, len(data), tc.want)
			}
		case err != nil || mimeType != "image/png" || !bytes.Equal(data, png):
			t.Errorf("%s: %v, %s of %d bytes; want the picture", tc.name, err, mimeType, len(data))
		}
	}
}
