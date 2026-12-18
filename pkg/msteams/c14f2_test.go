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
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"
)

func TestC14f2AnAMSAnswerWhoseIDHasNoAMSShapeIsRefused(t *testing.T) {
	for _, tc := range []struct {
		name, id string
		ok       bool
	}{
		{"an AMS id", "0-weu-d1-0123456789abcdef", true},
		{"a quote", `0-weu"x`, false},
		{"an angle bracket", "0-weu<x", false},
		{"a dot segment", "../../v1/objects/other", false},
		{"dots alone", "0-weu..x", false},
		{"a slash", "0-weu/views", false},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var puts atomic.Int32
			answer, _ := json.Marshal(map[string]string{"id": tc.id})
			ams := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
				if r.Method == http.MethodPost {
					_, _ = w.Write(answer)
					return
				}
				puts.Add(1)
				w.WriteHeader(http.StatusCreated)
			}))
			t.Cleanup(ams.Close)
			c := newAMSClient(t, ams.URL)
			c.skype = &Token{Value: "skype-fresh"}
			att, err := c.UploadAttachment(context.Background(), "19:g@thread.v2", "a.png", "image/png", []byte("png"))
			switch {
			case tc.ok && (err != nil || att.ID != tc.id || puts.Load() != 1):
				t.Errorf("%v, %+v, %d uploads; want the object uploaded once", err, att, puts.Load())
			case !tc.ok && (err == nil || puts.Load() != 0 || strings.Contains(err.Error(), tc.id)):
				t.Errorf("%v, %d uploads; want it refused before any upload, without the id in the error", err, puts.Load())
			}
		})
	}
}
