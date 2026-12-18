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
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"

	"github.com/rs/zerolog"
)

func TestUploadRegisterAnswerStaysOutOfTheError(t *testing.T) {
	const early, late = "early-part-of-the-answer", "late-part-of-the-answer"
	long := early + strings.Repeat(" ", maxLoggedBodyBytes) + late
	for _, tc := range []struct {
		name, answer string
		status       int
	}{
		{"a refusal", long, http.StatusBadRequest},
		{"an answer with no object id", long, http.StatusOK},
		{"a refusal naming an object id", `{"id":"0-weu-d1-0123","note":"` + early + `"}`, http.StatusForbidden},
	} {
		var requests atomic.Int32
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			requests.Add(1)
			w.WriteHeader(tc.status)
			_, _ = w.Write([]byte(tc.answer))
		}))
		var logs bytes.Buffer
		c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", SkypeToken: "skype-value", Endpoints: Endpoints{AMSBase: srv.URL},
			Logger: zerolog.New(&logs).Level(zerolog.DebugLevel)})
		if err != nil {
			t.Fatal(err)
		}
		_, err = c.UploadAttachment(context.Background(), "19:chat@thread.v2", "a.txt", "text/plain", []byte("x"))
		_ = c.Close()
		srv.Close()
		switch {
		case err == nil || requests.Load() != 1:
			t.Errorf("%s: %v after %d requests, want an error after the register alone", tc.name, err, requests.Load())
		case strings.Contains(err.Error(), early) || !strings.Contains(err.Error(), fmt.Sprintf("status %d", tc.status)):
			t.Errorf("%s: error %q, want the status alone", tc.name, err)
		case !strings.Contains(logs.String(), early) || strings.Contains(logs.String(), late):
			t.Errorf("%s: debug log %q, want the answer's first %d bytes only", tc.name, logs.String(), maxLoggedBodyBytes)
		}
	}
}
