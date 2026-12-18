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
	"testing"

	"github.com/rs/zerolog"
)

func TestFetchRefusalAnswerStaysOutOfTheError(t *testing.T) {
	const early, late = "early-part-of-the-answer", "late-part-of-the-answer"
	answer := early + strings.Repeat(" ", maxLoggedBodyBytes) + late
	for _, status := range []int{http.StatusForbidden, http.StatusInternalServerError} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			w.WriteHeader(status)
			_, _ = w.Write([]byte(answer))
		}))
		var logs bytes.Buffer
		c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", SkypeToken: "skype-value", Endpoints: Endpoints{AMSBase: srv.URL},
			Logger: zerolog.New(&logs).Level(zerolog.DebugLevel)})
		if err != nil {
			t.Fatal(err)
		}
		_, _, err = c.FetchAttachment(context.Background(), srv.URL+"/v1/objects/0-weu-d1-0123/views/imgo")
		_ = c.Close()
		srv.Close()
		switch {
		case err == nil || strings.Contains(err.Error(), early) || !strings.Contains(err.Error(), fmt.Sprintf("status %d", status)):
			t.Errorf("status %d: error %v, want the status alone", status, err)
		case !strings.Contains(logs.String(), early) || strings.Contains(logs.String(), late):
			t.Errorf("status %d: debug log %q, want the answer's first %d bytes only", status, logs.String(), maxLoggedBodyBytes)
		}
	}
}
