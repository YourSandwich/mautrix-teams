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
	"bytes"
	"context"
	"encoding/json"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"

	"github.com/rs/zerolog"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

// linesAboveDebug is every logged line whose level is info or higher, as raw JSON.
func linesAboveDebug(t *testing.T, logged *bytes.Buffer) []string {
	t.Helper()
	var out []string
	for raw := range strings.Lines(logged.String()) {
		var line struct {
			Level string `json:"level"`
		}
		if err := json.Unmarshal([]byte(raw), &line); err != nil {
			t.Fatalf("log line %q: %v", raw, err)
		}
		if line.Level != "debug" && line.Level != "trace" {
			out = append(out, raw)
		}
	}
	return out
}

func TestAttachmentFetchFailureWarnsWithoutItsAddress(t *testing.T) {
	const object = "0-weu-d1-feedfacefeedfacefeedfacefeedface"
	body := `<p><img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/` + object + `/views/imgo" alt="pasted"></p>`
	refusing := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) { w.WriteHeader(http.StatusInternalServerError) }))
	t.Cleanup(refusing.Close)
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for name, addr := range map[string]string{"a refusal": refusing.Listener.Addr().String(), "no connection": closed.Listener.Addr().String()} {
		teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
			Transport: toFake{addr}, Logger: zerolog.Nop()})
		if err != nil {
			t.Fatal(err)
		}
		logged := new(bytes.Buffer)
		ctx := zerolog.New(logged).WithContext(context.Background())
		(&TeamsClient{Client: teams}).convertAttachments(ctx, &emojiBot{}, body)
		_ = teams.Close()
		warned := false
		for _, raw := range linesAboveDebug(t, logged) {
			warned = warned || strings.Contains(raw, "Failed to fetch Teams attachment")
			if strings.Contains(raw, object) {
				t.Errorf("%s: a line above debug holds the attachment's address: %s", name, raw)
			}
		}
		if !warned {
			t.Errorf("%s: no warning in %q", name, logged.String())
		}
	}
}
