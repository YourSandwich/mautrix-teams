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
	"encoding/json"
	"net/http"
	"strings"
	"testing"

	"github.com/rs/zerolog"
)

// aboveDebug is every logged line whose level is info or higher, as raw JSON.
func aboveDebug(t *testing.T, logged *bytes.Buffer) []string {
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

func TestTrouterUnpackFailureWarnsWithoutTheRequestURL(t *testing.T) {
	const private = "surl/private-path-7f3a"
	frame := `3:::{"id":1,"method":"POST","url":"https://trouter.example.invalid/` + private + `/messaging","headers":{},"body":"H4sI%%%"}`
	c, conn, info, _ := fakeTeamsClient(t, &fakeTeams{registers: []int{http.StatusOK}, frames: [][]string{{"1::", frame}}}, 1)
	logged := new(bytes.Buffer)
	c.log = zerolog.New(logged)
	c.wg.Add(1)
	c.runTrouter(conn, info, "endpoint")
	warned := false
	for _, raw := range aboveDebug(t, logged) {
		warned = warned || strings.Contains(raw, "dropped a gzipped body")
		if strings.Contains(raw, private) {
			t.Errorf("a line above debug holds the request's URL: %s", raw)
		}
	}
	if !warned {
		t.Errorf("no warning for the body that didn't unpack in %q", logged.String())
	}
}
