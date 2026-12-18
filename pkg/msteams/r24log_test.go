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
	"strings"
	"testing"

	"github.com/rs/zerolog"
)

func TestCallAgentFrameLogsIDsAtDebugOnly(t *testing.T) {
	const (
		initiator = "8:orgid:initiator-id"
		name      = "Initiator Name"
		subject   = "Quarterly salary review"
		joinLink  = "https://teams.microsoft.com/l/meetup-join/the-join-link"
	)
	var buf bytes.Buffer
	c, err := NewClient(ClientConfig{
		UserMRI:    "8:orgid:test",
		SkypeToken: "skype-value",
		AuthToken:  "auth-value",
		Logger:     zerolog.New(&buf),
	})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })

	body, err := json.Marshal(map[string]any{
		"conversationId": "19:abc@thread.v2",
		"callId":         "call-7",
		"state":          "started",
		"initiator":      map[string]string{"id": initiator, "displayName": name},
		"subject":        subject,
		"joinUrl":        joinLink,
	})
	if err != nil {
		t.Fatal(err)
	}
	c.dispatchTrouterRequest("https://t/s/callAgent/call-7/8:orgid:me/conversation/19:abc@thread.v2", body)
	select {
	case <-c.Events():
	default:
		t.Fatal("the frame made no call event")
	}

	keptIDs := false
	for _, raw := range strings.Split(strings.TrimSpace(buf.String()), "\n") {
		var line map[string]any
		if err := json.Unmarshal([]byte(raw), &line); err != nil {
			t.Fatalf("log line %q: %v", raw, err)
		}
		for _, leak := range []string{name, subject, joinLink} {
			if strings.Contains(raw, leak) {
				t.Errorf("a log line names %q: %s", leak, raw)
			}
		}
		if level := line["level"]; level != "debug" && level != "trace" {
			if strings.Contains(raw, initiator) || strings.Contains(raw, "call-7") {
				t.Errorf("a line at level %v names the call or its initiator: %s", level, raw)
			}
			continue
		}
		if line["call_id"] == "call-7" && line["initiator"] == initiator {
			keptIDs = true
		}
	}
	if !keptIDs {
		t.Errorf("no debug line kept the call id and the initiator's id: %q", buf.String())
	}
}
