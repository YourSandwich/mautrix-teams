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
	"encoding/json"
	"maps"
	"testing"
)

var r24RequestHeaders = map[string]string{
	"MS-CV":                        "cv1",
	"X-Microsoft-Skype-Chain-ID":   "chain",
	"X-Microsoft-Skype-Message-ID": "msg",
	"trouter-request":              `{"id":"r1"}`,
	"User-Agent":                   "CallController/2.47.5800.0",
}

func TestEveryCallAgentReplyEchoesTheRequestIDs(t *testing.T) {
	c := newTestClient(t)
	call := &Call{c: c, surl: "https://t/s/", endpointID: "ep-1"}
	c.callsByEndpoint.Store(call.endpointID, call)
	want := map[string]string{
		"MS-CV":                        "cv1.0",
		"X-Microsoft-Skype-Chain-ID":   "chain",
		"X-Microsoft-Skype-Message-ID": "msg",
		"trouter-request":              `{"id":"r1"}`,
	}
	for _, u := range []string{
		call.callback("call/progress/"),
		call.callback("conversation/rosterUpdate/"),
		call.callback("call/mediaRenegotiation/"),
		// A call the bridge no longer holds, and a call in a chat it never placed.
		"https://t/s/callAgent/ended-endpoint/0000abcd/conversation/conversationUpdate/",
		"https://t/s/callAgent/call-1/8:orgid:me/conversation/19:abc@thread.v2",
	} {
		reply := c.trouterReply(&trouterRequest{ID: "9", URL: u, Headers: r24RequestHeaders})
		got, _ := reply["headers"].(map[string]string)
		if !maps.Equal(got, want) || reply["body"] != "" || reply["status"] != 200 || reply["id"] != json.Number("9") {
			t.Errorf("%s: reply = %v", u, reply)
		}
	}
}

func TestCallAgentReplyEchoesOnlyWhatTheRequestCarried(t *testing.T) {
	c := newTestClient(t)
	const u = "https://t/s/callAgent/ep-x/0000abcd/call/progress/"
	one := c.trouterReply(&trouterRequest{ID: "9", URL: u, Headers: map[string]string{"X-Microsoft-Skype-Chain-ID": "chain", "MS-CV": ""}})
	if got, _ := one["headers"].(map[string]string); !maps.Equal(got, map[string]string{"X-Microsoft-Skype-Chain-ID": "chain"}) {
		t.Errorf("one header: reply = %v", one)
	}
	if none := c.trouterReply(&trouterRequest{ID: "9", URL: u}); none["headers"] != nil {
		t.Errorf("no headers: reply = %v", none)
	}
}

func TestOtherTrouterRepliesCarryNoHeaders(t *testing.T) {
	c := newTestClient(t)
	for _, u := range []string{
		"https://t/s/messaging",
		"https://t/s/TeamsUnifiedPresenceService",
		"https://t/s/NGCallManagerWin",
		"/v4/f/abc/tpsUpdate/calendar",
	} {
		if reply := c.trouterReply(&trouterRequest{ID: "9", URL: u, Headers: r24RequestHeaders}); reply["headers"] != nil || reply["body"] != "" {
			t.Errorf("%s: reply = %v", u, reply)
		}
	}
}
