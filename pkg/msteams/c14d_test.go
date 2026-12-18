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

func TestAcceptanceReplyEchoesAsEveryCallAgentReply(t *testing.T) {
	c := newTestClient(t)
	call := &Call{c: c, surl: "https://t/s/", endpointID: "ep-1"}
	c.callsByEndpoint.Store(call.endpointID, call)
	for _, tc := range []struct {
		name    string
		headers map[string]string
	}{
		{"every id and more", r24RequestHeaders},
		{"the chain alone", map[string]string{"X-Microsoft-Skype-Chain-ID": "chain"}},
		{"an MS-CV alone", map[string]string{"MS-CV": "cv1"}},
		{"an empty MS-CV", map[string]string{"MS-CV": "", "trouter-request": `{"id":"r1"}`}},
		{"none", nil},
	} {
		acceptance := c.trouterReply(&trouterRequest{ID: "7", URL: call.callback("call/acceptance/"), Headers: tc.headers})
		progress := c.trouterReply(&trouterRequest{ID: "8", URL: call.callback("call/progress/"), Headers: tc.headers})
		got, _ := acceptance["headers"].(map[string]string)
		want, _ := progress["headers"].(map[string]string)
		if acceptance["body"] == "" || !maps.Equal(got, want) {
			t.Errorf("%s: the acceptance echoes %v with body %q, every other callback %v", tc.name, got, acceptance["body"], want)
		}
	}
}

func TestCallAgentPathIsAnExactSegment(t *testing.T) {
	c := newTestClient(t)
	body, err := json.Marshal(map[string]any{"conversationId": "19:abc@thread.v2", "callId": "call-7", "state": "started"})
	if err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		url      string
		callback bool
	}{
		{"https://t/s/callAgent/call-7/8:orgid:me/conversation/19:abc@thread.v2", true},
		{"https://t/s/callAgentX/call-7/8:orgid:me/conversation/19:abc@thread.v2", false},
		{"https://t/s/xcallAgent/call-7/8:orgid:me/conversation/19:abc@thread.v2", false},
	} {
		reply := c.trouterReply(&trouterRequest{ID: "9", URL: tc.url, Headers: r24RequestHeaders})
		if _, echoed := reply["headers"]; echoed != tc.callback {
			t.Errorf("%s: reply = %v, want an echo %v", tc.url, reply, tc.callback)
		}
		c.dispatchTrouterRequest(tc.url, body)
		select {
		case <-c.Events():
			if !tc.callback {
				t.Errorf("%s: made a call event", tc.url)
			}
		default:
			if tc.callback {
				t.Errorf("%s: made no call event", tc.url)
			}
		}
	}
}
