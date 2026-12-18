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
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func TestR18TypingFromMatrixStartsAndClearsInTeams(t *testing.T) {
	portal := &bridgev2.Portal{Portal: &database.Portal{PortalKey: teamsid.MakePortalKey(editChat, "login", false)}}
	for _, tc := range []struct {
		typing bool
		want   string
	}{{true, "Control/Typing"}, {false, "Control/ClearTyping"}} {
		client, _, rec := newEditTestClient(t)
		if err := client.typingToTeams(context.Background(), &bridgev2.MatrixTyping{Portal: portal, IsTyping: tc.typing}); err != nil {
			t.Fatal(err)
		}
		requests := rec.all()
		if len(requests) != 1 || requests[0].method != "POST" || requests[0].body["messagetype"] != tc.want ||
			requests[0].body["contenttype"] != "Application/Message" {
			t.Errorf("typing %v: requests to Teams %+v; want one POST of %s", tc.typing, requests, tc.want)
		}
	}
}

func TestR18TypingStaysOffWhenSwitchedOff(t *testing.T) {
	off := false
	portal := &bridgev2.Portal{Portal: &database.Portal{PortalKey: teamsid.MakePortalKey(editChat, "login", false)}}
	for _, typing := range []bool{true, false} {
		client, _, rec := newEditTestClient(t)
		client.Main.Config.Presence.SendMatrixTyping = &off
		if err := client.typingToTeams(context.Background(), &bridgev2.MatrixTyping{Portal: portal, IsTyping: typing}); err != nil || len(rec.all()) != 0 {
			t.Errorf("typing %v switched off: err %v, %d requests to Teams; want none", typing, err, len(rec.all()))
		}
	}
}
