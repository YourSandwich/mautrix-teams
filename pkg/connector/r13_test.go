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
	"encoding/json"
	"strconv"
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func TestR13MentionsFromMatrixCarryAStringItemIDAndTheName(t *testing.T) {
	client, _, rec := newEditTestClient(t)
	pill := `<a href="https://matrix.to/#/@msteams_` + string(teamsid.MakeUserID(editAlice)) + `:example.com">Alice &amp; Co</a> look`
	msg := &bridgev2.MatrixMessage{}
	msg.Content = &event.MessageEventContent{MsgType: event.MsgText, Body: "Alice & Co look", Format: event.FormatHTML, FormattedBody: pill}
	msg.Portal = &bridgev2.Portal{Portal: &database.Portal{PortalKey: teamsid.MakePortalKey(editChat, "login", false), MXID: "!chat:example.com"}}
	if _, err := client.sendToTeams(context.Background(), msg); err != nil {
		t.Fatal(err)
	}
	_, props := onlyRequest(t, rec, "POST")
	raw, _ := props["mentions"].(string)
	var entries []map[string]any
	if err := json.Unmarshal([]byte(raw), &entries); err != nil || len(entries) != 1 {
		t.Fatalf("properties.mentions %q: %v", raw, err)
	}
	if e := entries[0]; e["itemid"] != "0" || e["displayName"] != "Alice & Co" || e["mri"] != editAlice || e["mentionType"] != "person" {
		t.Errorf("mention entry %v; want itemid \"0\", displayName, mri and person", e)
	}
}

func TestR13ChannelAndEveryoneMentionsNeverBecomeUsers(t *testing.T) {
	const channel = "19:0123456789abcdef0123456789abcdef@thread.tacv2"
	span := func(itemID int, name string) string {
		return `<span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="` + strconv.Itoa(itemID) + `">` + name + `</span>`
	}
	content := "<p>" + span(0, "Everyone") + " " + span(1, "General") + " " + span(2, "Jane") + "</p>"
	mentions := `[{"itemid":"2","mri":"` + editAlice + `","mentionType":"person"},` +
		`{"itemid":"0","mri":"` + r08Thread + `","mentionType":"everyone"},{"itemid":"1","mri":"` + channel + `","mentionType":"channel"}]`
	page, _ := json.Marshal(map[string]any{"messages": []map[string]any{{"id": "1000", "from": "8:orgid:b", "messagetype": "RichText/Html",
		"contenttype": "text", "composetime": "1000", "content": content, "properties": map[string]any{"mentions": mentions}}}})
	client, portal, _ := backfillOver(t, func(string) string { return string(page) })
	client.Main, _ = newNoticesConnector(t)
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50})
	if err != nil || len(resp.Messages) != 1 || len(resp.Messages[0].Parts) != 1 {
		t.Fatalf("pageHistory: %v, %+v", err, resp)
	}
	got := resp.Messages[0].Parts[0].Content
	jane := id.NewUserID("msteams_"+string(teamsid.MakeUserID(editAlice)), "example.com")
	want := `<p><strong>@Everyone</strong> #General <a href="https://matrix.to/#/` + jane.String() + `">Jane</a></p>`
	if got.FormattedBody != want {
		t.Errorf("rendered\n got %s\nwant %s", got.FormattedBody, want)
	}
	if got.Mentions == nil || len(got.Mentions.UserIDs) != 1 || got.Mentions.UserIDs[0] != jane {
		t.Errorf("m.mentions %+v; want only the person", got.Mentions)
	}
}
