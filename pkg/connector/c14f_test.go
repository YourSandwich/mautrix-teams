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
	"strings"
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const c14fCarol = "8:orgid:00000000-0000-0000-0000-00000000000c"

func c14fEdit(sender id.UserID, typ event.Type, newBody string) *event.Event {
	return &event.Event{Sender: sender, Type: typ, Content: event.Content{Parsed: &event.MessageEventContent{
		MsgType: event.MsgText, Body: "* " + newBody, NewContent: &event.MessageEventContent{MsgType: event.MsgText, Body: newBody}}}}
}

func TestC14fTheQuotePreviewReadsTheLatestEditOfTheSameSender(t *testing.T) {
	const author = id.UserID("@a:example.com")
	var bundled event.Event
	if err := json.Unmarshal([]byte(`{"type":"m.room.message","sender":"@a:example.com","content":{"msgtype":"m.text","body":"* as sent",`+
		`"m.new_content":{"msgtype":"m.text","body":"as the server bundles it"}}}`), &bundled); err != nil {
		t.Fatal(err)
	}
	for _, tc := range []struct {
		name   string
		latest *event.Event
		want   string
	}{
		{"no edit", nil, "first text"},
		{"the sender's edit", c14fEdit(author, event.EventMessage, "edited text"), "edited text"},
		{"an edit as the server bundles it", &bundled, "as the server bundles it"},
		{"another sender's edit", c14fEdit("@b:example.com", event.EventMessage, "forged"), "first text"},
		{"an encrypted edit", c14fEdit(author, event.EventEncrypted, "unreadable"), "first text"},
		{"an edit with no new content", &event.Event{Sender: author, Type: event.EventMessage,
			Content: event.Content{Parsed: &event.MessageEventContent{MsgType: event.MsgText, Body: "* x"}}}, "first text"},
	} {
		client, portal, _ := quoteClient(t, &event.MessageEventContent{MsgType: event.MsgText, Body: "first text"})
		quoted := client.Main.br.Bot.(*quoteBot).events["$quoted"]
		quoted.Sender = author
		if tc.latest != nil {
			quoted.Unsigned.Relations = &event.Relations{LatestEdit: tc.latest}
		}
		quote, _ := client.teamsReplyBlockquote(context.Background(), portal, r14Quoted, teamsid.MakeUserID(editAlice))
		if want := `<p itemprop="preview">` + tc.want + `</p>`; !strings.Contains(quote, want) {
			t.Errorf("%s: quote %q lacks %q", tc.name, quote, want)
		}
	}
}

func TestC14fTheQuotesAttributesAreHTMLEscaped(t *testing.T) {
	client, portal, _ := quoteClient(t, nil)
	quote, _ := client.teamsReplyBlockquote(context.Background(), portal, `1"2`, teamsid.MakeUserID(`8:orgid:a"b`))
	for _, want := range []string{`itemtype="http://schema.skype.com/Reply" itemid="1&#34;2">`, `<strong itemprop="mri" itemid="8:orgid:a&#34;b">`,
		`<span itemprop="time" itemid="1&#34;2">`} {
		if !strings.Contains(quote, want) {
			t.Errorf("quote %q lacks %q", quote, want)
		}
	}
	if strings.Contains(quote, `\"`) {
		t.Errorf("quote %q holds a Go-quoted attribute", quote)
	}
}

func TestC14fPlainTextMentionsGetTheFormOfAPill(t *testing.T) {
	ghost := func(mri string) id.UserID {
		return id.UserID("@msteams_" + string(teamsid.MakeUserID(mri)) + ":example.com")
	}
	span := func(itemID, name string) string {
		return `<span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="` + itemID + `">` + name + `</span>`
	}
	type entry struct{ ItemID, MRI, DisplayName string }
	alice, ann := entry{"0", editAlice, "Alice Example"}, entry{"0", n6Bob, "Ann"}
	for _, tc := range []struct {
		name, body  string
		mentioned   []id.UserID
		content, ct string
		entries     []entry
	}{
		{"a name in the text", "Hi Alice Example, how are you", []id.UserID{ghost(editAlice)},
			"<p>Hi " + span("0", "Alice Example") + ", how are you</p>", "RichText/Html", []entry{alice}},
		{"a name only as a whole word", "Annual review with JoAnn, Ann <3", []id.UserID{ghost(n6Bob)},
			"<p>Annual review with JoAnn, " + span("0", "Ann") + " &lt;3</p>", "RichText/Html", []entry{ann}},
		{"a name inside an earlier mention stays out of it", "Alice Example", []id.UserID{ghost(editAlice), ghost(c14fCarol)},
			"<p>" + span("0", "Alice Example") + "</p>", "RichText/Html", []entry{alice, {"1", c14fCarol, "Example"}}},
		{"a person mentioned twice", "Hi Alice Example", []id.UserID{ghost(editAlice), ghost(editAlice)},
			"<p>Hi " + span("0", "Alice Example") + "</p>", "RichText/Html", []entry{alice}},
		{"a name not in the text", "hello", []id.UserID{ghost(editAlice)}, "hello", "Text", []entry{alice}},
		{"two people in another order than mentioned", "Ann and Alice Example", []id.UserID{ghost(editAlice), ghost(n6Bob)},
			"<p>" + span("1", "Ann") + " and " + span("0", "Alice Example") + "</p>", "RichText/Html", []entry{alice, {"1", n6Bob, "Ann"}}},
		{"line breaks kept", "Hi\nAlice Example", []id.UserID{ghost(editAlice)}, "<p>Hi<br>" + span("0", "Alice Example") + "</p>", "RichText/Html", []entry{alice}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			client, _, rec := newEditTestClient(t)
			for mri, name := range map[string]string{n6Bob: "Ann", c14fCarol: "Example"} {
				if err := client.Main.br.DB.Ghost.Insert(context.Background(), &database.Ghost{ID: teamsid.MakeUserID(mri), Name: name}); err != nil {
					t.Fatal(err)
				}
			}
			msg := &bridgev2.MatrixMessage{}
			msg.Content = &event.MessageEventContent{MsgType: event.MsgText, Body: tc.body, Mentions: &event.Mentions{UserIDs: tc.mentioned}}
			msg.Portal = &bridgev2.Portal{Portal: &database.Portal{PortalKey: teamsid.MakePortalKey(editChat, "login", false), MXID: "!chat:example.com"}}
			if _, err := client.sendToTeams(context.Background(), msg); err != nil {
				t.Fatal(err)
			}
			requests := rec.all()
			if len(requests) != 1 {
				t.Fatalf("requests to Teams %+v; want one", requests)
			}
			body := requests[0].body
			if body["content"] != tc.content || body["messagetype"] != tc.ct {
				t.Errorf("content %q as %v; want %q as %s", body["content"], body["messagetype"], tc.content, tc.ct)
			}
			props, _ := body["properties"].(map[string]any)
			raw, _ := props["mentions"].(string)
			var got []entry
			if err := json.Unmarshal([]byte(raw), &got); err != nil {
				t.Fatalf("properties.mentions %q: %v", raw, err)
			}
			if len(got) != len(tc.entries) {
				t.Fatalf("mention entries %+v; want %+v", got, tc.entries)
			}
			for i := range got {
				if got[i] != tc.entries[i] {
					t.Errorf("entry %d: %+v; want %+v", i, got[i], tc.entries[i])
				}
			}
		})
	}
}
