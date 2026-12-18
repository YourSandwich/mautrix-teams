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
	"errors"
	"html"
	"strings"
	"testing"
	"time"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const r14Quoted = "1700000000001"

var r14QtdMsgs = `[{"messageId":"` + r14Quoted + `","sender":"` + editAlice + `","time":` + r14Quoted + `}]`

type quoteBot struct {
	bridgev2.MatrixAPI
	events map[id.EventID]*event.Event
}

func (b *quoteBot) GetEvent(_ context.Context, _ id.RoomID, eventID id.EventID) (*event.Event, error) {
	if evt, ok := b.events[eventID]; ok {
		return evt, nil
	}
	return nil, errors.New("M_NOT_FOUND")
}

// quoteClient is the edit test client with Alice's message r14Quoted bridged as $quoted, whose Matrix event holds
// quoted; with quoted nil the event cannot be read.
func quoteClient(t *testing.T, quoted *event.MessageEventContent) (*TeamsClient, *bridgev2.Portal, *teamsRecorder) {
	t.Helper()
	ctx := context.Background()
	client, _, rec := newEditTestClient(t)
	br := client.Main.br
	key := teamsid.MakePortalKey(editChat, "login", false)
	if err := br.DB.Portal.Insert(ctx, &database.Portal{BridgeID: br.ID, PortalKey: key, MXID: "!chat:example.com", Metadata: &PortalMetadata{}}); err != nil {
		t.Fatal(err)
	}
	if err := br.DB.Message.Insert(ctx, &database.Message{ID: teamsid.MakeMessageID(editChat, r14Quoted), MXID: "$quoted", Room: key,
		SenderID: teamsid.MakeUserID(editAlice), Timestamp: time.UnixMilli(1700000000001)}); err != nil {
		t.Fatal(err)
	}
	bot := &quoteBot{events: map[id.EventID]*event.Event{}}
	if quoted != nil {
		bot.events["$quoted"] = &event.Event{ID: "$quoted", Type: event.EventMessage, Content: event.Content{Parsed: quoted}}
	}
	br.Bot = bot
	return client, &bridgev2.Portal{Portal: &database.Portal{PortalKey: key, MXID: "!chat:example.com"}}, rec
}

func onlyRequest(t *testing.T, rec *teamsRecorder, method string) (content string, props map[string]any) {
	t.Helper()
	requests := rec.all()
	if len(requests) != 1 || requests[0].method != method {
		t.Fatalf("requests to Teams %+v; want one %s", requests, method)
	}
	content, _ = requests[0].body["content"].(string)
	props, _ = requests[0].body["properties"].(map[string]any)
	return content, props
}

func TestR14ReplyFromMatrixQuotesTheRealTextAndNamesTheQuotedMessage(t *testing.T) {
	long := strings.Repeat("é", 250)
	for _, tc := range []struct {
		name    string
		quoted  *event.MessageEventContent
		preview string
	}{
		{"text, whitespace collapsed", &event.MessageEventContent{MsgType: event.MsgText, Body: "see you\n  at noon "}, "see you at noon"},
		{"markup stays text", &event.MessageEventContent{MsgType: event.MsgText, Body: "a <b> & c"}, "a <b> & c"},
		{"long text cut by characters", &event.MessageEventContent{MsgType: event.MsgText, Body: long}, long[:2*200]},
		{"its own reply fallback dropped", &event.MessageEventContent{MsgType: event.MsgText, Body: "> <@a:example.com> older\n\nmy answer",
			Format: event.FormatHTML, FormattedBody: "<mx-reply><blockquote>older</blockquote></mx-reply>my answer",
			RelatesTo: (&event.RelatesTo{}).SetReplyTo("$older")}, "my answer"},
		{"picture with a caption", &event.MessageEventContent{MsgType: event.MsgImage, Body: "look", FileName: "photo.jpg"}, "look"},
		{"picture without text", &event.MessageEventContent{MsgType: event.MsgImage, Body: "photo.jpg", FileName: "photo.jpg"}, "📷"},
		{"file without text", &event.MessageEventContent{MsgType: event.MsgFile, Body: "a.pdf", FileName: "a.pdf"}, "📄"},
		{"video without text", &event.MessageEventContent{MsgType: event.MsgVideo, Body: "clip.mp4", FileName: "clip.mp4"}, ""},
		{"event that cannot be read", nil, ""},
	} {
		t.Run(tc.name, func(t *testing.T) {
			client, portal, rec := quoteClient(t, tc.quoted)
			msg := &bridgev2.MatrixMessage{ReplyTo: &database.Message{ID: teamsid.MakeMessageID(editChat, r14Quoted), SenderID: teamsid.MakeUserID(editAlice)}}
			msg.Content = &event.MessageEventContent{MsgType: event.MsgText, Body: "answer"}
			msg.Portal = portal
			if _, err := client.sendToTeams(context.Background(), msg); err != nil {
				t.Fatal(err)
			}
			content, props := onlyRequest(t, rec, "POST")
			if want := `<p itemprop="preview">` + html.EscapeString(tc.preview) + `</p></blockquote>`; !strings.Contains(content, want) {
				t.Errorf("content %q lacks %q", content, want)
			}
			if props["qtdMsgs"] != r14QtdMsgs {
				t.Errorf("properties.qtdMsgs %v; want %s", props["qtdMsgs"], r14QtdMsgs)
			}
		})
	}
}

func TestR14EditOfAReplyKeepsTheRealPreviewAndQtdMsgs(t *testing.T) {
	client, portal, rec := quoteClient(t, &event.MessageEventContent{MsgType: event.MsgText, Body: "earlier text"})
	meta := &MessageMetadata{Edit: &editRecord{Version: editRecordVersion, ReplyTo: r14Quoted, ReplyFrom: teamsid.MakeUserID(editAlice)}}
	edit := matrixEdit(meta, &event.MessageEventContent{MsgType: event.MsgText, Body: "new"})
	edit.Portal = portal
	if err := client.editInTeams(context.Background(), edit); err != nil {
		t.Fatal(err)
	}
	content, props := onlyRequest(t, rec, "PUT")
	if !strings.Contains(content, `<p itemprop="preview">earlier text</p></blockquote>`) || props["qtdMsgs"] != r14QtdMsgs {
		t.Errorf("edit of a reply: content %q, qtdMsgs %v", content, props["qtdMsgs"])
	}
}

func TestR14MessageWithoutAReplyCarriesNoQuote(t *testing.T) {
	client, portal, rec := quoteClient(t, nil)
	msg := &bridgev2.MatrixMessage{}
	msg.Content = &event.MessageEventContent{MsgType: event.MsgText, Body: "plain"}
	msg.Portal = portal
	if _, err := client.sendToTeams(context.Background(), msg); err != nil {
		t.Fatal(err)
	}
	if content, props := onlyRequest(t, rec, "POST"); strings.Contains(content, "blockquote") || props["qtdMsgs"] != nil {
		t.Errorf("a message without a reply: content %q, properties %v", content, props)
	}
}
