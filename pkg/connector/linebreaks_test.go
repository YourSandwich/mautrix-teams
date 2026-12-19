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
	"slices"
	"strings"
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const twoLines = "first line\nsecond line"

// twoLinesInHTML reports whether HTML shows the two lines apart: a <br> or a paragraph between them.
func twoLinesInHTML(htmlBody string) bool {
	return strings.Contains(htmlBody, "first line<br>second line") || strings.Contains(htmlBody, "first line<br/>second line") ||
		strings.Contains(htmlBody, "first line</p><p>second line")
}

func TestMultiLineReplyFromMatrixKeepsItsLineBreaks(t *testing.T) {
	for _, tc := range []struct {
		name    string
		content *event.MessageEventContent
	}{
		{"plain body", &event.MessageEventContent{MsgType: event.MsgText, Body: twoLines}},
		{"formatted body", &event.MessageEventContent{MsgType: event.MsgText, Body: twoLines, Format: event.FormatHTML,
			FormattedBody: "first line<br>second line"}},
	} {
		client, portal, rec := quoteClient(t, &event.MessageEventContent{MsgType: event.MsgText, Body: "earlier"})
		msg := &bridgev2.MatrixMessage{ReplyTo: &database.Message{ID: teamsid.MakeMessageID(editChat, r14Quoted), SenderID: teamsid.MakeUserID(editAlice)}}
		msg.Content = tc.content
		msg.Portal = portal
		if _, err := client.sendToTeams(context.Background(), msg); err != nil {
			t.Fatal(err)
		}
		if content, _ := onlyRequest(t, rec, "POST"); !twoLinesInHTML(content) {
			t.Errorf("%s: the reply sent to Teams is %q, its two lines run together", tc.name, content)
		}
	}
}

func TestMultiLineEditOfAReplyFromMatrixKeepsItsLineBreaks(t *testing.T) {
	client, portal, rec := quoteClient(t, &event.MessageEventContent{MsgType: event.MsgText, Body: "earlier"})
	meta := &MessageMetadata{Edit: &editRecord{Version: editRecordVersion, ReplyTo: r14Quoted, ReplyFrom: teamsid.MakeUserID(editAlice)}}
	edit := matrixEdit(meta, &event.MessageEventContent{MsgType: event.MsgText, Body: twoLines})
	edit.Portal = portal
	if err := client.editInTeams(context.Background(), edit); err != nil {
		t.Fatal(err)
	}
	if content, _ := onlyRequest(t, rec, "PUT"); !twoLinesInHTML(content) {
		t.Errorf("the edit sent to Teams is %q, its two lines run together", content)
	}
}

func TestMultiLineCaptionFromMatrixKeepsItsLineBreaks(t *testing.T) {
	caption, _ := (&TeamsClient{}).captionToTeams(context.Background(),
		&event.MessageEventContent{MsgType: event.MsgImage, Body: twoLines, FileName: "photo.jpg"})
	if !twoLinesInHTML(caption) {
		t.Errorf("the caption sent to Teams is %q, its two lines run together", caption)
	}
}

func TestMultiLineReplyFromTeamsKeepsItsLineBreaks(t *testing.T) {
	quote := `<blockquote itemtype="http://schema.skype.com/Reply" itemid="1700000000001"><p>quoted</p></blockquote>`
	for _, tc := range []struct{ name, text string }{
		{"a break", "<p>first line<br>second line</p>"},
		{"two paragraphs", "<p>first line</p><p>second line</p>"},
	} {
		data := &msteams.Message{ThreadID: "19:chat@thread.v2", MessageType: "RichText/Html", Content: quote + tc.text}
		checkTwoLinesInMatrix(t, tc.name, data, "first line", "second line")
	}
}

// checkTwoLinesInMatrix converts data and wants first and second as lines of the Matrix body, and apart in its HTML.
func checkTwoLinesInMatrix(t *testing.T, name string, data *msteams.Message, first, second string) {
	t.Helper()
	out, err := (&TeamsClient{}).convertIncomingMessage(context.Background(), nil, nil, data)
	if err != nil || len(out.Parts) != 1 {
		t.Fatalf("%s: %v, %+v", name, err, out)
	}
	got := out.Parts[0].Content
	if lines := strings.Split(got.Body, "\n"); !slices.Contains(lines, first) || !slices.Contains(lines, second) {
		t.Errorf("%s: the Matrix body is %q, want the lines %q and %q", name, got.Body, first, second)
	}
	if got.FormattedBody != "" && !strings.Contains(got.FormattedBody, "line<br>second line") &&
		!strings.Contains(got.FormattedBody, "line</p><p>second line") {
		t.Errorf("%s: the Matrix formatted body is %q, its two lines run together", name, got.FormattedBody)
	}
}
