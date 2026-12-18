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
	"encoding/base64"
	"encoding/json"
	"io"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const (
	editMe    = "8:orgid:00000000-0000-0000-0000-0000000000ee"
	editAlice = "8:orgid:00000000-0000-0000-0000-00000000000a"
	editChat  = "19:chat@thread.v2"
	amsImage  = `<p><img itemscope="image" src="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/imgo" alt="photo.jpg" itemtype="http://schema.skype.com/AMSImage" id="0-weu-d1-abc"></p>`
)

var personalFile = msteams.ChatFile{Name: "a.pdf", UniqueID: "u1", SiteID: "s1",
	WebURL:   "https://contoso-my.sharepoint.com/personal/ann_contoso_com/Documents/a.pdf",
	SiteURL:  "https://contoso-my.sharepoint.com/personal/ann_contoso_com",
	ShareURL: "https://contoso-my.sharepoint.com/:b:/g/personal/ann_contoso_com/EaBcDe?e=x1y2", ShareID: "share1"}

type teamsRequest struct {
	method string
	body   map[string]any
}

type teamsRecorder struct {
	mu       sync.Mutex
	requests []teamsRequest
}

func (r *teamsRecorder) all() []teamsRequest {
	r.mu.Lock()
	defer r.mu.Unlock()
	return append([]teamsRequest(nil), r.requests...)
}

func newEditTestClient(t *testing.T) (*TeamsClient, *agendaBot, *teamsRecorder) {
	t.Helper()
	tc, bot := newNoticesConnector(t)
	rec := &teamsRecorder{}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		raw, _ := io.ReadAll(r.Body)
		var body map[string]any
		_ = json.Unmarshal(raw, &body)
		rec.mu.Lock()
		rec.requests = append(rec.requests, teamsRequest{method: r.Method, body: body})
		rec.mu.Unlock()
		_, _ = w.Write([]byte(`{"OriginalArrivalTime":1700000000123}`))
	}))
	t.Cleanup(srv.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: editMe, SkypeToken: "skype-value",
		Endpoints: msteams.Endpoints{ChatSvcBase: srv.URL}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	client := newNoticesClient(tc, "login", teams)
	client.UserMRI = editMe
	client.UserLogin.Metadata = &UserLoginMetadata{DisplayName: "Me"}
	if err := tc.br.DB.Ghost.Insert(context.Background(), &database.Ghost{ID: teamsid.MakeUserID(editAlice), Name: "Alice Example"}); err != nil {
		t.Fatal(err)
	}
	return client, bot, rec
}

func matrixEdit(meta any, content *event.MessageEventContent) *bridgev2.MatrixEdit {
	edit := &bridgev2.MatrixEdit{EditTarget: &database.Message{ID: teamsid.MakeMessageID(editChat, "1700000000050"), Metadata: meta}}
	edit.Event = &event.Event{ID: "$edit"}
	edit.Content = &event.MessageEventContent{MsgType: content.MsgType, Body: "* " + content.Body, NewContent: content}
	edit.Portal = &bridgev2.Portal{Portal: &database.Portal{MXID: "!chat:example.com"}}
	return edit
}

func keptRecord() *MessageMetadata {
	return &MessageMetadata{Edit: &editRecord{Version: editRecordVersion, ReplyTo: "1700000000001", ReplyFrom: teamsid.MakeUserID(editAlice),
		Media: amsImage, Files: msteams.FileCardsJSON([]msteams.ChatFile{personalFile})}}
}

func onlyPut(t *testing.T, rec *teamsRecorder) map[string]any {
	t.Helper()
	requests := rec.all()
	if len(requests) != 1 || requests[0].method != http.MethodPut {
		t.Fatalf("requests to Teams %+v; want one edit", requests)
	}
	return requests[0].body
}

func TestEditCarriesTheMessagesPartsAgain(t *testing.T) {
	client, _, rec := newEditTestClient(t)
	edit := matrixEdit(keptRecord(), &event.MessageEventContent{MsgType: event.MsgImage, Body: "new caption", FileName: "photo.jpg"})
	if err := client.editInTeams(context.Background(), edit); err != nil {
		t.Fatal(err)
	}
	body := onlyPut(t, rec)
	content, _ := body["content"].(string)
	for _, want := range []string{`itemtype="http://schema.skype.com/Reply" itemid="1700000000001"`, "Alice Example", amsImage, "<p>new caption</p>"} {
		if !strings.Contains(content, want) {
			t.Errorf("edited content %q lacks %q", content, want)
		}
	}
	props, _ := body["properties"].(map[string]any)
	if props["files"] != keptRecord().Edit.Files {
		t.Errorf("properties.files %v; want the message's file cards again", props["files"])
	}
	if _, set := props["edittime"]; set {
		t.Error("edittime sent; its form is not read from a capture yet")
	}
}

func TestEditOfAReplyKeepsItsQuote(t *testing.T) {
	client, _, rec := newEditTestClient(t)
	meta := &MessageMetadata{Edit: &editRecord{Version: editRecordVersion, ReplyTo: "1700000000001", ReplyFrom: teamsid.MakeUserID(editAlice)}}
	if err := client.editInTeams(context.Background(), matrixEdit(meta, &event.MessageEventContent{MsgType: event.MsgText, Body: "new <text>"})); err != nil {
		t.Fatal(err)
	}
	body := onlyPut(t, rec)
	content, _ := body["content"].(string)
	if !strings.HasPrefix(content, `<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1700000000001">`) ||
		!strings.HasSuffix(content, "<p>new &lt;text&gt;</p>") || body["messagetype"] != "RichText/Html" {
		t.Errorf("edit of a reply: %v", body)
	}
}

func TestEditCarriesItsOwnMentions(t *testing.T) {
	client, _, rec := newEditTestClient(t)
	meta := &MessageMetadata{Edit: &editRecord{Version: editRecordVersion}}
	pill := `<a href="https://matrix.to/#/@msteams_` + string(teamsid.MakeUserID(editAlice)) + `:example.com">Alice Example</a> look`
	content := &event.MessageEventContent{MsgType: event.MsgText, Body: "Alice Example look", Format: event.FormatHTML, FormattedBody: pill}
	if err := client.editInTeams(context.Background(), matrixEdit(meta, content)); err != nil {
		t.Fatal(err)
	}
	props, _ := onlyPut(t, rec)["properties"].(map[string]any)
	if mentions, _ := props["mentions"].(string); !strings.Contains(mentions, editAlice) {
		t.Errorf("properties.mentions %v; want the edit's own mention", props["mentions"])
	}
}

func TestEditWithoutAUsableRecordIsRefused(t *testing.T) {
	for _, tc := range []struct {
		name, why string
		meta      any
	}{
		{"no metadata", whyNoEditRecord, nil},
		{"no record kept", whyNoEditRecord, &MessageMetadata{}},
		{"another version", whyEditRecordVersion, &MessageMetadata{Edit: &editRecord{Version: editRecordVersion + 1}}},
	} {
		client, bot, rec := newEditTestClient(t)
		err := client.editInTeams(context.Background(), matrixEdit(tc.meta, &event.MessageEventContent{MsgType: event.MsgText, Body: "new"}))
		if err == nil || len(rec.all()) != 0 {
			t.Errorf("%s: err %v, %d requests to Teams; want it refused and nothing sent", tc.name, err, len(rec.all()))
		}
		if len(bot.sent) != 1 || !strings.Contains(bot.sent[0].Body, "This edit was not made in Teams: "+tc.why) ||
			!strings.Contains(bot.sent[0].Body, "Edit the message in Teams instead.") || bot.sent[0].RelatesTo.GetReplyTo() != "$edit" {
			t.Errorf("%s: notices %+v", tc.name, bot.sent)
		}
	}
}

func TestEditRecordKeepsNoCredentialOrAddress(t *testing.T) {
	ctx := context.Background()
	if meta := editMetadata(ctx, keptRecord().Edit); meta.Edit == nil {
		t.Fatal("a record with a personal share link and an AMS picture was not kept")
	}
	for name, rec := range map[string]*editRecord{
		"an email address in the picture's name": {Media: strings.Replace(amsImage, "photo.jpg", "ann@contoso.example", 1)},
		"an email address in a file card":        {Files: `[{"fileName":"a.pdf","owner":"ann@contoso.example"}]`},
		"a userinfo part":                        {Files: `[{"objectUrl":"https://ann:pw@intranet/a.pdf"}]`},
		"a file card that is no JSON":            {Files: `[{"objectUrl":`},
		"over the size cap":                      {Media: strings.Repeat("x", maxEditRecordBytes)},
	} {
		if editMetadata(ctx, rec).Edit != nil {
			t.Errorf("%s: kept", name)
		}
	}
	for _, param := range credentialParams {
		for _, where := range []*editRecord{
			{Files: `[{"shareUrl":"https://contoso-my.sharepoint.com/a.pdf?e=1&` + strings.ToUpper(param) + `=x"}]`},
			{Media: `<img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/0/views/imgo?` + param + `=x">`},
		} {
			if editMetadata(ctx, where).Edit != nil {
				t.Errorf("a %s query parameter was kept: %+v", param, where)
			}
		}
	}
}

func TestSentMessageKeepsWhatAnEditNeeds(t *testing.T) {
	client, _, rec := newEditTestClient(t)
	msg := &bridgev2.MatrixMessage{ReplyTo: &database.Message{ID: teamsid.MakeMessageID(editChat, "1700000000001"), SenderID: teamsid.MakeUserID(editAlice)}}
	msg.Content = &event.MessageEventContent{MsgType: event.MsgText, Body: "answer"}
	msg.Portal = &bridgev2.Portal{Portal: &database.Portal{PortalKey: teamsid.MakePortalKey(editChat, "login", false), MXID: "!chat:example.com"}}
	resp, err := client.sendToTeams(context.Background(), msg)
	if err != nil || len(rec.all()) != 1 {
		t.Fatalf("send: %v, %d requests", err, len(rec.all()))
	}
	meta, _ := resp.DB.Metadata.(*MessageMetadata)
	if meta == nil || meta.Edit == nil || meta.Edit.ReplyTo != "1700000000001" || meta.Edit.ReplyFrom != teamsid.MakeUserID(editAlice) || meta.Edit.Media != "" {
		t.Errorf("kept %+v; want the reply target by its ids", meta)
	}
	kept := sentEditRecord("", "", amsImage, []msteams.ChatFile{personalFile})
	if kept.Media != amsImage || kept.Files != msteams.FileCardsJSON([]msteams.ChatFile{personalFile}) {
		t.Errorf("a picture and a file: kept %+v", kept)
	}
}

func TestReceivedMessagesKeepWhatAnEditNeedsForTheUsersOwnOnly(t *testing.T) {
	ctx := context.Background()
	client, _, _ := newEditTestClient(t)
	quote := `<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1700000000001"><strong itemprop="mri" itemid="` + editAlice +
		`">Alice Example</strong><span itemprop="time" itemid="1700000000001"></span><p itemprop="preview">earlier</p></blockquote>`
	files := msteams.FileCardsJSON([]msteams.ChatFile{personalFile})
	for _, tc := range []struct {
		name, from string
		want       bool
	}{{"the user's own", editMe, true}, {"another person's", editAlice, false}} {
		data := &msteams.Message{ID: "1700000000050", ThreadID: editChat, From: tc.from, Content: quote + "<p>answer</p>", Properties: map[string]any{"files": files}}
		out, err := client.convertIncomingMessage(ctx, nil, nil, data)
		if err != nil {
			t.Fatal(err)
		}
		for _, part := range out.Parts {
			meta, _ := part.DBMetadata.(*MessageMetadata)
			kept := meta != nil && meta.Edit != nil && meta.Edit.ReplyTo == "1700000000001" &&
				meta.Edit.ReplyFrom == teamsid.MakeUserID(editAlice) && meta.Edit.Files == files
			if kept != tc.want {
				t.Errorf("%s: kept %+v, want %v", tc.name, meta, tc.want)
			}
		}
	}
	rec, ok := receivedEditRecord(quote+amsImage+"<p>x</p>", nil)
	if !ok || rec.Media != `<img itemscope="image" src="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/imgo" alt="photo.jpg" itemtype="http://schema.skype.com/AMSImage" id="0-weu-d1-abc">` {
		t.Errorf("a picture: %+v %v", rec, ok)
	}
	for name, content := range map[string]string{
		"a voice message":          `<URIObject type="Audio.1/Message.1"><a href="https://eu-api.asm.skype.com/v1/objects/0/views/audio">Voice message</a></URIObject>`,
		"a file":                   `<URIObject type="File.1" uri="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc" url_thumbnail="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/thumbnail"><Title>a.pdf</Title><a href="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/original">a.pdf</a><OriginalName v="a.pdf"/><FileSize v="3"/></URIObject>`,
		"a quote without a sender": `<blockquote itemtype="http://schema.skype.com/Reply" itemid="1"><p>x</p></blockquote>`,
	} {
		if _, ok := receivedEditRecord(content, nil); ok {
			t.Errorf("%s: kept, though an edit could not send it again", name)
		}
	}
}

func TestEditRecordRefusesEveryPartTheBridgeReadsButCannotSendAgain(t *testing.T) {
	cases := map[string]string{
		"a file link": `<p>x</p><a href="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/original">a.pdf</a>`,
	}
	for _, kind := range []string{"Sticker", "Giphy", "FlikMsgPreview", "VideoMsg"} {
		cases[kind] = `<p>x</p><img src="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-abc/views/imgo" itemtype="http://schema.skype.com/` +
			kind + `" alt="a">`
	}
	for name, content := range cases {
		if n := len(msteams.ExtractAMSAttachments(content)); n != 1 {
			t.Errorf("%s: the bridge reads %d parts from it, want 1", name, n)
		}
		if _, ok := receivedEditRecord(content, nil); ok {
			t.Errorf("%s: kept, though an edit could not send it again", name)
		}
	}
}

// propertyCard is properties.cards as purple-teams and rusty-teams read it: JSON text of {contentType, content}.
const propertyCard = `[{"contentType":"application/vnd.microsoft.card.adaptive","content":{"type":"AdaptiveCard","body":[]}}]`

// editOfOwnMessage converts a message of the user's own and edits it from Matrix: refused reports the edit refused
// with the cards reason and nothing sent, sent that it went to Teams as one edit.
func editOfOwnMessage(t *testing.T, content string, cards any) (refused, sent bool) {
	t.Helper()
	ctx := context.Background()
	client, bot, rec := newEditTestClient(t)
	data := &msteams.Message{ID: "1700000000050", ThreadID: editChat, From: editMe, Content: content, Properties: map[string]any{"cards": cards}}
	out, err := client.convertIncomingMessage(ctx, nil, nil, data)
	if err != nil || len(out.Parts) == 0 {
		t.Fatalf("convert: %v, %+v", err, out)
	}
	err = client.editInTeams(ctx, matrixEdit(out.Parts[0].DBMetadata, &event.MessageEventContent{MsgType: event.MsgText, Body: "new"}))
	requests := rec.all()
	refused = err != nil && len(requests) == 0 && len(bot.sent) == 1 &&
		strings.Contains(bot.sent[0].Body, "This edit was not made in Teams: the bridge cannot send a message's cards again")
	return refused, err == nil && len(requests) == 1 && requests[0].method == http.MethodPut
}

func TestEditOfAMessageWithACardIsRefused(t *testing.T) {
	swift := base64.StdEncoding.EncodeToString([]byte(`{"attachments":[{"content":{"body":[{"type":"TextBlock","text":"build done"}]}}]}`))
	for _, tc := range []struct {
		name, content string
		cards         any
	}{
		{"cards as text", "<p>see the card</p>", propertyCard},
		{"cards as an array", "<p>x</p>", []any{map[string]any{"contentType": "application/vnd.microsoft.card.adaptive"}}},
		{"cards it cannot read", "<p>x</p>", `[{"contentType":`},
		{"cards of another kind", "<p>x</p>", 1.0},
		{"a card in SWIFT content", `<URIObject type="SWIFT.1"><Swift b64="` + swift + `" /></URIObject>`, nil},
	} {
		if refused, _ := editOfOwnMessage(t, tc.content, tc.cards); !refused {
			t.Errorf("%s: not refused with the cards reason, though the edit would delete the card", tc.name)
		}
	}
	for _, none := range []any{"", "[]", []any{}, nil} {
		if _, sent := editOfOwnMessage(t, "<p>x</p>", none); !sent {
			t.Errorf("no card in %#v: the edit did not go to Teams", none)
		}
	}
}

func TestEditMadeInTeamsReplacesTheRecord(t *testing.T) {
	client, _, _ := newEditTestClient(t)
	existing := []*database.Message{{PartID: "", Metadata: keptRecord()}}
	data := &msteams.Message{ID: "1700000000050", ThreadID: editChat, From: editMe, Content: "<p>no file now</p>"}
	if _, err := client.convertIncomingEdit(context.Background(), nil, nil, existing, data); err != nil {
		t.Fatal(err)
	}
	meta, _ := existing[0].Metadata.(*MessageMetadata)
	if meta == nil || meta.Edit == nil || meta.Edit.Files != "" || meta.Edit.ReplyTo != "" {
		t.Errorf("after an edit in Teams the record is %+v; want the message as it is now", meta)
	}
}

func TestEditsLogNoStoredLink(t *testing.T) {
	var logged bytes.Buffer
	ctx := zerolog.New(&logged).Level(zerolog.DebugLevel).WithContext(context.Background())
	client, _, _ := newEditTestClient(t)
	unsafe := keptRecord().Edit
	unsafe.Files = strings.Replace(unsafe.Files, "e=x1y2", "sig=x1y2", 1)
	editMetadata(ctx, unsafe)
	_ = client.editInTeams(ctx, matrixEdit(&MessageMetadata{}, &event.MessageEventContent{MsgType: event.MsgText, Body: "new"}))
	_ = client.editInTeams(ctx, matrixEdit(keptRecord(), &event.MessageEventContent{MsgType: event.MsgText, Body: "new"}))
	for _, part := range []string{"contoso", "sharepoint", "ann_", "asm.skype", "EaBcDe", "objects/0-weu"} {
		if strings.Contains(logged.String(), part) {
			t.Errorf("the log holds %q of a stored link: %s", part, logged.String())
		}
	}
}
