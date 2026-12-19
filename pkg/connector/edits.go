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
	"fmt"
	"html"
	"net/url"
	"regexp"
	"slices"
	"strings"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const (
	editRecordVersion  = 1
	maxEditRecordBytes = 16 << 10
)

// editRecord is what a message of the user's own carried besides its text, as
// Teams has it: a Teams edit replaces the whole message, so an edit from Matrix
// sends these again.
type editRecord struct {
	Version int `json:"v"`
	// The message it quotes, by ids; the quote is built again at edit time.
	ReplyTo   string           `json:"reply_to,omitempty"`
	ReplyFrom networkid.UserID `json:"reply_from,omitempty"`
	// Its inline AMS image and video tags, and its properties.files.
	Media string `json:"media,omitempty"`
	Files string `json:"files,omitempty"`
	// It carries a card, which an edit cannot send again: its edits are refused.
	Cards bool `json:"cards,omitempty"`
}

var (
	urlInText   = regexp.MustCompile(`(?i)\b[a-z][a-z0-9+.-]*://[^\s"'<>]+`)
	emailInText = regexp.MustCompile(`[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)+`)
	// Query names that carry a credential, the SAS-shaped ones included.
	credentialParams = []string{"sig", "signature", "token", "access_token", "key", "code", "se", "sp", "sv", "sr", "skoid"}

	amsMediaTag = regexp.MustCompile(`(?is)<img\b[^>]*itemtype=["']http://schema\.skype\.com/AMSImage["'][^>]*>|<video\b[^>]*itemtype=["']http://schema\.skype\.com/AMSVideo["'][^>]*>.*?</video>`)
	quoteAuthor = regexp.MustCompile(`(?is)<strong\b[^>]*\bitemprop=["']mri["'][^>]*>`)
	itemIDAttr  = regexp.MustCompile(`(?i)\bitemid=["']([^"']+)["']`)
)

// editMetadata is the message metadata that keeps rec, with no record when rec is
// over the size cap or holds a credential-shaped link or an email address: that
// message's edits are refused.
func editMetadata(ctx context.Context, rec *editRecord) *MessageMetadata {
	rec.Version = editRecordVersion
	raw, err := json.Marshal(rec)
	reason := ""
	switch {
	case err != nil:
		reason = "unencodable"
	case len(raw) > maxEditRecordBytes:
		reason = "over the size cap"
	case !storable(rec):
		reason = "a credential-shaped link or an address"
	default:
		return &MessageMetadata{Edit: rec}
	}
	zerolog.Ctx(ctx).Debug().Str("reason", reason).Msg("Kept no edit record for a message")
	return &MessageMetadata{}
}

func storable(rec *editRecord) bool {
	texts := []string{rec.ReplyTo, string(rec.ReplyFrom), html.UnescapeString(rec.Media)}
	if rec.Files != "" {
		var files any
		if json.Unmarshal([]byte(rec.Files), &files) != nil {
			return false
		}
		texts = appendStrings(texts, files)
	}
	for _, text := range texts {
		if emailInText.MatchString(text) {
			return false
		}
		for _, raw := range urlInText.FindAllString(text, -1) {
			if !safeURL(raw) {
				return false
			}
		}
	}
	return true
}

func appendStrings(out []string, v any) []string {
	switch v := v.(type) {
	case string:
		out = append(out, v)
	case []any:
		for _, item := range v {
			out = appendStrings(out, item)
		}
	case map[string]any:
		for key, item := range v {
			out = appendStrings(append(out, key), item)
		}
	}
	return out
}

func safeURL(raw string) bool {
	u, err := url.Parse(raw)
	if err != nil || u.User != nil {
		return false
	}
	for name := range u.Query() {
		if slices.Contains(credentialParams, strings.ToLower(name)) {
			return false
		}
	}
	return true
}

// sentEditRecord keeps what HandleMatrixMessage sent besides the text.
func sentEditRecord(replyTo string, replyFrom networkid.UserID, media string, files []msteams.ChatFile) *editRecord {
	rec := &editRecord{ReplyTo: replyTo, ReplyFrom: replyFrom, Media: media}
	if len(files) > 0 {
		rec.Files = msteams.FileCardsJSON(files)
	}
	return rec
}

// receivedEditRecord keeps what a message of the user's own from Teams carried
// besides its text, or that it carries a card; false when it holds another part an
// edit could not send again.
func receivedEditRecord(content string, props map[string]any) (*editRecord, bool) {
	lower := strings.ToLower(content)
	switch {
	case strings.Contains(lower, "<swift") || carriesCards(props["cards"]):
		return &editRecord{Cards: true}, true
	case strings.Contains(lower, "<urio") || msteams.CarriesStickerOrFileLink(content):
		return nil, false
	}
	rec := &editRecord{Media: strings.Join(amsMediaTag.FindAllString(content, -1), "")}
	if parent := msteams.ExtractReplyParent(content); parent != "" {
		author := itemIDAttr.FindStringSubmatch(quoteAuthor.FindString(content))
		if len(author) < 2 {
			return nil, false
		}
		rec.ReplyTo, rec.ReplyFrom = parent, teamsid.MakeUserID(author[1])
	}
	switch files := props["files"].(type) {
	case nil:
	case string:
		if files != "" && files != "[]" {
			rec.Files = files
		}
	default:
		raw, err := json.Marshal(files)
		if err != nil {
			return nil, false
		}
		rec.Files = string(raw)
	}
	return rec, true
}

// keepEditRecord puts on every part of a message of the user's own what an edit from Matrix must send again.
func (t *TeamsClient) keepEditRecord(ctx context.Context, data *msteams.Message, parts []*bridgev2.ConvertedMessagePart) {
	if data.From != t.UserMRI {
		return
	}
	if rec, ok := receivedEditRecord(data.Content, data.Properties); ok {
		meta := editMetadata(ctx, rec)
		for _, p := range parts {
			p.DBMetadata = meta
		}
	}
}

// carriesCards reports whether properties.cards may hold a card; one it cannot read counts as holding one.
func carriesCards(v any) bool {
	switch cards := v.(type) {
	case nil:
		return false
	case string:
		var list []json.RawMessage
		return cards != "" && (json.Unmarshal([]byte(cards), &list) != nil || len(list) > 0)
	case []any:
		return len(cards) > 0
	default:
		return true
	}
}

const (
	whyCards        = "the bridge cannot send a message's cards again, so it does not edit a message that carries one"
	whyNoEditRecord = "the bridge keeps what an edit must send again (files, pictures, the quote) only for messages " +
		"sent after its update, and it has not for this one"
	whyEditRecordVersion = "the bridge kept this message's files, pictures and quote in a form it cannot read"
)

// refuseEdit tells the room in one line that the edit was not made in Teams and
// why, rather than sending an edit that deletes what the message carried.
func (t *TeamsClient) refuseEdit(ctx context.Context, msg *bridgev2.MatrixEdit, why string) error {
	text := "⚠️ This edit was not made in Teams: " + why + ". Edit the message in Teams instead."
	content := &event.MessageEventContent{MsgType: event.MsgNotice, Body: text, RelatesTo: (&event.RelatesTo{}).SetReplyTo(msg.Event.ID)}
	if _, err := t.Main.br.Bot.SendMessage(ctx, msg.Portal.MXID, event.EventMessage, &event.Content{Parsed: content}, nil); err != nil {
		zerolog.Ctx(ctx).Err(err).Msg("Failed to send the notice of a refused edit")
	}
	return bridgev2.WrapErrorInStatus(fmt.Errorf("edit not made in Teams: %s", why)).
		WithIsCertain(true).WithErrorAsMessage().WithSendNotice(false).WithErrorReason(event.MessageStatusUnsupported)
}

// editInTeams sends the edit with the quote, media and files the message carried.
func (t *TeamsClient) editInTeams(ctx context.Context, msg *bridgev2.MatrixEdit) error {
	threadID, messageID, ok := teamsid.ParseMessageID(msg.EditTarget.ID)
	if !ok {
		return fmt.Errorf("invalid message id")
	}
	var rec *editRecord
	if meta, ok := msg.EditTarget.Metadata.(*MessageMetadata); ok && meta != nil {
		rec = meta.Edit
	}
	switch {
	case rec == nil:
		return t.refuseEdit(ctx, msg, whyNoEditRecord)
	case rec.Version != editRecordVersion:
		return t.refuseEdit(ctx, msg, whyEditRecordVersion)
	case rec.Cards:
		return t.refuseEdit(ctx, msg, whyCards)
	}
	newContent := *msg.Content
	if msg.Content.NewContent != nil {
		newContent = *msg.Content.NewContent
	}
	opts := msteams.SendOptions{Importance: takeImportance(&newContent), FilesJSON: rec.Files}
	var text string
	switch newContent.MsgType {
	case event.MsgImage, event.MsgFile, event.MsgVideo, event.MsgAudio:
		text, opts.Mentions = t.captionToTeams(ctx, &newContent)
		opts.ContentType = "html"
	default:
		text, opts.ContentType, opts.Mentions = t.matrixContentToTeams(ctx, &newContent)
	}
	quote := ""
	if rec.ReplyTo != "" {
		quote, opts.Quote = t.teamsReplyBlockquote(ctx, msg.Portal, rec.ReplyTo, rec.ReplyFrom)
	}
	if (quote != "" || rec.Media != "") && opts.ContentType == "text" {
		text, opts.ContentType = htmlParagraph(html.EscapeString(text)), "html"
	}
	return failedSend(t.Client.EditMessage(ctx, threadID, messageID, quote+rec.Media+text, opts))
}
