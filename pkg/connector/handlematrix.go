// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2024 Tulir Asokan (mautrix-slack)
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
	"fmt"
	"html"
	"regexp"
	"strconv"
	"strings"
	"time"

	"github.com/rs/zerolog"
	"go.mau.fi/util/variationselector"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

var (
	_ bridgev2.EditHandlingNetworkAPI        = (*TeamsClient)(nil)
	_ bridgev2.RedactionHandlingNetworkAPI   = (*TeamsClient)(nil)
	_ bridgev2.ReactionHandlingNetworkAPI    = (*TeamsClient)(nil)
	_ bridgev2.ReadReceiptHandlingNetworkAPI = (*TeamsClient)(nil)
	_ bridgev2.TypingHandlingNetworkAPI      = (*TeamsClient)(nil)
	_ bridgev2.RoomNameHandlingNetworkAPI    = (*TeamsClient)(nil)
	_ bridgev2.MembershipHandlingNetworkAPI  = (*TeamsClient)(nil)
)

func (t *TeamsClient) HandleMatrixMessage(ctx context.Context, msg *bridgev2.MatrixMessage) (*bridgev2.MatrixMessageResponse, error) {
	if !t.IsLoggedIn() {
		return nil, bridgev2.ErrNotLoggedIn
	}
	return t.sendToTeams(ctx, msg)
}

func (t *TeamsClient) sendToTeams(ctx context.Context, msg *bridgev2.MatrixMessage) (*bridgev2.MatrixMessageResponse, error) {
	threadID := teamsid.ParsePortalID(msg.Portal.ID)
	if threadID == "" {
		return nil, errors.New("invalid portal id")
	}
	opts := msteams.SendOptions{
		DisplayName: t.UserLogin.Metadata.(*UserLoginMetadata).DisplayName,
	}
	var replyTo string
	var replyFrom networkid.UserID
	if isTeamsChannelThread(threadID) && msg.ThreadRoot != nil {
		// Channels: route the message into the Teams thread via the
		// ";messageid=<root>" conversation-id suffix.
		if _, rootMsg, ok := teamsid.ParseMessageID(msg.ThreadRoot.ID); ok {
			opts.ParentID = rootMsg
		}
	}
	// Include a quoted-reply blockquote whenever Matrix carries an explicit
	// reply target: for DMs/groups this is the only way to convey the reply,
	// and for channels it preserves "replying to this specific thread post"
	// even though all messages in the thread share the same parent route.
	if msg.ReplyTo != nil {
		if _, replyMsg, ok := teamsid.ParseMessageID(msg.ReplyTo.ID); ok {
			if msg.ThreadRoot == nil || msg.ReplyTo.ID != msg.ThreadRoot.ID {
				replyTo, replyFrom = replyMsg, msg.ReplyTo.SenderID
			}
		}
	} else if msg.ThreadRoot != nil && !isTeamsChannelThread(threadID) {
		// Non-channel thread with no explicit reply target: fall back to
		// quoting the thread root so Teams users see the context.
		if _, rootMsg, ok := teamsid.ParseMessageID(msg.ThreadRoot.ID); ok {
			replyTo, replyFrom = rootMsg, msg.ThreadRoot.SenderID
		}
	}
	replyPrefix := ""
	if replyTo != "" {
		replyPrefix, opts.Quote = t.teamsReplyBlockquote(ctx, msg.Portal, replyTo, replyFrom)
	}

	content, media := "", ""
	var files []msteams.ChatFile
	switch msg.Content.MsgType {
	case event.MsgImage, event.MsgFile, event.MsgVideo, event.MsgAudio:
		var err error
		media, files, err = t.matrixMediaToTeams(ctx, msg)
		if err != nil {
			return nil, failedSend(err)
		}
		captioned := *msg.Content
		if captioned.GetCaption() != "" {
			opts.Importance = takeImportance(&captioned)
		}
		caption, mentions := t.captionToTeams(&captioned)
		content = media + caption
		opts.ContentType = "html"
		opts.Mentions = mentions
		opts.Files = files
	default:
		text := *msg.Content
		opts.Importance = takeImportance(&text)
		body, ct, mentions := t.matrixContentToTeams(&text)
		content = body
		opts.ContentType = ct
		opts.Mentions = mentions
	}
	if replyPrefix != "" {
		if opts.ContentType == "text" {
			content = "<p>" + html.EscapeString(content) + "</p>"
			opts.ContentType = "html"
		}
		content = replyPrefix + content
	}

	id, err := t.Client.SendMessage(ctx, threadID, content, opts)
	if err != nil {
		return nil, failedSend(err)
	}
	return &bridgev2.MatrixMessageResponse{
		DB: &database.Message{
			ID:        teamsid.MakeMessageID(threadID, id),
			SenderID:  teamsid.MakeUserID(t.UserMRI),
			Timestamp: teamsArrivalTime(id),
			Metadata:  editMetadata(ctx, sentEditRecord(replyTo, replyFrom, media, files)),
		},
	}, nil
}

// Teams message ids are the server's arrival time in milliseconds.
func teamsArrivalTime(messageID string) time.Time {
	if ms, err := strconv.ParseInt(messageID, 10, 64); err == nil {
		return time.UnixMilli(ms)
	}
	return time.Now()
}

// matrixMediaToTeams uploads images, video and audio to AMS for inline HTML,
// and other files as file cards: to OneDrive for chats, and to the team's
// SharePoint site for channels.
func (t *TeamsClient) matrixMediaToTeams(ctx context.Context, msg *bridgev2.MatrixMessage) (string, []msteams.ChatFile, error) {
	mxc := msg.Content.URL
	if msg.Content.File != nil {
		mxc = msg.Content.File.URL
	}
	if mxc == "" {
		return "", nil, errors.New("media event has no url")
	}
	contentType := "application/octet-stream"
	if msg.Content.Info != nil && msg.Content.Info.MimeType != "" {
		contentType = msg.Content.Info.MimeType
	}
	name := msg.Content.GetFileName()
	if name == "" {
		name = "file"
	}
	threadID := teamsid.ParsePortalID(msg.Portal.ID)
	inline := strings.HasPrefix(contentType, "image/") || strings.HasPrefix(contentType, "video/") || strings.HasPrefix(contentType, "audio/")
	data, err := t.Main.br.Bot.DownloadMedia(ctx, mxc, msg.Content.File)
	if err != nil {
		return "", nil, fmt.Errorf("download matrix media: %w", err)
	}
	if !inline {
		file, err := t.uploadFile(ctx, threadID, name, data)
		if err != nil {
			return "", nil, err
		}
		return "", []msteams.ChatFile{*file}, nil
	}
	// Teams recognises voice messages by the AMS object filename literally
	// being "Voice message"; without that the web client renders it as a
	// plain download link instead of inlining an audio player.
	uploadName := name
	if strings.HasPrefix(contentType, "audio/") {
		uploadName = "Voice message"
	}
	att, err := t.Client.UploadAttachment(ctx, threadID, uploadName, contentType, data)
	if err != nil {
		return "", nil, fmt.Errorf("upload to ams: %w", err)
	}
	switch {
	case strings.HasPrefix(contentType, "image/"):
		return fmt.Sprintf(
			`<p><img itemscope="image" style="vertical-align:bottom" src="%s" alt="%s" itemtype="http://schema.skype.com/AMSImage" id="%s" itemid="%s" href="%s" target-src="%s"></p>`,
			att.URL, html.EscapeString(name), att.ID, att.ID, att.URL, att.URL,
		), nil, nil
	case strings.HasPrefix(contentType, "video/"):
		return videoTagHTML(att.URL, name, msg.Content.Info), nil, nil
	}
	return fmt.Sprintf(`<a href="%s">Voice message</a>`, att.URL), nil, nil
}

func (t *TeamsClient) uploadFile(ctx context.Context, threadID, name string, data []byte) (*msteams.ChatFile, error) {
	if !isTeamsChannelThread(threadID) {
		file, err := t.Client.UploadChatFile(ctx, threadID, name, data)
		if err != nil {
			return nil, fmt.Errorf("upload to onedrive: %w", err)
		}
		return file, nil
	}
	teams, err := t.Client.ListTeams(ctx)
	if err != nil {
		return nil, fmt.Errorf("find the channel's team: %w", err)
	}
	groupID := channelGroupID(teams, threadID)
	if groupID == "" {
		return nil, errors.New("find the channel's team: not among the joined teams")
	}
	file, err := t.Client.UploadChannelFile(ctx, groupID, threadID, name, data)
	if err != nil {
		return nil, fmt.Errorf("upload to the channel's files: %w", err)
	}
	return file, nil
}

// channelGroupID returns the Microsoft 365 group id of the channel's team.
func channelGroupID(teams []msteams.Team, channelID string) string {
	for _, team := range teams {
		for _, ch := range team.Channels {
			if ch.ID == channelID {
				return team.GroupID
			}
		}
	}
	return ""
}

// videoTagHTML emits the <video itemtype=".../AMSVideo"> element that Teams
// clients recognise as an inline-playable video. Width/height/duration are
// pulled from the Matrix FileInfo when present; Teams also accepts the tag
// without them but then renders a static fallback.
func videoTagHTML(url, name string, info *event.FileInfo) string {
	var attrs string
	if info != nil {
		if info.Width > 0 {
			attrs += fmt.Sprintf(` width="%d"`, info.Width)
		}
		if info.Height > 0 {
			attrs += fmt.Sprintf(` height="%d"`, info.Height)
		}
		if info.Duration > 0 {
			attrs += fmt.Sprintf(` data-duration="PT%.2fS"`, float64(info.Duration)/1000)
		}
	}
	return fmt.Sprintf(
		`<video src="%s" itemscope="" itemtype="http://schema.skype.com/AMSVideo"%s>%s</video>`,
		url, attrs, html.EscapeString(name),
	)
}

func (t *TeamsClient) HandleMatrixEdit(ctx context.Context, msg *bridgev2.MatrixEdit) error {
	if !t.IsLoggedIn() {
		return bridgev2.ErrNotLoggedIn
	}
	return t.editInTeams(ctx, msg)
}

func (t *TeamsClient) HandleMatrixMessageRemove(ctx context.Context, msg *bridgev2.MatrixMessageRemove) error {
	if !t.IsLoggedIn() {
		return bridgev2.ErrNotLoggedIn
	}
	threadID, messageID, ok := teamsid.ParseMessageID(msg.TargetMessage.ID)
	if !ok {
		return errors.New("invalid message id")
	}
	return t.Client.DeleteMessage(ctx, threadID, messageID)
}

func (t *TeamsClient) PreHandleMatrixReaction(ctx context.Context, msg *bridgev2.MatrixReaction) (bridgev2.MatrixReactionPreResponse, error) {
	key, err := t.teamsReactionKey(ctx, msg)
	if err != nil {
		return bridgev2.MatrixReactionPreResponse{}, err
	}
	// Store the EmojiID as the Teams reaction key (not the glyph) so the echoed
	// ReactionSync, which is keyed on the same key, dedups instead of duplicating.
	return bridgev2.MatrixReactionPreResponse{
		SenderID: teamsid.MakeUserID(t.UserMRI),
		EmojiID:  networkid.EmojiID(key),
	}, nil
}

func (t *TeamsClient) teamsReactionKey(ctx context.Context, msg *bridgev2.MatrixReaction) (string, error) {
	reactions, err := t.Main.br.DB.Reaction.GetAllToMessage(ctx, msg.Portal.Receiver, msg.TargetMessage.ID)
	if err != nil {
		return "", fmt.Errorf("read the reactions to the message: %w", err)
	}
	if strings.HasPrefix(msg.Content.RelatesTo.Key, "mxc://") {
		return t.pictureReactionKey(ctx, reactions, msg.Content.RelatesTo.Key)
	}
	catalog := msteams.TeamsReactionKey(msg.Content.RelatesTo.Key)
	shown := variationselector.Remove(msg.Content.RelatesTo.Key)
	var found string
	for _, r := range reactions {
		key := string(r.EmojiID)
		glyph := msteams.DecodeReactionKey(key)
		// Teams lists acknowledgements among reactions; a key that decodes to itself has no emoji.
		if key == msteams.AcknowledgementKey || glyph == key || variationselector.Remove(glyph) != shown {
			continue
		}
		if key == catalog {
			return key, nil
		}
		if found == "" || key < found {
			found = key
		}
	}
	if found == "" {
		return catalog, nil
	}
	return found, nil
}

var errUnknownPictureReaction = errors.New("no organisation's emoji on the message has this picture")

func (t *TeamsClient) pictureReactionKey(ctx context.Context, reactions []*database.Reaction, picture string) (string, error) {
	for _, r := range reactions {
		key := string(r.EmojiID)
		if _, objectID, custom := strings.Cut(key, ";"); custom && t.Main.br.DB.KV.Get(ctx, customEmojiPictureKey(objectID)) == picture {
			return key, nil
		}
	}
	return "", errUnknownPictureReaction
}

func (t *TeamsClient) HandleMatrixReaction(ctx context.Context, msg *bridgev2.MatrixReaction) (*database.Reaction, error) {
	if !t.IsLoggedIn() {
		return nil, bridgev2.ErrNotLoggedIn
	}
	threadID, messageID, ok := teamsid.ParseMessageID(msg.TargetMessage.ID)
	if !ok {
		return nil, errors.New("invalid message id")
	}
	return nil, t.Client.AddReaction(ctx, threadID, messageID, string(msg.PreHandleResp.EmojiID))
}

func (t *TeamsClient) HandleMatrixReactionRemove(ctx context.Context, msg *bridgev2.MatrixReactionRemove) error {
	if !t.IsLoggedIn() {
		return bridgev2.ErrNotLoggedIn
	}
	threadID, messageID, ok := teamsid.ParseMessageID(msg.TargetReaction.MessageID)
	if !ok {
		return errors.New("invalid message id")
	}
	return t.Client.RemoveReaction(ctx, threadID, messageID, string(msg.TargetReaction.EmojiID))
}

func (t *TeamsClient) HandleMatrixReadReceipt(ctx context.Context, msg *bridgev2.MatrixReadReceipt) error {
	if !t.IsLoggedIn() || !t.Main.Config.Presence.SendReadReceipts() {
		return nil
	}
	if msg.ExactMessage == nil {
		return nil
	}
	threadID, messageID, ok := teamsid.ParseMessageID(msg.ExactMessage.ID)
	if !ok {
		return errors.New("invalid message id")
	}
	return t.Client.MarkRead(ctx, threadID, messageID)
}

func (t *TeamsClient) HandleMatrixTyping(ctx context.Context, msg *bridgev2.MatrixTyping) error {
	if !t.IsLoggedIn() {
		return nil
	}
	return t.typingToTeams(ctx, msg)
}

// typingToTeams shows a Matrix user's typing in Teams and clears it when they stop.
func (t *TeamsClient) typingToTeams(ctx context.Context, msg *bridgev2.MatrixTyping) error {
	threadID := teamsid.ParsePortalID(msg.Portal.ID)
	if threadID == "" || !t.Main.Config.Presence.SendTyping() {
		return nil
	}
	return t.Client.SendTyping(ctx, threadID, msg.IsTyping)
}

func (t *TeamsClient) HandleMatrixRoomName(ctx context.Context, msg *bridgev2.MatrixRoomName) (bool, error) {
	threadID := teamsid.ParsePortalID(msg.Portal.ID)
	if !isGroupThread(threadID) || !t.Main.Config.MatrixToTeams.Renames() {
		return false, bridgev2.ErrRoomMetadataNotSupported
	}
	if err := t.Client.SetTopic(ctx, threadID, msg.Content.Name); err != nil {
		return false, err
	}
	// Stored as the Teams echo will render it, so the echo isn't a second rename.
	msg.Portal.Name = t.Main.Config.FormatChatName(&msteams.Chat{
		ID:    threadID,
		Type:  msteams.ChatTypeForID(threadID),
		Topic: msg.Content.Name,
	})
	msg.Portal.NameSet = true
	return true, nil
}

// The user's own leave isn't bridged: leaving a room to tidy the room list
// must not leave the Teams chat.
func (t *TeamsClient) HandleMatrixMembership(ctx context.Context, msg *bridgev2.MatrixMembershipChange) (*bridgev2.MatrixMembershipResult, error) {
	ghost, ok := msg.Target.(*bridgev2.Ghost)
	if !ok {
		return nil, nil
	}
	threadID := teamsid.ParsePortalID(msg.Portal.ID)
	if !isGroupThread(threadID) {
		return nil, bridgev2.ErrMembershipNotSupported
	}
	mri := teamsid.ParseUserID(ghost.ID)
	cfg := t.Main.Config.MatrixToTeams
	switch {
	case msg.Type == bridgev2.Invite && cfg.Invites():
		return nil, t.Client.AddMember(ctx, threadID, mri)
	case (msg.Type == bridgev2.Kick || msg.Type == bridgev2.RevokeInvite) && cfg.Kicks():
		return nil, t.Client.RemoveMember(ctx, threadID, mri)
	}
	return nil, bridgev2.ErrMembershipNotSupported
}

// matrixContentToTeams returns (body, contentType, mentions) for an outbound
// Matrix message. Ghost-MXID mentions are rewritten inline to <at> tags and
// also collected for properties.mentions so Teams sends a real notification.
func (t *TeamsClient) matrixContentToTeams(content *event.MessageEventContent) (body, contentType string, mentions []msteams.Mention) {
	if content == nil {
		return "", "text", nil
	}
	if content.Format == event.FormatHTML && content.FormattedBody != "" {
		converted, ms := t.matrixHTMLToTeams(content.FormattedBody)
		return converted, "html", ms
	}
	if content.Mentions != nil && len(content.Mentions.UserIDs) > 0 {
		for _, mxid := range content.Mentions.UserIDs {
			if mri, ok := t.mxidToMRI(mxid); ok {
				mentions = append(mentions, msteams.Mention{UserID: mri})
			}
		}
	}
	return content.Body, "text", mentions
}

func (t *TeamsClient) captionToTeams(content *event.MessageEventContent) (string, []msteams.Mention) {
	if content.GetCaption() == "" {
		return "", nil
	}
	body, contentType, mentions := t.matrixContentToTeams(content)
	if contentType == "text" {
		body = "<p>" + html.EscapeString(body) + "</p>"
	}
	return body, mentions
}

func (t *TeamsClient) matrixHTMLToTeams(in string) (string, []msteams.Mention) {
	out := msteams.MatrixToTeamsHTML(in)
	var mentions []msteams.Mention
	out = anchorPattern.ReplaceAllStringFunc(out, func(match string) string {
		sub := anchorPattern.FindStringSubmatch(match)
		if len(sub) != 3 {
			return match
		}
		pill, err := id.ParseMatrixURIOrMatrixToURL(html.UnescapeString(sub[1]))
		if err != nil || pill.UserID() == "" {
			return match
		}
		name := sub[2]
		mri, ok := t.mxidToMRI(pill.UserID())
		if !ok {
			return match
		}
		idx := len(mentions)
		mentions = append(mentions, msteams.Mention{UserID: mri, DisplayName: html.UnescapeString(name)})
		return fmt.Sprintf(
			`<span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="%d">%s</span>`,
			idx, name,
		)
	})
	return out, mentions
}

// failedSend makes a failed send show in the room with its reason, which
// bridgev2 only does for errors that ask for it.
func failedSend(err error) error {
	if err == nil {
		return nil
	}
	return bridgev2.WrapErrorInStatus(err).WithSendNotice(true).WithErrorAsMessage()
}

// importancePattern finds a leading !important or !urgent, which marks a
// message important in Teams as Matrix has no flag for it.
var importancePattern = regexp.MustCompile(`(?i)^((?:\s*<[^>]+>)*\s*)!(important|urgent)\b(?:\s|<br\s*/?>)*`)

// takeImportance strips the mark from the message and returns Teams' name for it.
func takeImportance(content *event.MessageEventContent) string {
	mark := importancePattern.FindStringSubmatch(content.Body)
	if mark == nil {
		return ""
	}
	content.Body = importancePattern.ReplaceAllString(content.Body, "$1")
	content.FormattedBody = importancePattern.ReplaceAllString(content.FormattedBody, "$1")
	if strings.EqualFold(mark[2], "urgent") {
		return "urgent"
	}
	return "high"
}

// isTeamsChannelThread reports whether a Teams conversation id refers to a
// team channel (supports threads) rather than a DM or group chat.
func isTeamsChannelThread(threadID string) bool {
	return strings.HasSuffix(threadID, "@thread.tacv2")
}

// teamsReplyBlockquote builds the <blockquote itemtype=".../Reply"> preamble
// that Teams clients recognise as an inline reply, and its properties.qtdMsgs
// entry. Display name falls back to the raw MRI when the ghost lookup misses.
func (t *TeamsClient) teamsReplyBlockquote(ctx context.Context, portal *bridgev2.Portal, parentTeamsID string, parentSender networkid.UserID) (string, *msteams.QuotedMessage) {
	mri := teamsid.ParseUserID(parentSender)
	name := mri
	if ghost, err := t.Main.br.GetGhostByID(ctx, parentSender); err == nil && ghost != nil {
		if ghost.Name != "" {
			name = ghost.Name
		}
	}
	quoted := &msteams.QuotedMessage{MessageID: parentTeamsID, Sender: mri}
	if ms, err := strconv.ParseInt(parentTeamsID, 10, 64); err == nil {
		quoted.Time = ms
	}
	return fmt.Sprintf(
		`<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid=%q><strong itemprop="mri" itemid=%q>%s</strong><span itemprop="time" itemid=%q></span><p itemprop="preview">%s</p></blockquote>`,
		parentTeamsID, mri, html.EscapeString(name), parentTeamsID, html.EscapeString(t.quotePreview(ctx, portal, parentTeamsID)),
	), quoted
}

// maxQuotePreview is how many characters of the quoted text Teams writes into a reply quote.
const maxQuotePreview = 200

// quotePreview is the quoted message's text as Teams previews it in a reply quote, read from its Matrix event:
// whitespace collapsed and cut to maxQuotePreview, a camera or a page for a picture or file without text, else empty.
func (t *TeamsClient) quotePreview(ctx context.Context, portal *bridgev2.Portal, teamsID string) string {
	quoted, err := t.Main.br.DB.Message.GetFirstPartByID(ctx, portal.Receiver, teamsid.MakeMessageID(teamsid.ParsePortalID(portal.ID), teamsID))
	if err != nil {
		zerolog.Ctx(ctx).Warn().Err(err).Msg("Failed to look up the quoted message for its preview")
		return ""
	}
	if quoted == nil || quoted.MXID == "" {
		return ""
	}
	evt, err := t.Main.br.Bot.GetEvent(ctx, portal.MXID, quoted.MXID)
	if err != nil {
		zerolog.Ctx(ctx).Debug().Err(err).Msg("Couldn't read the quoted message for its preview")
		return ""
	}
	content, ok := evt.Content.Parsed.(*event.MessageEventContent)
	if !ok {
		return ""
	}
	content.RemoveReplyFallback()
	text := content.Body
	switch content.MsgType {
	case event.MsgImage, event.MsgFile, event.MsgVideo, event.MsgAudio:
		text = content.GetCaption()
	}
	if runes := []rune(strings.Join(strings.Fields(text), " ")); len(runes) > 0 {
		return string(runes[:min(len(runes), maxQuotePreview)])
	}
	switch content.MsgType {
	case event.MsgImage:
		return "📷"
	case event.MsgFile:
		return "📄"
	}
	return ""
}

func (t *TeamsClient) mxidToMRI(mxid id.UserID) (string, bool) {
	nwid, ok := t.Main.br.Matrix.ParseGhostMXID(mxid)
	if !ok {
		return "", false
	}
	return teamsid.ParseUserID(nwid), true
}

// anchorPattern catches a text-only anchor and its href regardless of attribute
// order (Element puts class= before href=); mautrix's URI parser decides pills.
var anchorPattern = regexp.MustCompile(`(?is)<a\s+(?:[^>]*?\s)?href=["']([^"']*)["'][^>]*>([^<]*)</a>`)
