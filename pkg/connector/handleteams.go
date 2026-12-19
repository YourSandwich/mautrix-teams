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
	"bytes"
	"context"
	"fmt"
	"html"
	"image"
	_ "image/gif"
	_ "image/jpeg"
	_ "image/png"
	"net/url"
	"regexp"
	"strconv"
	"strings"
	"sync"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/bridgev2/simplevent"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/format"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func (t *TeamsClient) HandleTeamsEvent(ctx context.Context, ev msteams.Event) {
	log := zerolog.Ctx(ctx).With().Str("event_type", string(ev.Type)).Logger()
	switch ev.Type {
	case msteams.EventTypeNewMessage, msteams.EventTypeEditMessage:
		if ev.Message == nil {
			return
		}
		t.queueMessageEvent(ctx, ev, false)
	case msteams.EventTypeDeleteMessage:
		if ev.Message == nil {
			return
		}
		t.queueMessageEvent(ctx, ev, true)
	case msteams.EventTypeTyping:
		t.queueTypingEvent(ev)
	case msteams.EventTypeReaction:
		select {
		case t.reactions <- ev:
		default:
			log.Warn().Msg("Reaction queue full; dropping a reaction update")
		}
	case msteams.EventTypeCall:
		if ev.Message == nil {
			return
		}
		t.queueMessageEvent(ctx, ev, false)
		go t.refreshLiveMeeting(ctx, ev.Message.ThreadID)
		if callID := msteams.EndedCallID(ev.Message.Content); callID != "" {
			if _, ok := t.transcribed.LoadAndDelete(callID); ok {
				go t.postTranscript(ctx, ev.ThreadID, callID, ev.Message.ID)
			}
		}
	case msteams.EventTypeCallTranscript:
		if t.Main.Config.Calls.PostTranscripts() {
			t.transcribed.Store(ev.CallID, struct{}{})
		}
	case msteams.EventTypeChatUpdate:
		t.queueChatUpdate(ev)
	case msteams.EventTypePresence:
		if ev.Presence != nil {
			t.setGhostPresence(ctx, ev.Presence)
		}
	case msteams.EventTypeReadReceipt:
		log.Trace().Msg("Event not yet implemented")
	default:
		log.Debug().Msg("Ignoring unknown event type")
	}
}

const reactionQueueSize = 256

func (t *TeamsClient) reactionLoop(ctx context.Context, handle func(context.Context, msteams.Event)) {
	for {
		select {
		case <-ctx.Done():
			return
		case ev := <-t.reactions:
			handle(ctx, ev)
		}
	}
}

func (t *TeamsClient) queueReactionSync(_ context.Context, ev msteams.Event) {
	if sync := t.reactionSync(ev); sync != nil {
		t.Main.br.QueueRemoteEvent(t.UserLogin, sync)
	}
}

func (t *TeamsClient) reactionSync(ev msteams.Event) *simplevent.ReactionSync {
	if ev.Message == nil || ev.ThreadID == "" || ev.Message.ID == "" {
		return nil
	}
	targetID := teamsid.MakeMessageID(ev.ThreadID, ev.Message.ID)
	users := map[networkid.UserID]*bridgev2.ReactionSyncUser{}
	for _, r := range ev.Message.Reactions {
		if r.UserID == "" || r.Type == "" {
			continue
		}
		uid := teamsid.MakeUserID(r.UserID)
		entry, ok := users[uid]
		if !ok {
			entry = &bridgev2.ReactionSyncUser{}
			users[uid] = entry
		}
		entry.Reactions = append(entry.Reactions, &bridgev2.BackfillReaction{
			Timestamp: r.Time,
			Sender: bridgev2.EventSender{
				Sender:      uid,
				SenderLogin: teamsid.MakeUserLoginID(r.UserID),
				IsFromMe:    r.UserID == t.UserMRI,
			},
			EmojiID: networkid.EmojiID(r.Type),
			Emoji:   msteams.DecodeReactionKey(r.Type),
		})
	}
	return &simplevent.ReactionSync{
		EventMeta: simplevent.EventMeta{
			Type:      bridgev2.RemoteEventReactionSync,
			PortalKey: teamsid.MakePortalKey(ev.ThreadID, t.UserLogin.ID, t.splitPortals()),
		},
		TargetMessage: targetID,
		Reactions:     &bridgev2.ReactionSyncData{Users: users, HasAllUsers: true},
	}
}

func customEmojiPictureKey(objectID string) database.Key {
	return database.Key("custom_emoji_picture:" + objectID)
}

// customEmojiFetches lets one caller at a time fetch an emoji's picture and remembers the ids whose fetch failed, so
// messages do not each wait on a media service that just failed. The memory is dropped whole once it holds
// maxFailedCustomEmoji ids or is customEmojiFailureMemory old: no input grows it or keeps a picture away for longer.
type customEmojiFetches struct {
	lock        sync.Mutex
	inFlight    map[string]chan struct{}
	failed      map[string]bool
	failedSince time.Time
	now         func() time.Time // nil is time.Now
}

const (
	maxFailedCustomEmoji     = 1024
	customEmojiFailureMemory = 10 * time.Minute
)

func (f *customEmojiFetches) clock() time.Time {
	if f.now == nil {
		return time.Now()
	}
	return f.now()
}

func (f *customEmojiFetches) begin(objectID string) (fetch bool, wait <-chan struct{}) {
	f.lock.Lock()
	defer f.lock.Unlock()
	if f.failed[objectID] && f.clock().Sub(f.failedSince) < customEmojiFailureMemory {
		return false, nil
	}
	if done, ok := f.inFlight[objectID]; ok {
		return false, done
	}
	if f.inFlight == nil {
		f.inFlight = map[string]chan struct{}{}
	}
	f.inFlight[objectID] = make(chan struct{})
	return true, nil
}

func (f *customEmojiFetches) end(objectID string, failed bool) {
	f.lock.Lock()
	defer f.lock.Unlock()
	if failed {
		if now := f.clock(); f.failed == nil || len(f.failed) >= maxFailedCustomEmoji || now.Sub(f.failedSince) >= customEmojiFailureMemory {
			f.failed, f.failedSince = map[string]bool{}, now
		}
		f.failed[objectID] = true
	}
	if done, ok := f.inFlight[objectID]; ok {
		close(done)
		delete(f.inFlight, objectID)
	}
}

func (t *TeamsClient) customEmojiPicture(ctx context.Context, name, objectID, src string) id.ContentURIString {
	fetches := &t.Main.customEmoji
	for {
		fetch, wait := fetches.begin(objectID)
		switch {
		case fetch:
			picture, failed := t.fetchCustomEmojiPicture(ctx, name, objectID, src)
			fetches.end(objectID, failed)
			return picture
		case wait == nil:
			return ""
		}
		select {
		case <-wait:
		case <-ctx.Done():
			return ""
		}
	}
}

const customEmojiTimeout = 5 * time.Second

func (t *TeamsClient) fetchCustomEmojiPicture(ctx context.Context, name, objectID, src string) (picture id.ContentURIString, failed bool) {
	kv := t.Main.br.DB.KV
	if stored := id.ContentURIString(kv.Get(ctx, customEmojiPictureKey(objectID))); stored != "" {
		return stored, false
	}
	fetchCtx, cancel := context.WithTimeout(ctx, customEmojiTimeout)
	defer cancel()
	data, mimeType, err := t.Client.FetchCustomEmoji(fetchCtx, objectID, src)
	if err == nil {
		if picture, _, err = t.Main.br.Bot.UploadMedia(fetchCtx, "", data, name, mimeType); err != nil {
			err = fmt.Errorf("upload: %w", err)
		}
	}
	switch {
	case err == nil:
		kv.Set(ctx, customEmojiPictureKey(objectID), string(picture))
		return picture, false
	case ctx.Err() != nil:
		return "", false
	}
	zerolog.Ctx(ctx).Warn().Err(err).Str("emoji_key", name+";"+objectID).Msg("Showing an organisation's own emoji as its name")
	return "", true
}

// maxNewPicturesPerMessage caps the pictures one message fetches; the others show as their name until seen again.
const maxNewPicturesPerMessage = 8

// withCustomEmojiPictures shows each organisation's own emoji of a message as its picture, with ":name:" as its text
// alternative, or as ":name:" alone when the picture is not had; one message waits at most customEmojiTimeout.
func (t *TeamsClient) withCustomEmojiPictures(ctx context.Context, body string) string {
	ctx, cancel := context.WithTimeout(ctx, customEmojiTimeout)
	defer cancel()
	fetched := 0
	return msteams.ReplaceCustomEmojis(body, func(name, objectID, src string) string {
		shown := html.EscapeString(":" + name + ":")
		if !msteams.IsCustomEmojiID(objectID) {
			return shown
		}
		picture := id.ContentURIString(t.Main.br.DB.KV.Get(ctx, customEmojiPictureKey(objectID)))
		if picture == "" && fetched < maxNewPicturesPerMessage {
			fetched++
			picture = t.customEmojiPicture(ctx, name, objectID, src)
		}
		if picture == "" {
			return shown
		}
		return `<img data-mx-emoticon src="` + html.EscapeString(string(picture)) + `" alt="` + shown + `" title="` + shown + `" height="32">`
	})
}

func (t *TeamsClient) queueChatUpdate(ev msteams.Event) {
	upd := ev.ChatUpdate
	if upd == nil || ev.ThreadID == "" {
		return
	}
	portalKey := teamsid.MakePortalKey(ev.ThreadID, t.UserLogin.ID, t.splitPortals())
	change := &bridgev2.ChatInfoChange{}
	cfg := t.Main.Config.TeamsToMatrix
	joined, left := upd.Joined, upd.Left
	if !cfg.Invites() {
		joined = nil
	}
	if !cfg.Kicks() {
		left = nil
	}
	switch {
	case upd.Picture && cfg.Pictures():
		t.Main.br.QueueRemoteEvent(t.UserLogin, &simplevent.ChatResync{
			EventMeta: simplevent.EventMeta{Type: bridgev2.RemoteEventChatResync, PortalKey: portalKey},
			GetChatInfoFunc: func(ctx context.Context, portal *bridgev2.Portal) (*bridgev2.ChatInfo, error) {
				info, err := t.GetChatInfo(ctx, portal)
				// Removed here only, so plain syncs leave avatars Teams never set alone.
				if err == nil && info.Avatar == nil {
					info.Avatar = &bridgev2.Avatar{Remove: true}
				}
				return info, err
			},
		})
	case upd.Pins && cfg.Pins():
		// Queued behind the chat's earlier events, so a message pinned right
		// after it was sent is bridged by then.
		t.Main.br.QueueRemoteEvent(t.UserLogin, &simplevent.ChatResync{
			EventMeta: simplevent.EventMeta{
				Type:      bridgev2.RemoteEventChatResync,
				PortalKey: portalKey,
				PostHandleFunc: func(ctx context.Context, portal *bridgev2.Portal) {
					chat, err := t.Client.GetChat(ctx, ev.ThreadID)
					if err != nil {
						zerolog.Ctx(ctx).Err(err).Msg("Failed to read the chat's pins")
						return
					}
					t.syncPins(ctx, portal, chat.Pinned)
				},
			},
		})
	case upd.Topic == nil || !cfg.Renames():
	case *upd.Topic == "":
		// A cleared topic falls back to a name built from the roster, which
		// needs a fresh fetch of the chat.
		t.Main.br.QueueRemoteEvent(t.UserLogin, &simplevent.ChatResync{
			EventMeta:       simplevent.EventMeta{Type: bridgev2.RemoteEventChatResync, PortalKey: portalKey},
			GetChatInfoFunc: t.GetChatInfo,
		})
	default:
		name := t.Main.Config.FormatChatName(&msteams.Chat{
			ID:    ev.ThreadID,
			Type:  msteams.ChatTypeForID(ev.ThreadID),
			Topic: *upd.Topic,
		})
		change.ChatInfo = &bridgev2.ChatInfo{Name: &name}
	}
	if change.ChatInfo == nil && len(joined)+len(left) == 0 {
		return
	}
	if len(joined)+len(left) > 0 {
		members := make(bridgev2.ChatMemberMap, len(joined)+len(left))
		for _, mri := range joined {
			members.Set(t.chatMember(mri, event.MembershipJoin))
		}
		for _, mri := range left {
			members.Set(t.chatMember(mri, event.MembershipLeave))
		}
		change.MemberChanges = &bridgev2.ChatMemberList{MemberMap: members}
	}
	var sender bridgev2.EventSender
	if upd.Initiator != "" {
		sender = bridgev2.EventSender{
			Sender:   teamsid.MakeUserID(upd.Initiator),
			IsFromMe: upd.Initiator == t.UserMRI,
		}
	}
	t.Main.br.QueueRemoteEvent(t.UserLogin, &simplevent.ChatInfoChange{
		EventMeta: simplevent.EventMeta{
			Type:      bridgev2.RemoteEventChatInfoChange,
			PortalKey: portalKey,
			Sender:    sender,
			Timestamp: ev.Timestamp,
		},
		ChatInfoChange: change,
	})
}

func (t *TeamsClient) chatMember(mri string, membership event.Membership) bridgev2.ChatMember {
	uid := teamsid.MakeUserID(mri)
	return bridgev2.ChatMember{
		EventSender: bridgev2.EventSender{Sender: uid, IsFromMe: mri == t.UserMRI},
		Membership:  membership,
	}
}

// Ghosts the directory can't name start out named after their id, and bridgev2
// never asks again once a name is set; messages carry the real display name.
func (t *TeamsClient) renameFallbackGhost(ctx context.Context, mri string) {
	name := t.Client.CachedDisplayName(mri)
	if name == "" {
		return
	}
	ghost, err := t.Main.br.GetExistingGhostByID(ctx, teamsid.MakeUserID(mri))
	if err != nil || ghost == nil || ghost.Name != stripMRIPrefix(mri) {
		return
	}
	ghost.UpdateInfo(ctx, &bridgev2.UserInfo{Name: &name})
}

func (t *TeamsClient) convertSharedFiles(
	ctx context.Context,
	intent bridgev2.MatrixAPI,
	files []msteams.SharedFile,
) []*bridgev2.ConvertedMessagePart {
	if len(files) == 0 {
		return nil
	}
	log := zerolog.Ctx(ctx)
	out := make([]*bridgev2.ConvertedMessagePart, 0, len(files))
	for _, f := range files {
		if f.Name == "" {
			continue
		}
		data, ctype, err := t.Client.FetchSharedFile(ctx, f)
		if err != nil {
			log.Warn().Err(err).Msg("SharePoint download failed; falling back to link")
			log.Debug().Str("name", f.Name).Msg("The shared file that failed")
			out = append(out, sharedFileLinkPart(f))
			continue
		}
		if ctype == "" {
			ctype = "application/octet-stream"
		}
		msgType := event.MsgFile
		info := &event.FileInfo{MimeType: ctype, Size: len(data)}
		switch {
		case strings.HasPrefix(ctype, "image/"):
			msgType = event.MsgImage
			if cfg, _, err := image.DecodeConfig(bytes.NewReader(data)); err == nil {
				info.Width, info.Height = cfg.Width, cfg.Height
			}
		case strings.HasPrefix(ctype, "video/"):
			msgType = event.MsgVideo
		case strings.HasPrefix(ctype, "audio/"):
			msgType = event.MsgAudio
		}
		filename := ensureFileExt(f.Name, ctype, msgType)
		mxc, _, err := intent.UploadMedia(ctx, "", data, filename, ctype)
		if err != nil {
			log.Warn().Err(err).Msg("Matrix media upload failed; falling back to link")
			log.Debug().Str("name", filename).Msg("The shared file that failed")
			out = append(out, sharedFileLinkPart(f))
			continue
		}
		out = append(out, &bridgev2.ConvertedMessagePart{
			Type: event.EventMessage,
			Content: &event.MessageEventContent{
				MsgType: msgType,
				Body:    filename,
				URL:     mxc,
				Info:    info,
			},
		})
	}
	return out
}

func sharedFileLinkPart(f msteams.SharedFile) *bridgev2.ConvertedMessagePart {
	link := f.ShareURL
	if link == "" {
		link = f.FileURL
	}
	plain := "📎 " + f.Name
	htmlBody := "📎 " + html.EscapeString(f.Name)
	switch {
	case webLink(link):
		plain += " - " + link
		htmlBody = `📎 <a href="` + html.EscapeString(link) + `">` + html.EscapeString(f.Name) + `</a>`
	case link != "":
		plain += " - " + link
		htmlBody += " - " + html.EscapeString(link)
	}
	return &bridgev2.ConvertedMessagePart{
		Type: event.EventMessage,
		Content: &event.MessageEventContent{
			MsgType:       event.MsgNotice,
			Body:          plain,
			Format:        event.FormatHTML,
			FormattedBody: htmlBody,
		},
	}
}

// webLink reports whether a link from a Teams message may become a Matrix link: http or https with a host.
func webLink(raw string) bool {
	u, err := url.Parse(raw)
	return err == nil && (u.Scheme == "https" || u.Scheme == "http") && u.Host != ""
}

func isCallMessageType(t string) bool {
	switch t {
	case "Event/Call",
		"RichText/Media_Call",
		"ThreadActivity/CallStarted",
		"ThreadActivity/CallEnded",
		"ThreadActivity/CallRecordingFinished":
		return true
	}
	return false
}

const (
	callStartedVerb = "Call started"
	callEndedVerb   = "Call ended"
)

func callNoticeVerb(msg *msteams.Message) string {
	switch msg.MessageType {
	case "ThreadActivity/CallEnded":
		return callEndedVerb
	case "ThreadActivity/CallRecordingFinished":
		return "Call recording finished"
	case "Event/Call", "RichText/Media_Call":
		// Event/Call is emitted for both start and end; the end payload carries <ended/>.
		if strings.Contains(msg.Content, "<ended/>") || strings.Contains(msg.Content, "callEnded") {
			return callEndedVerb
		}
	}
	return callStartedVerb
}

// formatCallNotice words a call message, naming starter after its verb when it isn't "".
func formatCallNotice(msg *msteams.Message, starter string) (string, string) {
	verb := callNoticeVerb(msg)
	if starter != "" {
		verb += " by " + starter
	}
	join := callJoinURL(msg.Content)
	if join != "" {
		return fmt.Sprintf("📞 %s - join: %s", verb, join),
			`📞 ` + html.EscapeString(verb) + ` - <a href="` + html.EscapeString(join) + `">Join in Teams</a>`
	}
	return "📞 " + verb, ""
}

func (t *TeamsClient) callNotice(plain, htmlBody string) *bridgev2.ConvertedMessage {
	content := &event.MessageEventContent{MsgType: event.MsgNotice, Body: plain}
	if htmlBody != "" && htmlBody != plain {
		content.Format = event.FormatHTML
		content.FormattedBody = htmlBody
	}
	content.Mentions = &event.Mentions{UserIDs: []id.UserID{t.UserLogin.UserMXID}}
	return &bridgev2.ConvertedMessage{Parts: []*bridgev2.ConvertedMessagePart{{
		Type:    event.EventMessage,
		Content: content,
	}}}
}

func formatCallLogNotice(cl *msteams.CallLog) (string, string) {
	outgoing := strings.EqualFold(cl.Direction, "outgoing")
	otherName, otherMRI := cl.OriginatorName, cl.OriginatorMRI
	if outgoing {
		otherName, otherMRI = cl.TargetName, cl.TargetMRI
	}
	if otherName == "" {
		otherName = stripMRIPrefix(otherMRI)
	}
	icon, verb, prep := callVerb(cl.State, outgoing)
	detail := ""
	if d := callDuration(cl); d != "" {
		detail = " · " + d
	}
	plain := fmt.Sprintf("%s %s %s %s%s", icon, verb, prep, otherName, detail)
	htmlBody := fmt.Sprintf("%s <b>%s</b> %s %s%s", icon, verb, prep, html.EscapeString(otherName), detail)
	return plain, htmlBody
}

// callVerb words a call log entry from the user's side: a call they placed
// that went unanswered is no missed call of theirs.
func callVerb(state string, outgoing bool) (icon, verb, prep string) {
	switch state = strings.ToLower(state); {
	case state == "ringing":
		return "📲", "Incoming call", "from"
	case state == "missed" && outgoing:
		return "📵", "No answer", "from"
	case state == "missed":
		return "📵", "Missed call", "from"
	case state == "declined" && outgoing:
		return "🚫", "Call declined", "by"
	case state == "declined":
		return "🚫", "Declined call", "from"
	case state == "cancelled", state == "canceled":
		return "✖️", "Cancelled call", "to"
	}
	if outgoing {
		return "📞", "Outgoing call", "to"
	}
	return "📲", "Incoming call", "from"
}

func callDuration(cl *msteams.CallLog) string {
	if cl.ConnectTime.IsZero() || cl.EndTime.IsZero() || !cl.EndTime.After(cl.ConnectTime) {
		return ""
	}
	d := cl.EndTime.Sub(cl.ConnectTime).Round(time.Second)
	switch {
	case d < time.Minute:
		return fmt.Sprintf("%ds", int(d.Seconds()))
	case d < time.Hour:
		return fmt.Sprintf("%dm %ds", int(d.Minutes()), int(d.Seconds())%60)
	default:
		return fmt.Sprintf("%dh %dm", int(d.Hours()), int(d.Minutes())%60)
	}
}

func stripMRIPrefix(mri string) string {
	if id, ok := strings.CutPrefix(mri, "8:orgid:"); ok {
		return id
	}
	if _, id, ok := strings.Cut(mri, ":"); ok {
		return id
	}
	return mri
}

var (
	teamsJoinURLPattern    = regexp.MustCompile(`https?://teams\.microsoft\.com/[^"'<>\s]+`)
	mentionSpanPairPattern = regexp.MustCompile(`(?is)(<span[^>]*itemtype=["']http://schema\.skype\.com/Mention["'][^>]*itemid=["']([0-9]+)["'][^>]*>)([^<]*)</span>((?:\s|&nbsp;|&#160;)+)(<span[^>]*itemtype=["']http://schema\.skype\.com/Mention["'][^>]*itemid=["']([0-9]+)["'][^>]*>)([^<]*)</span>`)
)

// callJoinURL is the call's Teams join link, unescaped from the message's HTML once; each body escapes it as it needs.
func callJoinURL(content string) string {
	return html.UnescapeString(teamsJoinURLPattern.FindString(content))
}

func (t *TeamsClient) queueTypingEvent(ev msteams.Event) {
	if ev.ThreadID == "" || ev.TypingFrom == "" || ev.TypingFrom == t.UserMRI {
		return
	}
	sender := bridgev2.EventSender{
		Sender:      teamsid.MakeUserID(ev.TypingFrom),
		SenderLogin: teamsid.MakeUserLoginID(ev.TypingFrom),
	}
	timeout := 15 * time.Second
	if ev.TypingStop {
		timeout = 0
	}
	t.Main.br.QueueRemoteEvent(t.UserLogin, &simplevent.Typing{
		EventMeta: simplevent.EventMeta{
			Type:      bridgev2.RemoteEventTyping,
			PortalKey: teamsid.MakePortalKey(ev.ThreadID, t.UserLogin.ID, t.splitPortals()),
			Sender:    sender,
			// Members who haven't posted since the portal was created have no
			// ghost in the room, and Matrix rejects typing from non-members.
			PreHandleFunc: func(ctx context.Context, portal *bridgev2.Portal) {
				if portal.MXID == "" {
					return
				}
				intent, ok := portal.GetIntentFor(ctx, sender, t.UserLogin, bridgev2.RemoteEventTyping)
				if !ok {
					return
				}
				if err := intent.EnsureJoined(ctx, portal.MXID); err != nil {
					zerolog.Ctx(ctx).Warn().Err(err).Msg("Failed to join typing ghost to portal")
				}
			},
		},
		Timeout: timeout,
	})
}

func (t *TeamsClient) queueMessageEvent(ctx context.Context, ev msteams.Event, isDelete bool) {
	t.Main.br.QueueRemoteEvent(t.UserLogin, t.messageEvent(ev, isDelete))
}

func (t *TeamsClient) messageEvent(ev msteams.Event, isDelete bool) *simplevent.Message[*msteams.Message] {
	msg := ev.Message
	evType := bridgev2.RemoteEventMessage
	switch {
	case isDelete && t.Main.Config.MarkDeletedAsEdit:
		evType = bridgev2.RemoteEventEdit
		msg.Content = "(deleted)"
		msg.ContentType = "text"
		msg.Mentions = nil
	case isDelete:
		evType = bridgev2.RemoteEventMessageRemove
	case ev.Type == msteams.EventTypeEditMessage:
		evType = bridgev2.RemoteEventEdit
	}
	portalKey := teamsid.MakePortalKey(msg.ThreadID, t.UserLogin.ID, t.splitPortals())
	messageID := teamsid.MakeMessageID(msg.ThreadID, msg.ID)
	// Teams keeps message id stable across edits (sequenceId bumps instead),
	// so the new event's ID doubles as the target ID for edit/delete lookup.
	var targetID networkid.MessageID
	if evType == bridgev2.RemoteEventEdit || evType == bridgev2.RemoteEventMessageRemove {
		targetID = messageID
	}
	return &simplevent.Message[*msteams.Message]{
		EventMeta: simplevent.EventMeta{
			Type:         evType,
			PortalKey:    portalKey,
			CreatePortal: true,
			Timestamp:    msg.Created,
			Sender: bridgev2.EventSender{
				IsFromMe:    msg.From == t.UserMRI,
				SenderLogin: teamsid.MakeUserLoginID(msg.From),
				Sender:      teamsid.MakeUserID(msg.From),
			},
			LogContext: func(c zerolog.Context) zerolog.Context {
				return c.Str("teams_thread", msg.ThreadID).Str("teams_message", msg.ID)
			},
			PreHandleFunc: func(ctx context.Context, portal *bridgev2.Portal) {
				t.renameFallbackGhost(ctx, msg.From)
			},
		},
		Data:               msg,
		ID:                 messageID,
		TargetMessage:      targetID,
		ConvertMessageFunc: t.convertLiveMessage,
		ConvertEditFunc:    t.convertIncomingEdit,
	}
}

// convertLiveMessage converts a message as it arrives, when the room's live call
// state is that of the call a call notice reports; backfill converts without it.
func (t *TeamsClient) convertLiveMessage(
	ctx context.Context,
	portal *bridgev2.Portal,
	intent bridgev2.MatrixAPI,
	data *msteams.Message,
) (*bridgev2.ConvertedMessage, error) {
	if data.CallLog != nil || !isCallMessageType(data.MessageType) {
		return t.convertIncomingMessage(ctx, portal, intent, data)
	}
	starter := t.callStarterName(ctx, portal.MXID, callNoticeVerb(data))
	return t.callNotice(formatCallNotice(data, starter)), nil
}

func (t *TeamsClient) convertIncomingEdit(
	ctx context.Context,
	portal *bridgev2.Portal,
	intent bridgev2.MatrixAPI,
	existing []*database.Message,
	data *msteams.Message,
) (*bridgev2.ConvertedEdit, error) {
	converted, err := t.convertLiveMessage(ctx, portal, intent, data)
	if err != nil {
		return nil, err
	}
	// Match re-converted parts to stored parts by PartID so a multi-part message
	// (e.g. attachment + caption) updates every part, not just the first, and
	// never writes one part's content onto another part's row.
	byPart := make(map[networkid.PartID]*bridgev2.ConvertedMessagePart, len(converted.Parts))
	for _, p := range converted.Parts {
		byPart[p.ID] = p
	}
	out := &bridgev2.ConvertedEdit{}
	for _, ex := range existing {
		p, ok := byPart[ex.PartID]
		if !ok {
			out.DeletedParts = append(out.DeletedParts, ex)
			continue
		}
		delete(byPart, ex.PartID)
		// An edit made in Teams replaces what a Matrix edit must send again.
		if data.From == t.UserMRI {
			ex.Metadata = &MessageMetadata{}
			if meta, ok := p.DBMetadata.(*MessageMetadata); ok {
				ex.Metadata = meta
			}
		}
		out.ModifiedParts = append(out.ModifiedParts, &bridgev2.ConvertedEditPart{
			Part:    ex,
			Type:    p.Type,
			Content: p.Content,
		})
	}
	var added []*bridgev2.ConvertedMessagePart
	for _, p := range converted.Parts {
		if _, ok := byPart[p.ID]; ok {
			added = append(added, p)
			delete(byPart, p.ID)
		}
	}
	if len(added) > 0 {
		out.AddedParts = &bridgev2.ConvertedMessage{Parts: added}
	}
	return out, nil
}

func (t *TeamsClient) convertIncomingMessage(
	ctx context.Context,
	portal *bridgev2.Portal,
	intent bridgev2.MatrixAPI,
	data *msteams.Message,
) (*bridgev2.ConvertedMessage, error) {
	if data.CallLog != nil {
		return t.callNotice(formatCallLogNotice(data.CallLog)), nil
	}
	if isCallMessageType(data.MessageType) {
		return t.callNotice(formatCallNotice(data, "")), nil
	}
	content := data.Content
	if data.MessageType == "Text" {
		// A plain message is text, not markup: its "<" and "&" stay characters and its newlines line breaks.
		content = htmlParagraph(html.EscapeString(content))
	}
	content = t.withCustomEmojiPictures(ctx, msteams.ReplaceInlineEmojis(content))
	replyParent := msteams.ExtractReplyParent(content)
	// Cards arrive under several message types, so the content decides, not data.MessageType.
	if plain, cardHTML, ok := swiftCards(content); ok {
		if part := textPart(plain, cardHTML); part != nil {
			parts := []*bridgev2.ConvertedMessagePart{part}
			t.keepEditRecord(ctx, data, parts)
			return inThread(&bridgev2.ConvertedMessage{Parts: parts}, data, replyParent), nil
		}
	}
	parts := t.convertAttachments(ctx, intent, content)
	parts = append(parts, t.convertSharedFiles(ctx, intent, data.SharedFiles)...)

	body := msteams.StripReplyBlockquote(content)
	body = msteams.StripAMSAttachments(body)
	plain, html, mentioned := t.renderTeamsHTML(ctx, data.ThreadID, body, data.Mentions)
	if cardPlain, cardHTML, ok := propertyCards(data.Properties["cards"]); ok {
		plain, html = withCards(plain, html, cardPlain, cardHTML)
	}
	if part := textPart(markImportance(plain, html, data.Properties)); part != nil {
		if len(mentioned) > 0 {
			part.Content.Mentions = &event.Mentions{UserIDs: mentioned}
		}
		parts = append(parts, part)
	}
	if len(parts) == 0 {
		return nil, bridgev2.ErrIgnoringRemoteEvent
	}
	t.keepEditRecord(ctx, data, parts)
	// Multi-part messages need distinct PartIDs so the message/part_id UNIQUE
	// constraint in bridgev2's DB doesn't collide on insert.
	if len(parts) > 1 {
		for i, p := range parts {
			p.ID = networkid.PartID(strconv.Itoa(i))
		}
	}
	return inThread(&bridgev2.ConvertedMessage{Parts: parts}, data, replyParent), nil
}

// textPart is a message's text as a Matrix part, none when the text is blank: an emoji-only message has the alt
// texts of its pictures as its text, a card the line naming it, so no message goes out empty.
func textPart(plain, htmlBody string) *bridgev2.ConvertedMessagePart {
	if strings.TrimSpace(plain) == "" {
		return nil
	}
	content := &event.MessageEventContent{MsgType: event.MsgText, Body: plain}
	if htmlBody != "" && htmlBody != plain {
		content.Format = event.FormatHTML
		content.FormattedBody = htmlBody
	}
	return &bridgev2.ConvertedMessagePart{Type: event.EventMessage, Content: content}
}

// withCards puts a message's cards after its text; a text with no HTML form of its own is escaped for the HTML one.
// swiftCards renders a message's SWIFT cards, or the line naming a card when it carries one the bridge cannot read;
// "<swift" is the edit path's rule for a message that carries one (receivedEditRecord).
func swiftCards(content string) (plain, htmlOut string, ok bool) {
	if plain, htmlOut, ok = msteams.RenderSwiftCards(content); ok || !strings.Contains(strings.ToLower(content), "<swift") {
		return plain, htmlOut, ok
	}
	plain, htmlOut = msteams.UnreadableCard()
	return plain, htmlOut, true
}

// propertyCards renders properties.cards, or the line naming a card when they hold one the bridge cannot read.
func propertyCards(cards any) (plain, htmlOut string, ok bool) {
	if plain, htmlOut, ok = msteams.RenderPropertyCards(cards); ok || !carriesCards(cards) {
		return plain, htmlOut, ok
	}
	plain, htmlOut = msteams.UnreadableCard()
	return plain, htmlOut, true
}

func withCards(plain, htmlBody, cardPlain, cardHTML string) (string, string) {
	if strings.TrimSpace(plain) == "" {
		return cardPlain, cardHTML
	}
	if htmlBody == "" || htmlBody == plain {
		htmlBody = htmlParagraph(html.EscapeString(plain))
	}
	return plain + "\n\n" + cardPlain, htmlBody + cardHTML
}

// inThread places a converted message in its channel thread and under the message it quotes.
func inThread(out *bridgev2.ConvertedMessage, data *msteams.Message, replyParent string) *bridgev2.ConvertedMessage {
	if data.ParentID != "" {
		rootID := teamsid.MakeMessageID(data.ThreadID, data.ParentID)
		out.ThreadRoot = &rootID
	}
	if replyParent != "" {
		replyID := teamsid.MakeMessageID(data.ThreadID, replyParent)
		out.ReplyTo = &networkid.MessageOptionalPartID{MessageID: replyID}
	}
	return out
}

// renderTeamsHTML converts Teams HTML to (plain, html, mentioned MXIDs).
// Teams uses two mention encodings: legacy <at id="MRI">Name</at> and the
// newer <span itemtype=".../Mention" itemid="N"> paired with the MRI in
// properties.mentions (index N).
func (t *TeamsClient) renderTeamsHTML(ctx context.Context, threadID, body string, propsMentions []msteams.Mention) (plain, htmlOut string, mentioned []id.UserID) {
	if body == "" {
		return "", "", nil
	}
	seen := map[id.UserID]struct{}{}
	appendMention := func(mxid id.UserID) {
		if _, ok := seen[mxid]; ok {
			return
		}
		seen[mxid] = struct{}{}
		mentioned = append(mentioned, mxid)
	}
	resolve := func(mri string) (id.UserID, bool) {
		if mri == "" {
			return "", false
		}
		ghost, err := t.Main.br.GetGhostByID(ctx, teamsid.MakeUserID(mri))
		if err != nil || ghost == nil || ghost.Intent == nil {
			return "", false
		}
		return ghost.Intent.GetMXID(), true
	}
	renderMention := func(mri, name string) string {
		display := html.UnescapeString(name)
		if display == "" {
			display = mri
		}
		switch user, conversation := mentionTarget(mri, threadID); {
		case conversation != "":
			return t.conversationLink(ctx, conversation, display)
		case user == "":
			return "<strong>@" + html.EscapeString(strings.TrimPrefix(display, "@")) + "</strong>"
		}
		if mxid, ok := resolve(mri); ok {
			appendMention(mxid)
			return fmt.Sprintf(`<a href="https://matrix.to/#/%s">%s</a>`, mxid, html.EscapeString(display))
		}
		if !strings.HasPrefix(display, "@") {
			display = "@" + display
		}
		return `<strong>` + html.EscapeString(display) + `</strong>`
	}
	htmlOut = msteams.RewriteTeamsMentions(body, renderMention)
	htmlOut = collapseConsecutiveSameUserSpans(htmlOut, propsMentions)
	htmlOut = msteams.RewriteTeamsSpanMentions(htmlOut, func(itemID, name string) string {
		idx, err := strconv.Atoi(itemID)
		if err != nil || idx < 0 || idx >= len(propsMentions) {
			// Unknown index: keep a bold @name marker rather than dropping the
			// span; an empty name degrades to a bare "@", same as renderMention.
			return "<strong>@" + html.EscapeString(name) + "</strong>"
		}
		return renderMention(propsMentions[idx].UserID, name)
	})
	htmlOut = msteams.StripCodeBlockPlaceholders(htmlOut)
	htmlOut = msteams.FixPreBlocks(htmlOut)
	htmlOut = msteams.TeamsFormattingToMatrix(htmlOut)
	if plain, _ = format.HTMLToMarkdownFull(plainBodyParser, htmlOut); plain == "" {
		// The parser reads nothing of HTML nested deeper than 512 elements; such a body keeps its flat text.
		plain, _ = msteams.HTMLToMatrix(htmlOut)
	}
	return
}

// plainBodyParser writes a received message's plain body from the Matrix HTML the bridge made of it: people by name,
// a web link with its address, an organisation emoji by its name, and no other address or picture.
var plainBodyParser = &format.HTMLParser{
	TabsToSpaces:   4,
	Newline:        "\n",
	HorizontalLine: "---",
	PillConverter:  format.DefaultPillConverter,
	LinkConverter: func(text, href string, _ format.Context) string {
		if !webLink(href) || text == href || text == strings.TrimPrefix(strings.TrimPrefix(href, "https://"), "http://") {
			return text
		}
		return text + " (" + href + ")"
	},
	ImageConverter: func(_, alt, _, _, _ string, isEmoji bool) string {
		if isEmoji {
			return alt
		}
		return ""
	},
}

// importanceLabels show a message a Teams user marked important or urgent,
// which Matrix has no flag for.
var importanceLabels = map[string]string{"high": "❗ Important", "urgent": "🔔 Urgent"}

func markImportance(plain, htmlBody string, props map[string]any) (string, string) {
	importance, _ := props["importance"].(string)
	label := importanceLabels[importance]
	if label == "" || strings.TrimSpace(plain) == "" {
		return plain, htmlBody
	}
	return label + "\n" + plain, "<p><strong>" + label + "</strong></p>" + htmlBody
}

// mentionTarget sorts out what a Teams mention names: a user, another channel,
// team or chat by its thread, or, for tags and the chat's own everyone
// mention, nothing to link.
func mentionTarget(mri, threadID string) (user, conversation string) {
	conversation, _, _ = strings.Cut(mri, ";")
	switch {
	case strings.HasPrefix(conversation, "19:") && conversation != threadID:
		return "", conversation
	case strings.HasPrefix(mri, "8:") || strings.HasPrefix(mri, "28:"):
		return mri, ""
	}
	return "", ""
}

// conversationLink links a Teams channel, team or chat to its room, or names it
// when it isn't bridged.
func (t *TeamsClient) conversationLink(ctx context.Context, threadID, name string) string {
	portal, err := t.Main.br.GetExistingPortalByKey(ctx, teamsid.MakePortalKey(threadID, t.UserLogin.ID, t.splitPortals()))
	if err != nil || portal == nil || portal.MXID == "" {
		return "#" + html.EscapeString(strings.TrimPrefix(name, "#"))
	}
	return fmt.Sprintf(`<a href="%s">%s</a>`, portal.MXID.URI().MatrixToURL(), html.EscapeString(name))
}

// ensureFileExt appends a mimetype-derived extension; Element falls back to a
// generic file bubble when the filename has none, even on m.image/m.audio.
func ensureFileExt(name, mimeType string, msgType event.MessageType) string {
	if name == "" {
		switch msgType {
		case event.MsgImage:
			name = "image"
		case event.MsgAudio:
			name = "audio"
		case event.MsgVideo:
			name = "video"
		default:
			name = "file"
		}
	}
	if strings.Contains(name, ".") {
		return name
	}
	ext := extForMime(mimeType)
	if ext == "" {
		return name
	}
	return name + ext
}

func extForMime(mimeType string) string {
	switch strings.ToLower(strings.TrimSpace(strings.SplitN(mimeType, ";", 2)[0])) {
	case "image/gif":
		return ".gif"
	case "image/jpeg":
		return ".jpg"
	case "image/png":
		return ".png"
	case "image/webp":
		return ".webp"
	case "audio/ogg":
		return ".ogg"
	case "audio/mpeg":
		return ".mp3"
	case "audio/mp4", "audio/m4a":
		return ".m4a"
	case "audio/aac":
		return ".aac"
	case "audio/wav", "audio/x-wav":
		return ".wav"
	case "video/mp4":
		return ".mp4"
	case "video/webm":
		return ".webm"
	}
	return ""
}

// collapseConsecutiveSameUserSpans merges adjacent mention spans resolving
// to the same MRI. Teams emits one span per name-part ("Firstname," /
// "Middle" / "Lastname"), which otherwise renders as separate mentions.
func collapseConsecutiveSameUserSpans(body string, props []msteams.Mention) string {
	if body == "" || len(props) == 0 {
		return body
	}
	for {
		next := mentionSpanPairPattern.ReplaceAllStringFunc(body, func(match string) string {
			sub := mentionSpanPairPattern.FindStringSubmatch(match)
			if len(sub) != 8 {
				return match
			}
			openA, idxA, textA, gap, idxB, textB := sub[1], sub[2], sub[3], sub[4], sub[6], sub[7]
			a, errA := strconv.Atoi(idxA)
			b, errB := strconv.Atoi(idxB)
			if errA != nil || errB != nil || a < 0 || b < 0 || a >= len(props) || b >= len(props) {
				return match
			}
			if props[a].UserID == "" || props[a].UserID != props[b].UserID {
				return match
			}
			return openA + textA + gap + textB + "</span>"
		})
		if next == body {
			return body
		}
		body = next
	}
}

// fetchAttachmentPreferOriginal falls back to att.URL when att.OriginalURL is unset or fails.
func (t *TeamsClient) fetchAttachmentPreferOriginal(
	ctx context.Context,
	att msteams.AMSAttachment,
) ([]byte, string, error) {
	log := zerolog.Ctx(ctx)
	if att.OriginalURL != "" {
		data, ctype, err := t.Client.FetchAttachment(ctx, att.OriginalURL)
		if err == nil {
			log.Debug().Int("size", len(data)).Msg("Fetched full-size view of inline Teams image")
			return data, ctype, nil
		}
		log.Debug().Err(err).Msg("Full-size view of inline Teams image unavailable, using its src")
	}
	return t.Client.FetchAttachment(ctx, att.URL)
}

func (t *TeamsClient) convertAttachments(
	ctx context.Context,
	intent bridgev2.MatrixAPI,
	body string,
) []*bridgev2.ConvertedMessagePart {
	atts := msteams.ExtractAMSAttachments(body)
	if len(atts) == 0 {
		return nil
	}
	log := zerolog.Ctx(ctx)
	out := make([]*bridgev2.ConvertedMessagePart, 0, len(atts))
	for _, att := range atts {
		data, ctype, err := t.fetchAttachmentPreferOriginal(ctx, att)
		if err != nil {
			log.Warn().Err(err).Msg("Failed to fetch Teams attachment")
			log.Debug().Str("url", att.URL).Msg("The Teams attachment that failed")
			out = append(out, &bridgev2.ConvertedMessagePart{
				Type: event.EventMessage,
				Content: &event.MessageEventContent{
					MsgType: event.MsgNotice,
					Body:    fmt.Sprintf("[attachment %s could not be downloaded]", att.AltText),
				},
			})
			continue
		}
		if ctype == "" {
			ctype = "application/octet-stream"
		}
		msgType := event.MsgFile
		info := &event.FileInfo{MimeType: ctype, Size: len(data)}
		switch {
		case att.IsImage || strings.HasPrefix(ctype, "image/"):
			msgType = event.MsgImage
			if cfg, _, err := image.DecodeConfig(bytes.NewReader(data)); err == nil {
				info.Width, info.Height = cfg.Width, cfg.Height
			}
		case att.IsVideo || strings.HasPrefix(ctype, "video/"):
			msgType = event.MsgVideo
			info.Width = att.Width
			info.Height = att.Height
			info.Duration = int(att.Duration.Milliseconds())
		case strings.HasPrefix(ctype, "audio/") || strings.EqualFold(att.AltText, "voice message"):
			msgType = event.MsgAudio
		}
		filename := ensureFileExt(att.AltText, ctype, msgType)
		mxc, _, err := intent.UploadMedia(ctx, "", data, filename, ctype)
		if err != nil {
			log.Warn().Err(err).Msg("Matrix media upload failed")
			log.Debug().Str("name", filename).Msg("The Teams attachment that failed")
			continue
		}
		out = append(out, &bridgev2.ConvertedMessagePart{
			Type: event.EventMessage,
			Content: &event.MessageEventContent{
				MsgType: msgType,
				Body:    filename,
				URL:     mxc,
				Info:    info,
			},
		})
	}
	return out
}
