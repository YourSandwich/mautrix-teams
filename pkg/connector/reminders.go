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
	"cmp"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"html"
	"maps"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

// maxRemindersKept bounds the record of sent reminders; the 14-day window holds
// far fewer Teams meetings.
const maxRemindersKept = 256

// reminderKey names one occurrence at one start, so a moved meeting is due anew.
func reminderKey(ev msteams.CalendarEvent) string {
	return ev.ObjectID + "|" + strconv.FormatInt(ev.Start.Unix(), 10)
}

// reminderTxnID is the same for every send of one reminder, so a homeserver that
// still holds the transaction keeps a resend from posting it twice.
func reminderTxnID(login networkid.UserLoginID, key string) string {
	sum := sha256.Sum256([]byte(string(login) + "\x00" + key))
	return "mxteams.reminder." + hex.EncodeToString(sum[:16])
}

func remindable(ev msteams.CalendarEvent) bool {
	return teamsMeeting(ev) && !ev.Cancelled && !allDay(ev) && ev.ObjectID != ""
}

// sendReminders posts each reminder whose time has come and that has not been
// sent, and returns when the next one is due (zero for none). A reminder whose
// meeting has started is not posted late.
func (t *TeamsClient) sendReminders(ctx context.Context, events []msteams.CalendarEvent, now time.Time, lead time.Duration) time.Time {
	log := zerolog.Ctx(ctx)
	t.noticesLock.Lock()
	defer t.noticesLock.Unlock()
	n, err := t.loadNotices(ctx)
	if err != nil {
		return time.Time{}
	}
	changed := pruneReminders(n, now)
	var next time.Time
	for _, ev := range events {
		if !remindable(ev) {
			continue
		}
		dueAt, key := ev.Start.Add(-lead), reminderKey(ev)
		if now.Before(dueAt) {
			next = sooner(next, dueAt)
			continue
		}
		if _, sent := n.Sent[key]; sent || !now.Before(ev.Start) {
			continue
		}
		// A reminder not posted now is tried again a minute later while its meeting has not started.
		retry := now.Add(reminderRetry)
		room := t.reminderRoom(ctx, ev)
		if room == "" {
			log.Debug().Msg("No room for a meeting reminder")
			if retry.Before(ev.Start) {
				next = sooner(next, retry)
			}
			continue
		}
		if err := t.sendReminder(ctx, room, ev, key); err != nil {
			log.Err(err).Msg("Failed to send a meeting reminder")
			if retry.Before(ev.Start) {
				next = sooner(next, retry)
			}
			continue
		}
		if n.Sent == nil {
			n.Sent = map[string]int64{}
		}
		n.Sent[key] = ev.Start.Unix()
		if err := t.saveNotices(ctx, n); err != nil {
			log.Err(err).Msg("Failed to save a sent meeting reminder")
		}
		changed = false
	}
	if changed {
		if err := t.saveNotices(ctx, n); err != nil {
			log.Err(err).Msg("Failed to save the meeting reminders")
		}
	}
	return next
}

// reminderRetry is how soon a reminder that could not be posted is tried again.
const reminderRetry = time.Minute

// sooner is the earlier of next and at, where a zero next is none yet.
func sooner(next, at time.Time) time.Time {
	if next.IsZero() || at.Before(next) {
		return at
	}
	return next
}

// pruneReminders forgets reminders of meetings that started over a day ago, then
// the oldest past the cap; it reports whether it forgot any.
func pruneReminders(n *meetingNotices, now time.Time) bool {
	before := len(n.Sent)
	maps.DeleteFunc(n.Sent, func(_ string, start int64) bool { return start < now.Add(-calendarDay).Unix() })
	if len(n.Sent) > maxRemindersKept {
		keys := slices.SortedFunc(maps.Keys(n.Sent), func(a, b string) int {
			return cmp.Or(cmp.Compare(n.Sent[a], n.Sent[b]), strings.Compare(a, b))
		})
		for _, key := range keys[:len(keys)-maxRemindersKept] {
			delete(n.Sent, key)
		}
	}
	return len(n.Sent) != before
}

// reminderRoom is the meeting chat's room when this login alone has it bridged,
// else the login's management room.
func (t *TeamsClient) reminderRoom(ctx context.Context, ev msteams.CalendarEvent) id.RoomID {
	if ev.ThreadID == "" {
		return t.managementRoom()
	}
	portal, err := t.Main.br.GetExistingPortalByKey(ctx, teamsid.MakePortalKey(ev.ThreadID, t.UserLogin.ID, t.splitPortals()))
	if err != nil || portal == nil || portal.MXID == "" {
		return t.managementRoom()
	}
	logins, err := t.Main.br.DB.UserPortal.GetAllInPortal(ctx, portal.PortalKey)
	if err != nil {
		return t.managementRoom()
	}
	for _, up := range logins {
		if up.LoginID != t.UserLogin.ID {
			return t.managementRoom()
		}
	}
	return portal.MXID
}

func (t *TeamsClient) sendReminder(ctx context.Context, room id.RoomID, ev msteams.CalendarEvent, key string) error {
	plain, formatted := reminderText(ev)
	content := &event.MessageEventContent{MsgType: event.MsgNotice, Body: plain, Format: event.FormatHTML, FormattedBody: formatted}
	if user := t.UserLogin.UserMXID; user != "" {
		content.Mentions = &event.Mentions{UserIDs: []id.UserID{user}}
	}
	extra := &bridgev2.MatrixSendExtra{TransactionID: reminderTxnID(t.UserLogin.ID, key)}
	_, err := t.Main.br.Bot.SendMessage(ctx, room, event.EventMessage, &event.Content{Parsed: content}, extra)
	return err
}

// reminderText names the meeting, its time in the person's offset, its organiser
// and the join link create-meeting shows, when that is a web link.
func reminderText(ev msteams.CalendarEvent) (string, string) {
	zone := time.FixedZone("", int(ev.UTCOffset.Seconds()))
	start, end := ev.Start.In(zone), ev.End.In(zone)
	title := meetingTitle(ev)
	when := fmt.Sprintf("%s-%s (UTC%s)", start.Format("15:04"), end.Format("15:04"), start.Format("-07:00"))
	plain := "⏰ Starting soon: " + title + ", " + when
	formatted := "⏰ Starting soon: <b>" + html.EscapeString(title) + "</b>, " + when
	if name := organizerName(ev); name != "" {
		plain += ", organised by " + name
		formatted += ", organised by " + html.EscapeString(name)
	}
	for _, link := range []string{ev.ShortJoinURL, ev.JoinURL} {
		if webLink(link) {
			plain += " - join: " + link
			formatted += ` - <a href="` + html.EscapeString(link) + `">Join in Teams</a>`
			break
		}
	}
	return plain, formatted
}
