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
	"database/sql"
	"encoding/json"
	"errors"
	"fmt"
	"html"
	"slices"
	"strconv"
	"strings"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

const meetingNoticesVersion = 1

// meetingNotices is one login's choices for its calendar notices and their state,
// kept in the bridge's key-value store, apart from the login's metadata that
// token refreshes save.
type meetingNotices struct {
	Version int `json:"v"`
	// nil follows the bridge's config.
	Agenda          *bool      `json:"agenda,omitempty"`
	ReminderMinutes *int       `json:"reminder_minutes,omitempty"`
	AgendaRoom      id.RoomID  `json:"agenda_room,omitempty"`
	AgendaNotice    id.EventID `json:"agenda_notice,omitempty"`
	AgendaText      string     `json:"agenda_text,omitempty"`
	// The reminders sent, by reminderKey, to the start time they were for.
	Sent map[string]int64 `json:"sent,omitempty"`
}

func (t *TeamsClient) meetingNoticesKey() database.Key {
	return database.Key("teams_meeting_notices:" + string(t.UserLogin.ID))
}

// loadNotices reads the login's record; the caller holds noticesLock.
func (t *TeamsClient) loadNotices(ctx context.Context) (*meetingNotices, error) {
	n := &meetingNotices{Version: meetingNoticesVersion}
	raw, err := t.Main.br.DB.KV.GetWithError(ctx, t.meetingNoticesKey())
	switch {
	case errors.Is(err, sql.ErrNoRows) || (err == nil && raw == ""):
		return n, nil
	case err != nil:
		return nil, err
	}
	if err := json.Unmarshal([]byte(raw), n); err != nil {
		return nil, fmt.Errorf("parse the meeting notices record: %w", err)
	}
	if n.Version != meetingNoticesVersion {
		return nil, fmt.Errorf("meeting notices record version %d, this bridge reads version %d", n.Version, meetingNoticesVersion)
	}
	return n, nil
}

// saveNotices stores the login's record; the caller holds noticesLock.
func (t *TeamsClient) saveNotices(ctx context.Context, n *meetingNotices) error {
	raw, err := json.Marshal(n)
	if err != nil {
		return err
	}
	return t.Main.br.DB.KV.SetWithError(ctx, t.meetingNoticesKey(), string(raw))
}

func (t *TeamsClient) agendaOn(n *meetingNotices) bool {
	if n.Agenda != nil {
		return *n.Agenda
	}
	return t.Main.Config.Calls.MeetingAgenda
}

const maxReminderMinutes = 60

// reminderLead is how long before a Teams meeting its reminder is due; 0 is off.
func (t *TeamsClient) reminderLead(n *meetingNotices) time.Duration {
	minutes := t.Main.Config.Calls.MeetingReminderMinutes
	if n.ReminderMinutes != nil {
		minutes = *n.ReminderMinutes
	}
	if minutes < 1 || minutes > maxReminderMinutes {
		return 0
	}
	return time.Duration(minutes) * time.Minute
}

func (t *TeamsClient) noticesWanted(ctx context.Context) (agenda bool, lead time.Duration) {
	t.noticesLock.Lock()
	defer t.noticesLock.Unlock()
	n, err := t.loadNotices(ctx)
	if err != nil {
		zerolog.Ctx(ctx).Err(err).Msg("Failed to read the meeting notices of this login")
		return false, 0
	}
	return t.agendaOn(n), t.reminderLead(n)
}

func (t *TeamsClient) managementRoom() id.RoomID {
	if t.UserLogin.User == nil {
		return ""
	}
	return t.UserLogin.User.ManagementRoom
}

// syncAgenda keeps the pinned agenda in the management room current.
func (t *TeamsClient) syncAgenda(ctx context.Context, events []msteams.CalendarEvent, gap, now time.Time) {
	log := zerolog.Ctx(ctx)
	zone := agendaZone(events, now)
	if !gap.IsZero() && gap.Before(midnight(now.In(zone)).AddDate(0, 0, 2)) {
		log.Debug().Msg("A day of the agenda went unanswered; the agenda stays as it is")
		return
	}
	room := t.managementRoom()
	if room == "" {
		log.Debug().Msg("No management room for the agenda")
		return
	}
	t.noticesLock.Lock()
	defer t.noticesLock.Unlock()
	n, err := t.loadNotices(ctx)
	if err != nil || !t.agendaOn(n) {
		return
	}
	plain, formatted := agendaText(events, now, zone)
	if room == n.AgendaRoom && plain == n.AgendaText {
		return
	}
	previous := n.AgendaNotice
	if room != n.AgendaRoom {
		previous = ""
	}
	content := &event.MessageEventContent{MsgType: event.MsgNotice, Body: plain, Format: event.FormatHTML, FormattedBody: formatted}
	notice, err := t.sendPinnedNotice(ctx, room, previous, content)
	if err != nil {
		log.Err(err).Msg("Failed to update the agenda")
		return
	}
	n.AgendaRoom, n.AgendaNotice, n.AgendaText = room, notice, plain
	if err := t.saveNotices(ctx, n); err != nil {
		log.Err(err).Msg("Failed to save the agenda's state")
	}
}

// agendaZone is the person's calendar offset at the event nearest to now; with no
// event there is no time to show, and UTC stands in.
func agendaZone(events []msteams.CalendarEvent, now time.Time) *time.Location {
	nearest := -1
	for i, ev := range events {
		if nearest < 0 || ev.Start.Sub(now).Abs() < events[nearest].Start.Sub(now).Abs() {
			nearest = i
		}
	}
	if nearest < 0 {
		return time.UTC
	}
	return time.FixedZone("", int(events[nearest].UTCOffset.Seconds()))
}

func midnight(t time.Time) time.Time {
	return time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, t.Location())
}

// agendaText lists what is still ahead today and tomorrow. Only a Teams meeting
// shows its title and organiser; any other event shows its time and "Busy".
func agendaText(events []msteams.CalendarEvent, now time.Time, zone *time.Location) (string, string) {
	today := midnight(now.In(zone))
	tomorrow, after := today.AddDate(0, 0, 1), today.AddDate(0, 0, 2)
	if len(events) == 0 {
		return "📅 No meetings today or tomorrow", "📅 No meetings today or tomorrow"
	}
	var days [2][]msteams.CalendarEvent
	for _, ev := range events {
		if ev.Cancelled || !ev.End.After(now) || !ev.Start.Before(after) {
			continue
		}
		day := 0
		if !ev.Start.Before(tomorrow) {
			day = 1
		}
		days[day] = append(days[day], ev)
	}
	var plain, formatted []string
	for i, heading := range []string{
		"📅 Today, " + today.Format("Mon 2 Jan") + " (UTC" + today.Format("-07:00") + ")",
		"📅 Tomorrow, " + tomorrow.Format("Mon 2 Jan"),
	} {
		lines := []string{heading}
		htmlLines := []string{"<b>" + heading + "</b>"}
		slices.SortStableFunc(days[i], func(a, b msteams.CalendarEvent) int {
			return cmp.Or(a.Start.Compare(b.Start), a.End.Compare(b.End))
		})
		for _, ev := range days[i] {
			when, what := agendaLine(ev, zone)
			lines = append(lines, when+" "+what)
			htmlLines = append(htmlLines, html.EscapeString(when+" "+what))
		}
		if len(days[i]) == 0 {
			lines, htmlLines = append(lines, "No meetings"), append(htmlLines, "No meetings")
		}
		plain = append(plain, strings.Join(lines, "\n"))
		formatted = append(formatted, "<p>"+strings.Join(htmlLines, "<br>")+"</p>")
	}
	return strings.Join(plain, "\n"), strings.Join(formatted, "")
}

func agendaLine(ev msteams.CalendarEvent, zone *time.Location) (when, what string) {
	when = "all day"
	if !allDay(ev) {
		when = ev.Start.In(zone).Format("15:04") + "-" + ev.End.In(zone).Format("15:04")
	}
	if !teamsMeeting(ev) {
		return when, "Busy"
	}
	what = meetingTitle(ev)
	if name := organizerName(ev); name != "" {
		what += " (organised by " + name + ")"
	}
	return when, what
}

func teamsMeeting(ev msteams.CalendarEvent) bool {
	return ev.JoinURL != "" || ev.ShortJoinURL != ""
}

func meetingTitle(ev msteams.CalendarEvent) string {
	return cmp.Or(strings.TrimSpace(strings.Map(controlToSpace, ev.Subject)), "Teams meeting")
}

// organizerName is the organiser's display name, "" when it is unknown or holds a
// control or bidi character.
func organizerName(ev msteams.CalendarEvent) string {
	name := strings.TrimSpace(ev.Organizer)
	if strings.ContainsFunc(name, msteams.ControlOrBidi) {
		return ""
	}
	return name
}

func controlToSpace(r rune) rune {
	if msteams.ControlOrBidi(r) {
		return ' '
	}
	return r
}

// allDay reports an event that starts at midnight in its own offset and lasts
// whole days; the calendar response carries no flag for it.
func allDay(ev msteams.CalendarEvent) bool {
	start := ev.Start.In(time.FixedZone("", int(ev.UTCOffset.Seconds())))
	length := ev.End.Sub(ev.Start)
	return start.Equal(midnight(start)) && length > 0 && length%calendarDay == 0
}

var CommandMeetingNotices = &commands.FullHandler{
	Func: cmdMeetingNotices,
	Name: "meeting-notices",
	Help: commands.HelpMeta{
		Section:     commands.HelpSectionMisc,
		Description: "Show or set this login's pinned agenda of today and tomorrow, and its reminders before Teams meetings",
		Args:        "[agenda on | agenda off | reminder <1-60> | reminder off]",
	},
	RequiresLogin: true,
}

func cmdMeetingNotices(ce *commands.Event) {
	if t := loggedInClient(ce); t != nil {
		reply := t.meetingNoticesCommand(ce.Ctx, ce.RawArgs)
		ce.Reply("%s", strings.ReplaceAll(reply, "$cmdprefix", ce.Bridge.Config.CommandPrefix))
	}
}

// meetingNoticesCommand changes this login's notices alone and answers with the
// state they are in.
func (t *TeamsClient) meetingNoticesCommand(ctx context.Context, rawArgs string) string {
	t.noticesLock.Lock()
	defer t.noticesLock.Unlock()
	n, err := t.loadNotices(ctx)
	if err != nil {
		return fmt.Sprintf("Couldn't read this login's meeting notices: %v", err)
	}
	args := strings.Fields(strings.ToLower(rawArgs))
	switch {
	case len(args) == 0:
		return t.noticesState(n)
	case len(args) == 2 && args[0] == "agenda" && (args[1] == "on" || args[1] == "off"):
		on := args[1] == "on"
		if !on && n.AgendaNotice != "" {
			if err := t.setPinned(ctx, n.AgendaRoom, n.AgendaNotice, false); err != nil {
				zerolog.Ctx(ctx).Warn().Err(err).Msg("Failed to unpin the agenda")
			}
			n.AgendaRoom, n.AgendaNotice, n.AgendaText = "", "", ""
		}
		n.Agenda = &on
	case len(args) == 2 && args[0] == "reminder":
		minutes, err := strconv.Atoi(args[1])
		switch {
		case args[1] == "off":
			minutes = 0
		case err != nil || minutes < 1 || minutes > maxReminderMinutes:
			return meetingNoticesUsage
		}
		n.ReminderMinutes = &minutes
	default:
		return meetingNoticesUsage
	}
	if err := t.saveNotices(ctx, n); err != nil {
		return fmt.Sprintf("Couldn't save this login's meeting notices: %v", err)
	}
	select {
	case t.noticesSet <- struct{}{}:
	default:
	}
	return t.noticesState(n)
}

const meetingNoticesUsage = "Usage: `$cmdprefix meeting-notices [agenda on | agenda off | reminder <1-60> | reminder off]`"

func (t *TeamsClient) noticesState(n *meetingNotices) string {
	from := func(set bool) string {
		if set {
			return "set for this login"
		}
		return "the bridge's default"
	}
	agenda, reminders := "off", "off"
	if t.agendaOn(n) {
		agenda = "on"
	}
	if lead := t.reminderLead(n); lead > 0 {
		reminders = fmt.Sprintf("%d minutes before each Teams meeting", int(lead/time.Minute))
	}
	return fmt.Sprintf("Agenda: %s (%s). Reminders: %s (%s).", agenda, from(n.Agenda != nil), reminders, from(n.ReminderMinutes != nil))
}
