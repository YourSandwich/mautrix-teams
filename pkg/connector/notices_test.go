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
	"fmt"
	"net/http"
	"path/filepath"
	"strings"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

type agendaBot struct {
	bridgev2.MatrixAPI
	rooms []id.RoomID
	sent  []*event.MessageEventContent
	txns  []string
	pins  [][]id.EventID
	// failSends makes that many next sends fail.
	failSends int
}

func (b *agendaBot) SendMessage(_ context.Context, roomID id.RoomID, _ event.Type, content *event.Content, extra *bridgev2.MatrixSendExtra) (*mautrix.RespSendEvent, error) {
	if b.failSends > 0 {
		b.failSends--
		return nil, errors.New("send refused")
	}
	b.rooms = append(b.rooms, roomID)
	b.sent = append(b.sent, content.Parsed.(*event.MessageEventContent))
	txn := ""
	if extra != nil {
		txn = extra.TransactionID
	}
	b.txns = append(b.txns, txn)
	return &mautrix.RespSendEvent{EventID: id.EventID(fmt.Sprintf("$agenda%d", len(b.sent)))}, nil
}

func (b *agendaBot) SendState(_ context.Context, _ id.RoomID, _ event.Type, _ string, content *event.Content, _ time.Time) (*mautrix.RespSendEvent, error) {
	b.pins = append(b.pins, content.Parsed.(*event.PinnedEventsEventContent).Pinned)
	return &mautrix.RespSendEvent{}, nil
}

const managementRoomID id.RoomID = "!mgmt:example.com"

func newNoticesConnector(t *testing.T) (*TeamsConnector, *agendaBot) {
	t.Helper()
	ctx := context.Background()
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	tc := &TeamsConnector{}
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{}, fakeMatrix{}, tc, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	bot := &agendaBot{}
	br.Bot = bot
	return tc, bot
}

func newNoticesClient(tc *TeamsConnector, loginID networkid.UserLoginID, calendar *msteams.Client) *TeamsClient {
	return &TeamsClient{Main: tc, Client: calendar, noticesSet: make(chan struct{}, 1), UserLogin: &bridgev2.UserLogin{
		UserLogin: &database.UserLogin{ID: loginID},
		User:      &bridgev2.User{User: &database.User{ManagementRoom: managementRoomID}},
	}}
}

var (
	agendaNow = time.Date(2026, 11, 12, 8, 0, 0, 0, time.UTC)
	cet       = time.Hour
)

func calendarAt(day, hour, minute int, length time.Duration) (time.Time, time.Time) {
	start := time.Date(2026, 11, day, hour, minute, 0, 0, time.UTC)
	return start, start.Add(length)
}

func teamsEvent(subject, organizer string, day, hour, minute int, length time.Duration) msteams.CalendarEvent {
	start, end := calendarAt(day, hour, minute, length)
	return msteams.CalendarEvent{Subject: subject, Organizer: organizer, Start: start, End: end, UTCOffset: cet,
		ThreadID: "19:meeting_" + subject + "@thread.v2", JoinURL: "https://teams.microsoft.com/l/meetup-join/x"}
}

func otherEvent(subject string, day, hour, minute int, length time.Duration) msteams.CalendarEvent {
	start, end := calendarAt(day, hour, minute, length)
	return msteams.CalendarEvent{Subject: subject, Organizer: "Dr Example", Start: start, End: end, UTCOffset: cet}
}

func agendaEvents() []msteams.CalendarEvent {
	cancelled := teamsEvent("Dropped", "Sam Sample", 13, 9, 0, time.Hour)
	cancelled.Cancelled = true
	return []msteams.CalendarEvent{
		otherEvent("Dentist", 12, 12, 0, time.Hour),
		teamsEvent("Late call", "Sam Sample", 12, 22, 30, 30*time.Minute),
		teamsEvent("Weekly sync", "Sam Sample", 12, 9, 0, 30*time.Minute),
		teamsEvent("Standup", "Sam Sample", 12, 6, 0, time.Hour),
		cancelled,
		otherEvent("Holiday", 12, 23, 0, 24*time.Hour),
		teamsEvent("Later", "Sam Sample", 14, 9, 0, time.Hour),
	}
}

func TestAgendaTextListsWhatIsAheadTodayAndTomorrow(t *testing.T) {
	plain, formatted := agendaText(agendaEvents(), agendaNow, agendaZone(agendaEvents(), agendaNow))
	wantPlain := "📅 Today, Thu 12 Nov (UTC+01:00)\n" +
		"10:00-10:30 Weekly sync (organised by Sam Sample)\n" +
		"13:00-14:00 Busy\n" +
		"23:30-00:00 Late call (organised by Sam Sample)\n" +
		"📅 Tomorrow, Fri 13 Nov\n" +
		"all day Busy"
	if plain != wantPlain {
		t.Errorf("plain\n%s\nwant\n%s", plain, wantPlain)
	}
	wantHTML := "<p><b>📅 Today, Thu 12 Nov (UTC+01:00)</b><br>10:00-10:30 Weekly sync (organised by Sam Sample)<br>" +
		"13:00-14:00 Busy<br>23:30-00:00 Late call (organised by Sam Sample)</p><p><b>📅 Tomorrow, Fri 13 Nov</b><br>all day Busy</p>"
	if formatted != wantHTML {
		t.Errorf("formatted\n%s\nwant\n%s", formatted, wantHTML)
	}
}

func TestAgendaShowsNoTitleOfAnEventOutsideTeams(t *testing.T) {
	events := []msteams.CalendarEvent{otherEvent("Secret <i>visit</i>", 12, 12, 0, time.Hour)}
	plain, formatted := agendaText(events, agendaNow, agendaZone(events, agendaNow))
	for _, leak := range []string{"Secret", "visit", "Dr Example"} {
		if strings.Contains(plain, leak) || strings.Contains(formatted, leak) {
			t.Errorf("%q reached the agenda: %q / %q", leak, plain, formatted)
		}
	}
	if !strings.Contains(plain, "13:00-14:00 Busy") {
		t.Errorf("the event's time is missing: %q", plain)
	}
}

func TestAgendaEscapesTitlesAndOrganisers(t *testing.T) {
	events := []msteams.CalendarEvent{
		teamsEvent("Plan <b>&\"x\"\nnext", "Eve\nEvil", 12, 9, 0, time.Hour),
		teamsEvent("Review", `Ann <b>"A" & B</b>`, 12, 11, 0, time.Hour),
		teamsEvent(" \t", "", 12, 13, 0, time.Hour),
	}
	plain, formatted := agendaText(events, agendaNow, agendaZone(events, agendaNow))
	for _, want := range []string{
		"10:00-11:00 Plan <b>&\"x\" next\n",
		"12:00-13:00 Review (organised by Ann <b>\"A\" & B</b>)\n",
		"14:00-15:00 Teams meeting\n",
	} {
		if !strings.Contains(plain, want) {
			t.Errorf("plain %q lacks %q", plain, want)
		}
	}
	for _, want := range []string{
		"10:00-11:00 Plan &lt;b&gt;&amp;&#34;x&#34; next<br>",
		"12:00-13:00 Review (organised by Ann &lt;b&gt;&#34;A&#34; &amp; B&lt;/b&gt;)<br>",
	} {
		if !strings.Contains(formatted, want) {
			t.Errorf("formatted %q lacks %q", formatted, want)
		}
	}
	if strings.Contains(plain, "Evil") || strings.Contains(formatted, "Evil") {
		t.Errorf("an organiser with a line break was shown: %q", plain)
	}
}

func TestAgendaWithNothingAhead(t *testing.T) {
	if plain, formatted := agendaText(nil, agendaNow, time.UTC); plain != "📅 No meetings today or tomorrow" || formatted != plain {
		t.Errorf("no events: %q / %q", plain, formatted)
	}
	events := []msteams.CalendarEvent{teamsEvent("Later", "", 20, 9, 0, time.Hour)}
	plain, _ := agendaText(events, agendaNow, agendaZone(events, agendaNow))
	if want := "📅 Today, Thu 12 Nov (UTC+01:00)\nNo meetings\n📅 Tomorrow, Fri 13 Nov\nNo meetings"; plain != want {
		t.Errorf("nothing today or tomorrow: %q, want %q", plain, want)
	}
}

func TestAgendaZoneIsTheNearestEventsOffset(t *testing.T) {
	far := teamsEvent("Far", "", 20, 9, 0, time.Hour)
	far.UTCOffset = 2 * time.Hour
	near := teamsEvent("Near", "", 12, 9, 0, time.Hour)
	_, offset := agendaNow.In(agendaZone([]msteams.CalendarEvent{far, near}, agendaNow)).Zone()
	if offset != int(cet.Seconds()) {
		t.Errorf("offset %d s, want the nearest event's", offset)
	}
	if agendaZone(nil, agendaNow) != time.UTC {
		t.Error("no events: want UTC to stand in")
	}
}

func TestAllDayEvents(t *testing.T) {
	for _, tc := range []struct {
		name string
		ev   msteams.CalendarEvent
		want bool
	}{
		{"one day from local midnight", otherEvent("x", 12, 23, 0, 24*time.Hour), true},
		{"three days from local midnight", otherEvent("x", 12, 23, 0, 72*time.Hour), true},
		{"a day from UTC midnight in CET", otherEvent("x", 13, 0, 0, 24*time.Hour), false},
		{"an hour at local midnight", otherEvent("x", 12, 23, 0, time.Hour), false},
		{"nothing long", otherEvent("x", 12, 23, 0, 0), false},
	} {
		if got := allDay(tc.ev); got != tc.want {
			t.Errorf("%s: %v", tc.name, got)
		}
	}
}

func TestSyncAgendaSendsPinsAndEdits(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	tc.Config.Calls.MeetingAgenda = true
	client := newNoticesClient(tc, "login", nil)
	events := agendaEvents()
	client.syncAgenda(ctx, events, time.Time{}, agendaNow)
	if len(bot.sent) != 1 || bot.rooms[0] != managementRoomID || bot.sent[0].RelatesTo != nil ||
		len(bot.pins) != 1 || len(bot.pins[0]) != 1 || bot.pins[0][0] != "$agenda1" {
		t.Fatalf("first pass: sent %d to %v, pins %v; want one pinned notice in the management room", len(bot.sent), bot.rooms, bot.pins)
	}
	client.syncAgenda(ctx, events, time.Time{}, agendaNow)
	if len(bot.sent) != 1 {
		t.Errorf("an unchanged agenda was sent again")
	}
	client.syncAgenda(ctx, events[:2], time.Time{}, agendaNow)
	if len(bot.sent) != 2 || bot.sent[1].RelatesTo == nil || bot.sent[1].RelatesTo.Type != event.RelReplace ||
		bot.sent[1].RelatesTo.EventID != "$agenda1" || len(bot.pins) != 1 {
		t.Errorf("a changed agenda: sent %d, pins %v; want an edit of the first notice", len(bot.sent), bot.pins)
	}
	client.syncAgenda(ctx, events, agendaNow.Add(30*time.Hour), agendaNow)
	if len(bot.sent) != 2 {
		t.Errorf("an agenda with an unanswered day ahead was changed")
	}
	client.syncAgenda(ctx, events, agendaNow.Add(5*calendarDay), agendaNow)
	if len(bot.sent) != 3 {
		t.Errorf("an unanswered day past tomorrow held the agenda back")
	}
	client.UserLogin.User.ManagementRoom = "!new:example.com"
	client.syncAgenda(ctx, events, time.Time{}, agendaNow)
	if len(bot.sent) != 4 || bot.rooms[3] != "!new:example.com" || bot.sent[3].RelatesTo != nil {
		t.Errorf("a new management room: sent %d to %v; want a new notice there", len(bot.sent), bot.rooms)
	}
}

func TestSyncAgendaPostsNothingWhenOffOrRoomless(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	client.syncAgenda(ctx, agendaEvents(), time.Time{}, agendaNow)
	tc.Config.Calls.MeetingAgenda = true
	client.UserLogin.User.ManagementRoom = ""
	client.syncAgenda(ctx, agendaEvents(), time.Time{}, agendaNow)
	if len(bot.sent) != 0 {
		t.Errorf("sent %d notices with the agenda off, then with no management room", len(bot.sent))
	}
}

func TestCalendarPassReadsNothingWhileAllNoticesAreOff(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	calendar, requests := calendarServer(t, http.StatusOK)
	client := newNoticesClient(tc, "login", calendar)
	if ok, due := client.calendarPass(ctx, true, agendaNow); !ok || !due.IsZero() || requests.Load() != 0 {
		t.Errorf("all off: ok %v, due %v, %d requests; want no read", ok, due, requests.Load())
	}
	client.meetingNoticesCommand(ctx, "agenda on")
	ok, due := client.calendarPass(ctx, true, agendaNow)
	if !ok || requests.Load() != 1 || len(bot.sent) != 1 {
		t.Errorf("agenda on: ok %v, %d requests, %d sent; want one read and the agenda", ok, requests.Load(), len(bot.sent))
	}
	if !due.Equal(midnight(due)) || !due.After(agendaNow) || due.Sub(agendaNow) > calendarDay {
		t.Errorf("due %v; want the next midnight", due)
	}
	client.calendarPass(ctx, false, due)
	if requests.Load() != 1 || len(bot.sent) != 2 || bot.sent[1].RelatesTo == nil {
		t.Errorf("at midnight: %d requests, %d sent; want the agenda edited from the last read", requests.Load(), len(bot.sent))
	}
}

func TestCalendarPassLeavesMeetingRoomsAloneWithUpcomingOff(t *testing.T) {
	client, bot, br := newMeetingsTestClient(t, http.StatusOK)
	client.Main.Config.Calls.UpcomingMeetings, client.Main.Config.Calls.MeetingAgenda = false, true
	if ok, _ := client.calendarPass(context.Background(), true, time.Now()); !ok || len(bot.sent) != 0 {
		t.Errorf("ok %v, notices sent to %v; want the meeting rooms left alone", ok, bot.sent)
	}
	for day := range meetingRooms {
		if noticeChanged(t, br, day) {
			t.Errorf("%s: its next-meeting notice changed", day)
		}
	}
}

func TestMeetingNoticesCommandChangesThisLoginAlone(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client, other := newNoticesClient(tc, "login", nil), newNoticesClient(tc, "other", nil)
	for _, step := range []struct{ args, want string }{
		{"", "Agenda: off (the bridge's default). Reminders: off (the bridge's default)."},
		{"Agenda ON", "Agenda: on (set for this login). Reminders: off (the bridge's default)."},
		{"agenda maybe", meetingNoticesUsage},
		{"reminder 0", meetingNoticesUsage},
		{"reminder 61", meetingNoticesUsage},
		{"reminder soon", meetingNoticesUsage},
		{"reminder 5", "Agenda: on (set for this login). Reminders: 5 minutes before each Teams meeting (set for this login)."},
		{"reminder off", "Agenda: on (set for this login). Reminders: off (set for this login)."},
		{"reminder 60", "Agenda: on (set for this login). Reminders: 60 minutes before each Teams meeting (set for this login)."},
		{"", "Agenda: on (set for this login). Reminders: 60 minutes before each Teams meeting (set for this login)."},
	} {
		if got := client.meetingNoticesCommand(ctx, step.args); got != step.want {
			t.Errorf("%q: %q, want %q", step.args, got, step.want)
		}
	}
	if len(client.noticesSet) != 1 {
		t.Error("turning the agenda on did not wake the calendar loop")
	}
	if got := other.meetingNoticesCommand(ctx, ""); got != "Agenda: off (the bridge's default). Reminders: off (the bridge's default)." {
		t.Errorf("the other login: %q", got)
	}
	client.syncAgenda(ctx, agendaEvents(), time.Time{}, agendaNow)
	if got := client.meetingNoticesCommand(ctx, "agenda off"); !strings.HasPrefix(got, "Agenda: off (set for this login).") {
		t.Errorf("agenda off: %q", got)
	}
	if len(bot.pins) != 2 || len(bot.pins[1]) != 0 {
		t.Errorf("pins %v; want the agenda unpinned", bot.pins)
	}
	client.syncAgenda(ctx, agendaEvents(), time.Time{}, agendaNow)
	if len(bot.sent) != 1 {
		t.Errorf("sent %d agendas; want none after it was turned off", len(bot.sent))
	}
	tc.Config.Calls.MeetingAgenda, tc.Config.Calls.MeetingReminderMinutes = true, 10
	if got := other.meetingNoticesCommand(ctx, ""); got != "Agenda: on (the bridge's default). Reminders: 10 minutes before each Teams meeting (the bridge's default)." {
		t.Errorf("the other login with the default on: %q", got)
	}
}

func TestMeetingNoticesRecordVersion(t *testing.T) {
	ctx := context.Background()
	tc, _ := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	for raw, want := range map[string]string{
		`{"v":2,"agenda":true}`: "version 2, this bridge reads version 1",
		`not json`:              "parse the meeting notices record",
	} {
		tc.br.DB.KV.Set(ctx, client.meetingNoticesKey(), raw)
		if got := client.meetingNoticesCommand(ctx, "agenda on"); !strings.Contains(got, want) {
			t.Errorf("record %s: %q, want it refused (%s)", raw, got, want)
		}
		if agenda, lead := client.noticesWanted(ctx); agenda || lead != 0 {
			t.Errorf("record %s: agenda %v, reminder lead %v; want both off", raw, agenda, lead)
		}
	}
}

func TestUpcomingLoopWakesWhenANoticeIsSet(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	set, passed := make(chan struct{}, 1), make(chan struct{})
	never := func(time.Duration) <-chan time.Time { return nil }
	done := make(chan struct{})
	go func() {
		defer close(done)
		upcomingLoop(ctx, nil, set, time.Now, never, func(context.Context, bool) (bool, time.Time) {
			passed <- struct{}{}
			return true, time.Time{}
		})
	}()
	set <- struct{}{}
	select {
	case <-passed:
	case <-time.After(10 * time.Second):
		t.Fatal("no pass after a notice was set")
	}
	cancel()
	<-done
}
