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
	"fmt"
	"net/http"
	"net/http/httptest"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const reminderLeadTest = 5 * time.Minute

func reminderEvent(subject string, start time.Time) msteams.CalendarEvent {
	return msteams.CalendarEvent{Subject: subject, Organizer: "Sam Sample", Start: start, End: start.Add(30 * time.Minute),
		UTCOffset: cet, ObjectID: "obj-" + subject, ThreadID: "19:meeting_" + subject + "@thread.v2",
		JoinURL: "https://teams.microsoft.com/l/meetup-join/" + subject}
}

func TestReminderIsPostedOnceInsideItsLead(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	events := []msteams.CalendarEvent{reminderEvent("sync", start)}
	if next := client.sendReminders(ctx, events, start.Add(-6*time.Minute), reminderLeadTest); len(bot.sent) != 0 || !next.Equal(start.Add(-reminderLeadTest)) {
		t.Fatalf("before its lead: %d sent, next due %v", len(bot.sent), next)
	}
	client.sendReminders(ctx, events, start.Add(-reminderLeadTest), reminderLeadTest)
	client.sendReminders(ctx, events, start.Add(-time.Minute), reminderLeadTest)
	if len(bot.sent) != 1 || bot.rooms[0] != managementRoomID {
		t.Fatalf("inside its lead: sent %d to %v; want one, in the management room", len(bot.sent), bot.rooms)
	}
	if bot.txns[0] != reminderTxnID("login", reminderKey(events[0])) {
		t.Errorf("transaction id %q", bot.txns[0])
	}
}

func TestReminderLaterThanItsLeadIsNotPosted(t *testing.T) {
	ctx := context.Background()
	for _, late := range []time.Duration{0, time.Second, time.Hour} {
		tc, bot := newNoticesConnector(t)
		client := newNoticesClient(tc, "login", nil)
		start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
		client.sendReminders(ctx, []msteams.CalendarEvent{reminderEvent("sync", start)}, start.Add(late), reminderLeadTest)
		if len(bot.sent) != 0 {
			t.Errorf("%v after the start: a reminder was posted", late)
		}
	}
}

func TestRemindersOnlyForTeamsMeetings(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	other := reminderEvent("dentist", start)
	other.JoinURL = ""
	cancelled := reminderEvent("dropped", start)
	cancelled.Cancelled = true
	unnamed := reminderEvent("unnamed", start)
	unnamed.ObjectID = ""
	allDayMeeting := reminderEvent("offsite", time.Date(2026, 11, 12, 23, 0, 0, 0, time.UTC))
	allDayMeeting.End = allDayMeeting.Start.Add(calendarDay)
	events := []msteams.CalendarEvent{other, cancelled, unnamed, allDayMeeting}
	client.sendReminders(ctx, events, start.Add(-time.Minute), reminderLeadTest)
	client.sendReminders(ctx, events, allDayMeeting.Start.Add(-time.Minute), reminderLeadTest)
	if len(bot.sent) != 0 {
		t.Errorf("%d reminders for events that are no Teams meeting to remind of", len(bot.sent))
	}
}

func TestReminderSurvivesARestartOnce(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	events := []msteams.CalendarEvent{reminderEvent("sync", start)}
	newNoticesClient(tc, "login", nil).sendReminders(ctx, events, start.Add(-4*time.Minute), reminderLeadTest)
	newNoticesClient(tc, "login", nil).sendReminders(ctx, events, start.Add(-3*time.Minute), reminderLeadTest)
	if len(bot.sent) != 1 {
		t.Errorf("%d reminders across a restart; want one", len(bot.sent))
	}
	tc.br.DB.KV.Delete(ctx, newNoticesClient(tc, "login", nil).meetingNoticesKey())
	newNoticesClient(tc, "login", nil).sendReminders(ctx, events, start.Add(-2*time.Minute), reminderLeadTest)
	if len(bot.sent) != 2 || bot.txns[1] != bot.txns[0] {
		t.Errorf("a send whose mark was lost went out as %v; want the same transaction id again", bot.txns)
	}
}

func TestReminderNextDueIsTheEarliest(t *testing.T) {
	tc, _ := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	now := time.Date(2026, 11, 12, 8, 0, 0, 0, time.UTC)
	events := []msteams.CalendarEvent{reminderEvent("later", now.Add(3*time.Hour)), reminderEvent("sooner", now.Add(time.Hour))}
	if next := client.sendReminders(context.Background(), events, now, reminderLeadTest); !next.Equal(now.Add(time.Hour - reminderLeadTest)) {
		t.Errorf("next due %v; want the sooner meeting's", next)
	}
}

func TestReminderLeadBounds(t *testing.T) {
	ctx := context.Background()
	tc, _ := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	tc.br.DB.KV.Set(ctx, client.meetingNoticesKey(), `{"v":1,"reminder_minutes":90}`)
	if _, lead := client.noticesWanted(ctx); lead != 0 {
		t.Errorf("a stored lead of 90 minutes counts as %v; want off", lead)
	}
	for minutes, want := range map[int]int{-1: 0, 0: 0, 30: 30, 61: 0} {
		tc.Config.Calls.MeetingReminderMinutes = minutes
		tc.checkReminderMinutes(ctx)
		if got := tc.Config.Calls.MeetingReminderMinutes; got != want {
			t.Errorf("config %d: %d, want %d", minutes, got, want)
		}
	}
}

func TestReminderTransactionIDsDiffer(t *testing.T) {
	ev := reminderEvent("sync", time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC))
	moved := ev
	moved.Start = moved.Start.Add(time.Hour)
	ids := map[string]bool{
		reminderTxnID("login", reminderKey(ev)):    true,
		reminderTxnID("other", reminderKey(ev)):    true,
		reminderTxnID("login", reminderKey(moved)): true,
	}
	if len(ids) != 3 {
		t.Errorf("transaction ids %v; want one per login and occurrence", ids)
	}
}

func TestReminderOfAMovedOrCancelledMeeting(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	ev := reminderEvent("sync", start)
	client.sendReminders(ctx, []msteams.CalendarEvent{ev}, start.Add(-time.Minute), reminderLeadTest)
	moved := ev
	moved.Start, moved.End = start.Add(time.Hour), start.Add(90*time.Minute)
	if next := client.sendReminders(ctx, []msteams.CalendarEvent{moved}, start.Add(-30*time.Second), reminderLeadTest); !next.Equal(moved.Start.Add(-reminderLeadTest)) {
		t.Errorf("moved after its reminder: next due %v, want the new time's", next)
	}
	client.sendReminders(ctx, []msteams.CalendarEvent{moved}, moved.Start.Add(-time.Minute), reminderLeadTest)
	if len(bot.sent) != 2 || !strings.Contains(bot.sent[1].Body, "11:00-11:30") {
		t.Errorf("sent %d; want a second reminder at the moved time", len(bot.sent))
	}
	cancelled := moved
	cancelled.Cancelled = true
	later := reminderEvent("later", start.Add(3*time.Hour))
	later.Cancelled = true
	client.sendReminders(ctx, []msteams.CalendarEvent{cancelled, later}, later.Start.Add(-time.Minute), reminderLeadTest)
	if len(bot.sent) != 2 {
		t.Errorf("sent %d; a cancelled meeting gets no reminder, and a sent one stays as it was", len(bot.sent))
	}
}

func TestReminderRooms(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	db := tc.br.DB
	for _, mxid := range []id.UserID{"@me:example.com", "@you:example.com"} {
		if err := db.User.Insert(ctx, &database.User{MXID: mxid}); err != nil {
			t.Fatal(err)
		}
	}
	for login, mxid := range map[string]id.UserID{"login": "@me:example.com", "other": "@you:example.com"} {
		if err := db.UserLogin.Insert(ctx, &database.UserLogin{ID: teamsid.MakeUserLoginID(login), UserMXID: mxid, Metadata: &UserLoginMetadata{}}); err != nil {
			t.Fatal(err)
		}
	}
	client.UserLogin.ID = teamsid.MakeUserLoginID("login")
	rooms := map[string]id.RoomID{"own": "!own:example.com", "shared": "!shared:example.com", "unbridged": ""}
	for name, room := range rooms {
		key := teamsid.MakePortalKey("19:meeting_"+name+"@thread.v2", client.UserLogin.ID, false)
		if err := db.Portal.Insert(ctx, &database.Portal{BridgeID: tc.br.ID, PortalKey: key, MXID: room, Metadata: &PortalMetadata{}}); err != nil {
			t.Fatal(err)
		}
		if err := db.UserPortal.Put(ctx, &database.UserPortal{UserMXID: "@me:example.com", LoginID: client.UserLogin.ID, Portal: key}); err != nil {
			t.Fatal(err)
		}
		if name == "shared" {
			if err := db.UserPortal.Put(ctx, &database.UserPortal{UserMXID: "@you:example.com", LoginID: teamsid.MakeUserLoginID("other"), Portal: key}); err != nil {
				t.Fatal(err)
			}
		}
	}
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	for _, row := range []struct{ meeting, want id.RoomID }{
		{"own", "!own:example.com"},
		{"shared", managementRoomID},
		{"unbridged", managementRoomID},
		{"elsewhere", managementRoomID},
	} {
		if got := client.reminderRoom(ctx, reminderEvent(string(row.meeting), start)); got != row.want {
			t.Errorf("%s: room %q, want %q", row.meeting, got, row.want)
		}
	}
	client.UserLogin.User.ManagementRoom = ""
	client.sendReminders(ctx, []msteams.CalendarEvent{reminderEvent("elsewhere", start)}, start.Add(-time.Minute), reminderLeadTest)
	client.UserLogin.User.ManagementRoom = managementRoomID
	client.sendReminders(ctx, []msteams.CalendarEvent{reminderEvent("elsewhere", start)}, start.Add(-30*time.Second), reminderLeadTest)
	if len(bot.sent) != 1 || bot.rooms[0] != managementRoomID {
		t.Errorf("sent to %v; with no room nothing is posted or marked, so the next pass posts it", bot.rooms)
	}
}

func TestReminderText(t *testing.T) {
	ev := reminderEvent("x", time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC))
	ev.Subject, ev.Organizer = "Plan <b>&\"x\"\nnext", `Ann "A" & <B>`
	ev.ShortJoinURL, ev.JoinURL = "javascript:alert(1)", `https://teams.microsoft.com/l/meetup-join/a"b<c>`
	plain, formatted := reminderText(ev)
	if want := `⏰ Starting soon: Plan <b>&"x" next, 10:00-10:30 (UTC+01:00), organised by Ann "A" & <B> - join: ` + ev.JoinURL; plain != want {
		t.Errorf("plain\n%s\nwant\n%s", plain, want)
	}
	if want := `⏰ Starting soon: <b>Plan &lt;b&gt;&amp;&#34;x&#34; next</b>, 10:00-10:30 (UTC+01:00), organised by Ann &#34;A&#34; &amp; &lt;B&gt;` +
		` - <a href="https://teams.microsoft.com/l/meetup-join/a&#34;b&lt;c&gt;">Join in Teams</a>`; formatted != want {
		t.Errorf("formatted\n%s\nwant\n%s", formatted, want)
	}
	ev.Organizer, ev.JoinURL, ev.ShortJoinURL = "Eve\nEvil", "", "https://teams.microsoft.com/meet/123?p=abc"
	plain, _ = reminderText(ev)
	if strings.Contains(plain, "Evil") || !strings.HasSuffix(plain, " - join: https://teams.microsoft.com/meet/123?p=abc") {
		t.Errorf("an organiser with a line break, the short link: %q", plain)
	}
	ev.ShortJoinURL = "data:text/html,x"
	if plain, formatted = reminderText(ev); strings.Contains(plain, "join") || strings.Contains(formatted, "<a") {
		t.Errorf("a link that is no web link: %q / %q", plain, formatted)
	}
}

func TestReminderMentionsThePerson(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	client.UserLogin.UserMXID = "@me:example.com"
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	client.sendReminders(ctx, []msteams.CalendarEvent{reminderEvent("sync", start)}, start.Add(-time.Minute), reminderLeadTest)
	if len(bot.sent) != 1 || bot.sent[0].Mentions == nil || len(bot.sent[0].Mentions.UserIDs) != 1 || bot.sent[0].Mentions.UserIDs[0] != "@me:example.com" {
		t.Errorf("mentions %+v; want the login's own user", bot.sent)
	}
}

func TestRemindersKeptArePruned(t *testing.T) {
	now := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	n := &meetingNotices{Sent: map[string]int64{"old|1": now.Add(-25 * time.Hour).Unix(), "recent|2": now.Add(-23 * time.Hour).Unix()}}
	if !pruneReminders(n, now) || len(n.Sent) != 1 || n.Sent["recent|2"] == 0 {
		t.Errorf("after pruning: %v; want the reminder of a meeting over a day ago dropped", n.Sent)
	}
	for i := range maxRemindersKept + 10 {
		n.Sent[fmt.Sprintf("m%03d|x", i)] = now.Add(time.Duration(i) * time.Minute).Unix()
	}
	pruneReminders(n, now)
	if len(n.Sent) != maxRemindersKept || n.Sent["recent|2"] != 0 || n.Sent[fmt.Sprintf("m%03d|x", maxRemindersKept+9)] == 0 {
		t.Errorf("%d kept; want the cap, the oldest dropped first", len(n.Sent))
	}
	if pruneReminders(n, now) {
		t.Error("a second prune with nothing to drop reports a change")
	}
}

func TestRemindersLogNoTitleOrName(t *testing.T) {
	var logged bytes.Buffer
	ctx := zerolog.New(&logged).Level(zerolog.DebugLevel).WithContext(context.Background())
	tc, _ := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	client.UserLogin.User.ManagementRoom = ""
	client.sendReminders(ctx, []msteams.CalendarEvent{reminderEvent("Secret plan", start)}, start.Add(-time.Minute), reminderLeadTest)
	if strings.Contains(logged.String(), "Secret") || strings.Contains(logged.String(), "Sam Sample") {
		t.Errorf("the log names the meeting or its organiser: %s", logged.String())
	}
}

// reminderCalendar answers every calendar read with one Teams meeting at start.
func reminderCalendar(t *testing.T, start time.Time) (*msteams.Client, *atomic.Int32) {
	t.Helper()
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		_, _ = fmt.Fprintf(w, `{"value":[{"objectId":"AAMk1","subject":"Weekly sync","startTime":%q,"endTime":%q,"utcOffset":60.0,`+
			`"skypeTeamsMeetingUrl":"https://teams.microsoft.com/l/meetup-join/x","skypeTeamsDataObject":{"cid":"19:meeting_x@thread.v2"}}]}`,
			start.Format(time.RFC3339), start.Add(30*time.Minute).Format(time.RFC3339))
	}))
	t.Cleanup(srv.Close)
	c, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:me", AuthToken: "aad", Endpoints: msteams.Endpoints{MTBase: srv.URL}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	return c, &requests
}

func TestReminderIsPostedFromTheLastReadWithoutAnother(t *testing.T) {
	ctx := context.Background()
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	calendar, requests := reminderCalendar(t, start)
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", calendar)
	client.meetingNoticesCommand(ctx, "reminder 5")
	ok, due := client.calendarPass(ctx, true, start.Add(-20*time.Minute))
	if !ok || !due.Equal(start.Add(-5*time.Minute)) || len(bot.sent) != 0 {
		t.Fatalf("the read: ok %v, due %v, %d sent; want the reminder due 5 minutes before", ok, due, len(bot.sent))
	}
	client.calendarPass(ctx, false, due)
	if len(bot.sent) != 1 || requests.Load() != 1 {
		t.Errorf("at its time: %d sent after %d reads; want it posted from the last read", len(bot.sent), requests.Load())
	}
}

func TestUpcomingLoopWakesWhenANoticeIsDue(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	asked, fire := make(chan time.Duration), make(chan time.Time)
	after := func(d time.Duration) <-chan time.Time {
		asked <- d
		return fire
	}
	clock := calendarNow
	var reads []bool
	pass := func(_ context.Context, read bool) (bool, time.Time) {
		reads = append(reads, read)
		if len(reads) == 1 {
			return true, clock.Add(5 * time.Minute)
		}
		return true, time.Time{}
	}
	done := make(chan struct{})
	go func() {
		defer close(done)
		upcomingLoop(ctx, nil, nil, func() time.Time { return clock }, after, pass)
	}()
	for i, want := range []time.Duration{time.Minute, 5 * time.Minute, 55 * time.Minute} {
		got := <-asked
		if got != want {
			t.Errorf("wait %d = %v, want %v", i, got, want)
		}
		if i < 2 {
			clock = clock.Add(got)
			fire <- time.Time{}
		}
	}
	cancel()
	<-done
	if len(reads) != 2 || !reads[0] || reads[1] {
		t.Errorf("passes %v; want a read, then a due pass from the last read", reads)
	}
}

func TestAReminderNotPostedIsTriedAgainBeforeItsMeeting(t *testing.T) {
	ctx := context.Background()
	tc, bot := newNoticesConnector(t)
	client := newNoticesClient(tc, "login", nil)
	start := time.Date(2026, 11, 12, 9, 0, 0, 0, time.UTC)
	events := []msteams.CalendarEvent{reminderEvent("elsewhere", start)}
	client.UserLogin.User.ManagementRoom = ""
	if next := client.sendReminders(ctx, events, start.Add(-4*time.Minute), reminderLeadTest); !next.Equal(start.Add(-3 * time.Minute)) {
		t.Errorf("no room: next pass at %v, want a minute later", next)
	}
	client.UserLogin.User.ManagementRoom = managementRoomID
	bot.failSends = 1
	if next := client.sendReminders(ctx, events, start.Add(-3*time.Minute), reminderLeadTest); !next.Equal(start.Add(-2 * time.Minute)) {
		t.Errorf("send refused: next pass at %v, want a minute later", next)
	}
	if next := client.sendReminders(ctx, events, start.Add(-2*time.Minute), reminderLeadTest); len(bot.sent) != 1 || !next.IsZero() {
		t.Errorf("%d sent, next pass at %v; want the reminder posted on the retry and no pass after it", len(bot.sent), next)
	}
	bot.failSends = 1
	late := []msteams.CalendarEvent{reminderEvent("late", start)}
	if next := client.sendReminders(ctx, late, start.Add(-30*time.Second), reminderLeadTest); !next.IsZero() {
		t.Errorf("send refused under a minute before the start: next pass at %v, want none", next)
	}
	bot.failSends = 1
	both := []msteams.CalendarEvent{reminderEvent("retried", start), reminderEvent("later", start.Add(time.Hour))}
	if next := client.sendReminders(ctx, both, start.Add(-4*time.Minute), reminderLeadTest); !next.Equal(start.Add(-3 * time.Minute)) {
		t.Errorf("a retry and a later reminder: next pass at %v, want the retry", next)
	}
}
