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
	"testing"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

// Emoji built with a zero width joiner and with tag characters, which names may hold.
var (
	c15cCoder    = string([]rune{0x1F469, 0x200D, 0x1F4BB})
	c15cScotland = string([]rune{0x1F3F4, 0xE0067, 0xE0062, 0xE0073, 0xE0063, 0xE0074, 0xE007F})
)

func TestCallEndNoticesKeepTheStarterUntilTheNextStart(t *testing.T) {
	ctx := context.Background()
	client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != "📞 Call started by Alice Example" {
		t.Fatalf("start notice %q, want it named", got)
	}
	ended := &msteams.Message{ID: "1", ThreadID: "19:chat@thread.v2", MessageType: "Event/Call", Content: callEndXML}
	for i := range 2 {
		edit := client.messageEvent(msteams.Event{Type: msteams.EventTypeEditMessage, ThreadID: ended.ThreadID, Message: ended}, false)
		converted, err := edit.ConvertEditFunc(ctx, portal, nil, nil, edit.Data)
		if err != nil || converted.AddedParts == nil || converted.AddedParts.Parts[0].Content.Body != "📞 Call ended by Alice Example" {
			t.Errorf("edit %d into the end notice %+v (%v), want it named", i+1, converted, err)
		}
	}
	if got := liveNotice(ctx, t, client, portal, "ThreadActivity/CallEnded", ""); got != "📞 Call ended by Alice Example" {
		t.Errorf("a separate end notice after the edits %q, want it named", got)
	}
	// The call's live state ends; the next call's start, its live state unseen, forgets the earlier starter.
	client.syncLiveMeeting(ctx, portal, nil)
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != "📞 Call started" {
		t.Errorf("next start notice %q", got)
	}
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended" {
		t.Errorf("next end notice %q, want no name", got)
	}
}

func TestNamesWithBidiControlsCountAsUnknown(t *testing.T) {
	ctx := context.Background()
	for _, tc := range []struct {
		name  string
		named bool
	}{
		{"Alice" + string(rune(0x202E)) + "elpmaxE", false},
		{"Alice" + string(rune(0x2066)) + " Example", false},
		{"Alice" + string(rune(0x061C)) + " Example", false},
		{"Alice Example " + c15cCoder, true},
		{"Alice Example " + c15cScotland, true},
	} {
		client, portal := newStarterTestClient(t, map[string]string{aliceMRI: tc.name})
		showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
		wantNotice, wantOrganizer := "📞 Call started", ""
		if tc.named {
			wantNotice, wantOrganizer = wantNotice+" by "+tc.name, tc.name
		}
		if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != wantNotice {
			t.Errorf("%q: start notice %q, want %q", tc.name, got, wantNotice)
		}
		if got := organizerName(msteams.CalendarEvent{Organizer: tc.name}); got != wantOrganizer {
			t.Errorf("%q: organiser %q, want %q", tc.name, got, wantOrganizer)
		}
	}
}

func TestMeetingTitlesTurnBidiControlsIntoSpaces(t *testing.T) {
	for subject, want := range map[string]string{
		"Standup" + string(rune(0x202E)) + "gpj.exe": "Standup gpj.exe",
		"Plan" + string(rune(0x2067)) + "B":          "Plan B",
		"Review " + c15cCoder:                        "Review " + c15cCoder,
		"Trip " + c15cScotland:                       "Trip " + c15cScotland,
	} {
		if got := meetingTitle(msteams.CalendarEvent{Subject: subject}); got != want {
			t.Errorf("%q: title %q, want %q", subject, got, want)
		}
	}
}
