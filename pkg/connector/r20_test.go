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
	"slices"
	"strings"
	"testing"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

type presenceCalls []string

func (c *presenceCalls) read(result []msteams.Presence, err error) func(context.Context, []string) ([]msteams.Presence, error) {
	return func(_ context.Context, mris []string) ([]msteams.Presence, error) {
		*c = append(*c, "read "+strings.Join(mris, ","))
		return result, err
	}
}

func (c *presenceCalls) apply(_ context.Context, p *msteams.Presence) {
	*c = append(*c, "apply "+p.MRI+" "+p.Availability)
}

func (c *presenceCalls) subscribe(_ context.Context, mris []string) error {
	*c = append(*c, "subscribe "+strings.Join(mris, ","))
	return nil
}

func TestR20PresenceIsReadBeforeTheSubscription(t *testing.T) {
	var calls presenceCalls
	current := []msteams.Presence{{MRI: "8:orgid:a", Availability: "Busy"}, {MRI: "8:orgid:b", Availability: "Away"}}
	readThenSubscribe(context.Background(), []string{"8:orgid:a", "8:orgid:b"}, calls.read(current, nil), calls.apply, calls.subscribe)
	want := []string{"read 8:orgid:a,8:orgid:b", "apply 8:orgid:a Busy", "apply 8:orgid:b Away", "subscribe 8:orgid:a,8:orgid:b"}
	if !slices.Equal(calls, want) {
		t.Errorf("calls %q, want %q", calls, want)
	}
}

func TestR20FailedPresenceReadStillSubscribes(t *testing.T) {
	var calls presenceCalls
	readThenSubscribe(context.Background(), []string{"8:orgid:a"}, calls.read(nil, errors.New("presence read: 500 busy")), calls.apply, calls.subscribe)
	want := []string{"read 8:orgid:a", "subscribe 8:orgid:a"}
	if !slices.Equal(calls, want) {
		t.Errorf("calls %q, want %q", calls, want)
	}
}

func TestR20PresenceIDsAreTheDirectChatPartners(t *testing.T) {
	me := "8:orgid:me"
	chats := []msteams.Chat{
		{Type: msteams.ChatType1on1, Members: []msteams.Member{{MRI: me}, {MRI: "8:orgid:a"}}},
		{Type: msteams.ChatTypeGroup, Members: []msteams.Member{{MRI: me}, {MRI: "8:orgid:g"}}},
		{Type: msteams.ChatTypeMeeting, Members: []msteams.Member{{MRI: "8:orgid:m"}}},
		{Type: msteams.ChatType1on1, Members: []msteams.Member{{MRI: me}, {MRI: "8:live:x"}}},
		{Type: msteams.ChatType1on1, Members: []msteams.Member{{MRI: me}, {MRI: "28:bot"}, {MRI: "8:orgid:b"}}},
	}
	if got, want := presenceMRIs(chats, me), []string{"8:orgid:a", "8:orgid:b"}; !slices.Equal(got, want) {
		t.Errorf("ids %q, want %q", got, want)
	}
}
