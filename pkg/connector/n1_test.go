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
	"reflect"
	"testing"

	"go.mau.fi/util/ptr"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const n1SelfMRI = "8:orgid:00000000-0000-0000-0000-0000000000aa"

var n1Threads = []struct {
	threadID string
	roomType database.RoomType
	extra    map[string]any
}{
	{"8:orgid:00000000-0000-0000-0000-0000000000bb", database.RoomTypeDM, map[string]any{"is_direct": true}},
	{"19:group@thread.v2", database.RoomTypeGroupDM, nil},
	{"19:channel@thread.tacv2", database.RoomTypeDefault, nil},
}

// n1Members is the member map bridgev2 works on: MemberMap, or the deprecated
// Members slice keyed by sender the way bridgev2's memberListToMap does.
func n1Members(list *bridgev2.ChatMemberList) bridgev2.ChatMemberMap {
	if list.MemberMap != nil || list.Members == nil {
		return list.MemberMap
	}
	out := bridgev2.ChatMemberMap{}
	for _, member := range list.Members {
		out[member.Sender] = member
	}
	return out
}

func TestMinimalChatInfoKeepsItsSelfMember(t *testing.T) {
	client := &TeamsClient{UserMRI: n1SelfMRI}
	self := teamsid.MakeUserID(n1SelfMRI)
	for _, tc := range n1Threads {
		info := client.minimalChatInfo(&bridgev2.Portal{Portal: &database.Portal{}}, tc.threadID)
		if info.Type == nil || *info.Type != tc.roomType {
			t.Errorf("%s: room type %v, want %v", tc.threadID, info.Type, tc.roomType)
		}
		if info.Members == nil {
			t.Fatalf("%s: no member list", tc.threadID)
		}
		if info.Members.IsFull {
			t.Errorf("%s: member list marked full", tc.threadID)
		}
		want := bridgev2.ChatMemberMap{self: {
			EventSender:      bridgev2.EventSender{IsFromMe: true, Sender: self},
			Membership:       event.MembershipJoin,
			PowerLevel:       ptr.Ptr(50),
			MemberEventExtra: tc.extra,
		}}
		if got := n1Members(info.Members); !reflect.DeepEqual(got, want) {
			t.Errorf("%s: members %#v, want %#v", tc.threadID, got, want)
		}
	}
}

func TestMinimalChatInfoUsesMemberMap(t *testing.T) {
	client := &TeamsClient{UserMRI: n1SelfMRI}
	for _, tc := range n1Threads {
		info := client.minimalChatInfo(&bridgev2.Portal{Portal: &database.Portal{}}, tc.threadID)
		if info.Members == nil || info.Members.Members != nil || info.Members.MemberMap == nil {
			t.Errorf("%s: the member list does not come as MemberMap alone", tc.threadID)
		}
	}
}
