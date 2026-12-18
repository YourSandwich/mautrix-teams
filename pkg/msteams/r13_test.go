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
package msteams

import (
	"fmt"
	"testing"
)

func TestR13IncomingMentionEntriesAreMatchedByTheirItemID(t *testing.T) {
	for _, tc := range []struct {
		name, mentions string
		want           []string
	}{
		{"listed out of order, itemid as a string and a number",
			`[{"itemid":"2","mri":"8:orgid:carol"},{"itemid":0,"mri":"8:orgid:alice"},{"itemid":"1","mri":"8:orgid:bob"}]`,
			[]string{"8:orgid:alice", "8:orgid:bob", "8:orgid:carol"}},
		{"a gap stays empty", `[{"itemid":"0","mri":"8:orgid:alice"},{"itemid":"2","mri":"8:orgid:carol"}]`,
			[]string{"8:orgid:alice", "", "8:orgid:carol"}},
		{"no itemid keeps the place in the list", `[{"mri":"8:orgid:alice"},{"itemid":null,"mri":"8:orgid:bob"}]`,
			[]string{"8:orgid:alice", "8:orgid:bob"}},
		{"an itemid no span can name is dropped",
			`[{"itemid":"0","mri":"8:orgid:alice"},{"itemid":"x","mri":"8:orgid:mallory"},{"itemid":"-1","mri":"8:orgid:mallory"},` +
				`{"itemid":"1024","mri":"8:orgid:mallory"},{"itemid":"99999999999999999999","mri":"8:orgid:mallory"}]`,
			[]string{"8:orgid:alice"}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			var got []string
			for _, m := range parsePropertiesMentions(map[string]any{"mentions": tc.mentions}) {
				got = append(got, m.UserID)
			}
			if fmt.Sprint(got) != fmt.Sprint(tc.want) {
				t.Errorf("mentions %q; want %q", got, tc.want)
			}
		})
	}
}
