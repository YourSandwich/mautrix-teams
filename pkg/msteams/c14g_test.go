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

import "testing"

func TestLoggableBodyHidesControlAndBidiCharacters(t *testing.T) {
	var in, want []rune
	for _, r := range []rune{0x202E, 0x202A, 0x2066, 0x2069, 0x061C, 0x200E, 0x200F, '\n', 0x00, 0x7F, 0x85} {
		in = append(in, 'x', r)
		want = append(want, 'x', '?')
	}
	if got := loggableBody([]byte(string(in))); got != string(want) {
		t.Errorf("%q\n got %q\nwant %q", string(in), got, string(want))
	}
	coder := string([]rune{0x1F469, 0x200D, 0x1F4BB})
	scotland := string([]rune{0x1F3F4, 0xE0067, 0xE0062, 0xE0073, 0xE0063, 0xE0074, 0xE007F})
	for _, kept := range []string{coder, scotland, string([]rune{'a', 0x00AD, 'b', 0x200C, 'c', 0xFE0F})} {
		if got := loggableBody([]byte(kept)); got != kept {
			t.Errorf("%q became %q", kept, got)
		}
	}
}
