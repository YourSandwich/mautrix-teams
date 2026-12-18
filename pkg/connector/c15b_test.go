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
	"testing"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

func TestC15bJoinLinkIsUnescapedExactlyOnce(t *testing.T) {
	const join = "https://teams.microsoft.com/l/meetup-join/19%3ameeting%40thread.v2/0"
	for _, tc := range []struct{ name, inContent, plain, href string }{
		{"an & in the query", join + "?context=%7b%7d&amp;btype=a", join + "?context=%7b%7d&btype=a", join + "?context=%7b%7d&amp;btype=a"},
		{"the text &amp; in a value", join + "?note=a&amp;amp;b", join + "?note=a&amp;b", join + "?note=a&amp;amp;b"},
	} {
		plain, formatted := formatCallNotice(&msteams.Message{MessageType: "ThreadActivity/CallStarted", Content: "<p>" + tc.inContent + "</p>"}, "")
		if want := "📞 Call started - join: " + tc.plain; plain != want {
			t.Errorf("%s: plain %q, want %q", tc.name, plain, want)
		}
		if want := `📞 Call started - <a href="` + tc.href + `">Join in Teams</a>`; formatted != want {
			t.Errorf("%s: formatted %q, want %q", tc.name, formatted, want)
		}
	}
}
