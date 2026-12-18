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
	"encoding/base64"
	"strings"
	"testing"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

func s9Swift(activity string) string {
	return `<URIObject type="SWIFT.1"><Swift b64="` + base64.StdEncoding.EncodeToString([]byte(activity)) + `" /></URIObject>`
}

func TestUnreadableCardKeepsTheMessage(t *testing.T) {
	client, _ := newEmojiTestClient(t, "", "")
	const line = "Card: open it in Teams to see it"
	for _, tc := range []struct {
		name, content string
		cards         any
		want          string
	}{
		{"a SWIFT card whose content is no object", s9Swift(`{"attachments":[{"content":"text"}]}`), nil, line},
		{"a SWIFT activity that is no JSON", s9Swift("not json"), nil, line},
		{"a properties.cards entry whose content is no object", "", `[{"content":"text"}]`, line},
		{"a properties.cards that is no list", "", `{"content":{"body":[]}}`, line},
		{"text beside an unreadable card", "<p>see this</p>", []any{map[string]any{"content": 1.0}}, "see this\n\n" + line},
		{"an empty properties.cards", "<p>see this</p>", "[]", "see this"},
	} {
		t.Run(tc.name, func(t *testing.T) {
			out, err := client.convertIncomingMessage(context.Background(), nil, nil, &msteams.Message{ID: "1",
				ThreadID: "19:chat@thread.v2", MessageType: "RichText/Html", Content: tc.content,
				Properties: map[string]any{"cards": tc.cards}})
			if err != nil || len(out.Parts) != 1 {
				t.Fatalf("converted %+v, %v; want one part", out, err)
			}
			got := out.Parts[0].Content
			if got.Body != tc.want || strings.Contains(tc.want, line) != strings.Contains(got.FormattedBody, "<b>Card:</b>") {
				t.Errorf("body %q, formatted %q; want %q", got.Body, got.FormattedBody, tc.want)
			}
		})
	}
}
