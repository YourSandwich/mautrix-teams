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
	"strings"
	"testing"
)

func TestCardLinksFollowTheSpecSchemes(t *testing.T) {
	content := cardContent(t, map[string]any{
		"type": "AdaptiveCard",
		"body": []map[string]any{{"type": "TextBlock",
			"text": "[get](ftp://example.org/f) [seed](magnet:?xt=urn:btih:00) [run](VBScript:msgbox(1)) [open](file:///etc/passwd)"}},
		"actions": []map[string]any{
			{"type": "Action.OpenUrl", "title": "act-ftp", "url": "FTP://example.org/g"},
			{"type": "Action.OpenUrl", "title": "act-magnet", "url": "magnet:?xt=urn:btih:01"},
			{"type": "Action.OpenUrl", "title": "act-vbs", "url": "vbscript:msgbox(1)"},
			{"type": "Action.OpenUrl", "title": "act-file", "url": "file:///etc/passwd"},
		},
	})
	plain, htmlOut, ok := RenderSwiftCards(content)
	if !ok {
		t.Fatal("expected card to be rendered")
	}
	for _, want := range []string{
		`<a href="ftp://example.org/f">get</a>`,
		`<a href="magnet:?xt=urn:btih:00">seed</a>`,
		`[run](VBScript:msgbox(1))`,
		`[open](file:///etc/passwd)`,
		`<a href="FTP://example.org/g">act-ftp</a>`,
		`<a href="magnet:?xt=urn:btih:01">act-magnet</a>`,
	} {
		if !strings.Contains(htmlOut, want) {
			t.Errorf("html missing %q:\n%s", want, htmlOut)
		}
	}
	checkCardHTML(t, htmlOut)
	for _, gone := range []string{"act-vbs", "act-file"} {
		if strings.Contains(plain, gone) || strings.Contains(htmlOut, gone) {
			t.Errorf("action %s has no address the spec allows but was rendered", gone)
		}
	}
}
