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
	"encoding/base64"
	"encoding/json"
	"strings"
	"testing"
)

// Fixture mirrors a real captured RichText/Media_Card message (URIObject with
// base64 Swift attachment containing an AdaptiveCard).
func cardContent(t *testing.T, card map[string]any) string {
	t.Helper()
	activity := map[string]any{
		"attachments": []map[string]any{{"content": card}},
	}
	raw, err := json.Marshal(activity)
	if err != nil {
		t.Fatal(err)
	}
	return `<URIObject type="SWIFT.1" url_thumbnail="https://urlp.asm.skype.com/x">Card - access it on ` +
		`<a href="https://go.skype.com/cards.unsupported">https://go.skype.com/cards.unsupported</a>. <Title>Card</Title>` +
		`<Swift b64="` + base64.StdEncoding.EncodeToString(raw) + `" /><Description /></URIObject>`
}

func TestRenderSwiftCards(t *testing.T) {
	content := cardContent(t, map[string]any{
		"type": "AdaptiveCard",
		"body": []map[string]any{
			{"type": "TextBlock", "text": "✅ Release 7.03: all green", "weight": "bolder", "wrap": true},
			{"type": "TextBlock", "text": "Release **7.03** is out. Thanks\nteam!", "wrap": true},
			{"type": "TextBlock", "text": `<span contenteditable="false" itemscope="" itemtype="http://schema.skype.com/Mention" itemid="0">Alice Example</span>, release lead`, "wrap": true},
			{"type": "FactSet", "facts": []map[string]any{{"title": "Env", "value": "prod"}}},
			{"type": "Container", "items": []map[string]any{{"type": "TextBlock", "text": "nested item"}}},
		},
		"actions": []map[string]any{{"type": "Action.OpenUrl", "title": "Open release 7.03", "url": "https://example.com/release"}},
	})
	plain, htmlOut, ok := RenderSwiftCards(content)
	if !ok {
		t.Fatal("expected card to be rendered")
	}
	if strings.Contains(plain, "cards.unsupported") {
		t.Error("fallback text should be replaced")
	}
	for _, want := range []string{
		"✅ Release 7.03: all green",
		"Release 7.03 is out",
		"Alice Example, release lead",
		"Env: prod",
		"nested item",
		"Open release 7.03: https://example.com/release",
	} {
		if !strings.Contains(plain, want) {
			t.Errorf("plain missing %q:\n%s", want, plain)
		}
	}
	for _, want := range []string{
		"<b>✅ Release 7.03: all green</b>",
		"Release <b>7.03</b> is out. Thanks<br>team!",
		"Alice Example, release lead",
		`<a href="https://example.com/release">Open release 7.03</a>`,
	} {
		if !strings.Contains(htmlOut, want) {
			t.Errorf("html missing %q:\n%s", want, htmlOut)
		}
	}
	if strings.Contains(htmlOut, "itemtype=") {
		t.Error("mention span markup should not leak into html")
	}
}

func TestRenderSwiftCardsNoCard(t *testing.T) {
	if _, _, ok := RenderSwiftCards("<p>plain message</p>"); ok {
		t.Error("plain content should not be treated as a card")
	}
	if _, _, ok := RenderSwiftCards(`<URIObject type="SWIFT.1"><Swift b64="!!!notbase64!!!" /></URIObject>`); ok {
		t.Error("undecodable card should not render")
	}
}
