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
	"html"
	"regexp"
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

func TestRenderSwiftCardsEscapesMarkup(t *testing.T) {
	content := cardContent(t, map[string]any{
		"type": "AdaptiveCard",
		"body": []map[string]any{
			{"type": "TextBlock", "text": `<img src=x onerror=alert(1)> & "q" **<i>b</i>**`},
			{"type": "FactSet", "facts": []map[string]any{{"title": "<script>t</script>", "value": `**v** [<s>l</s>](https://example.com/?a=1&b="><x>)`}}},
		},
		"actions": []map[string]any{{"type": "Action.OpenUrl", "title": "<u>go</u>", "url": `https://example.com/?q="><svg>`}},
	})
	plain, htmlOut, ok := RenderSwiftCards(content)
	if !ok {
		t.Fatal("expected card to be rendered")
	}
	for _, want := range []string{
		`<p>&lt;img src=x onerror=alert(1)&gt; &amp; &#34;q&#34; <b>&lt;i&gt;b&lt;/i&gt;</b></p>`,
		`<p><b>&lt;script&gt;t&lt;/script&gt;:</b> <b>v</b> <a href="https://example.com/?a=1&amp;b=&#34;&gt;&lt;x&gt;">&lt;s&gt;l&lt;/s&gt;</a></p>`,
		`<a href="https://example.com/?q=&#34;&gt;&lt;svg&gt;">&lt;u&gt;go&lt;/u&gt;</a>`,
	} {
		if !strings.Contains(htmlOut, want) {
			t.Errorf("html missing %q:\n%s", want, htmlOut)
		}
	}
	checkCardHTML(t, htmlOut)
	if want := `<script>t</script>: v <s>l</s> (https://example.com/?a=1&b="><x>)`; !strings.Contains(plain, want) {
		t.Errorf("plain missing %q:\n%s", want, plain)
	}
}

func TestRenderSwiftCardsLinksWebAndMailOnly(t *testing.T) {
	content := cardContent(t, map[string]any{
		"type": "AdaptiveCard",
		"body": []map[string]any{{"type": "TextBlock",
			"text": "[mail](mailto:alice@example.com) [run](javascript:alert(1)) [web](https://example.com/a) [bold](https://example.com/**b**)"}},
		"actions": []map[string]any{
			{"type": "Action.OpenUrl", "title": "act-js", "url": "JavaScript:alert(1)"},
			{"type": "Action.OpenUrl", "title": "act-data", "url": "data:text/html,x"},
			{"type": "Action.OpenUrl", "title": "act-web", "url": "https://example.com/b"},
		},
	})
	plain, htmlOut, ok := RenderSwiftCards(content)
	if !ok {
		t.Fatal("expected card to be rendered")
	}
	for _, want := range []string{
		`<a href="mailto:alice@example.com">mail</a>`,
		`[run](javascript:alert(1))`,
		`<a href="https://example.com/a">web</a>`,
		`[bold](https://example.com/<b>b</b>)`,
		`<a href="https://example.com/b">act-web</a>`,
	} {
		if !strings.Contains(htmlOut, want) {
			t.Errorf("html missing %q:\n%s", want, htmlOut)
		}
	}
	checkCardHTML(t, htmlOut)
	for _, gone := range []string{"act-js", "act-data"} {
		if strings.Contains(plain, gone) || strings.Contains(htmlOut, gone) {
			t.Errorf("action %s has no web or mail URL but was rendered", gone)
		}
	}
}

func FuzzRenderSwiftCards(f *testing.F) {
	for _, activity := range []string{
		`{"attachments":[{"content":{"body":[{"type":"Container","items":[{"type":"ColumnSet","columns":[{"items":[{"type":"TextBlock","text":"**a** [b](https://example.com/c)","weight":"bolder"}]}]}]}],"actions":[{"type":"Action.OpenUrl","title":"t","url":"https://example.com"}]}}]}`,
		`{"attachments":[{"content":{"body":[{"type":"FactSet","facts":[{"title":"<t>","value":"[x](javascript:y)"}]}]}}]}`,
		`{"attachments":[{"content":{"body":[{"type":"Container","items":7}]}},{"content":null}]}`,
		`{"attachments":[{"content":{"body":[{"type":"TextBlock","text":"<span a>[c](https://example.com/**d**)</span>"}]}}]}`,
	} {
		f.Add([]byte(activity), "")
	}
	f.Add([]byte("{"), `<URIObject type="SWIFT.1"><Swift b64="!!!" /></URIObject>`)
	f.Fuzz(func(t *testing.T, activity []byte, content string) {
		for _, c := range []string{content, swiftContent(activity)} {
			plain, htmlOut, ok := RenderSwiftCards(c)
			if !ok && (plain != "" || htmlOut != "") {
				t.Errorf("no card rendered, but text returned: %q %q", plain, htmlOut)
			}
			checkCardHTML(t, htmlOut)
		}
	})
}

func swiftContent(activity []byte) string {
	return `<URIObject type="SWIFT.1"><Swift b64="` + base64.StdEncoding.EncodeToString(activity) + `" /></URIObject>`
}

var cardTag = regexp.MustCompile(`</?[pb]>|<br>|</a>|<a href="([^"<>]*)">`)

// checkCardHTML fails unless every <, > and " belongs to a tag the renderer writes, each href a linkable URL.
func checkCardHTML(t *testing.T, htmlOut string) {
	t.Helper()
	for _, m := range cardTag.FindAllStringSubmatch(htmlOut, -1) {
		if m[1] != "" && !linkable(html.UnescapeString(m[1])) {
			t.Errorf("href %q is no web or mail link", m[1])
		}
	}
	if rest := cardTag.ReplaceAllString(htmlOut, ""); strings.ContainsAny(rest, `<>"`) {
		t.Errorf("html holds markup beyond the card's own tags:\n%s", htmlOut)
	}
}
