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
	"unicode/utf8"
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
	f.Add([]byte(propertyCards), `[{"content":{"actions":[{"type":"Action.OpenUrl","url":"https://example.com"}],"images":[{"url":"x"}]}}]`)
	f.Fuzz(func(t *testing.T, activity []byte, content string) {
		check := func(plain, htmlOut string, ok bool) {
			if !ok && (plain != "" || htmlOut != "") {
				t.Errorf("no card rendered, but text returned: %q %q", plain, htmlOut)
			}
			if ok && strings.TrimSpace(plain) == "" {
				t.Errorf("a card rendered as an empty message: %q", htmlOut)
			}
			checkCardHTML(t, htmlOut)
		}
		for _, c := range []string{content, swiftContent(activity)} {
			check(RenderSwiftCards(c))
		}
		check(RenderPropertyCards(string(activity)))
		check(RenderPropertyCards(content))
	})
}

// swiftCard is a SWIFT message of one card given as JSON text, so its keys keep their order.
func swiftCard(card string) string {
	return swiftContent([]byte(`{"attachments":[{"contentType":"application/vnd.microsoft.card.adaptive","content":` + card + `}]}`))
}

func TestCardWithNoRenderedBlockShowsAsACardLine(t *testing.T) {
	for _, tc := range []struct{ name, card, plain, html string }{
		{"a picture alone", `{"type":"AdaptiveCard","body":[{"type":"Image","url":"https://example.com/chart.png","altText":"Build chart"}]}`,
			"Card: Build chart\n\n🔗 https://example.com/chart.png",
			`<p><b>Card:</b> Build chart</p><p>🔗 <a href="https://example.com/chart.png">https://example.com/chart.png</a></p>`},
		{"a hero card in document order, its own action as its link",
			`{"title":"Weekly report","subtitle":"Week 46","text":"All teams on track","images":[{"url":"https://example.com/i.png"}],` +
				`"actions":[{"type":"Action.OpenUrl","title":"Open report","url":"https://example.com/r"}]}`,
			"Card: Weekly report - Week 46 - All teams on track\n\n🔗 Open report: https://example.com/r",
			`<p><b>Card:</b> Weekly report - Week 46 - All teams on track</p><p>🔗 <a href="https://example.com/r">Open report</a></p>`},
		{"the first web link, past one that is not",
			`{"body":[{"type":"RichTextBlock","inlines":[{"type":"TextRun","text":"Table of builds"}]},{"type":"Image","url":"javascript:alert(1)"},` +
				`{"type":"Table","rows":[{"cells":[{"items":[{"type":"Image","url":"https://example.com/b.png"}]}]}]},{"type":"Image","url":"https://example.com/c.png"}]}`,
			"Card: Table of builds\n\n🔗 https://example.com/b.png",
			`<p><b>Card:</b> Table of builds</p><p>🔗 <a href="https://example.com/b.png">https://example.com/b.png</a></p>`},
		{"actions inside the body are its texts and link",
			`{"body":[{"type":"ActionSet","actions":[{"type":"Action.OpenUrl","title":"Open the build","url":"https://example.com/build"}]}]}`,
			"Card: Open the build\n\n🔗 https://example.com/build",
			`<p><b>Card:</b> Open the build</p><p>🔗 <a href="https://example.com/build">https://example.com/build</a></p>`},
		{"nothing to show", `{"body":[{"type":"Image","url":"javascript:alert(1)"}],"actions":[{"type":"Action.Submit","title":"Send"}]}`,
			"Card: open it in Teams to see it", `<p><b>Card:</b> open it in Teams to see it</p>`},
		{"a body that is no list", `{"body":"x","title":"Poll"}`, "Card: Poll", `<p><b>Card:</b> Poll</p>`},
		{"keys after the card's own actions", `{"actions":[{"type":"Action.Submit","title":"Send"}],"title":"Vote"}`, "Card: Vote", `<p><b>Card:</b> Vote</p>`},
		{"blank blocks", `{"body":[{"type":"TextBlock","text":" "}],"altText":"Chart"}`, "Card: Chart", `<p><b>Card:</b> Chart</p>`},
	} {
		plain, htmlOut, ok := RenderSwiftCards(swiftCard(tc.card))
		if !ok || plain != tc.plain || htmlOut != tc.html {
			t.Errorf("%s: %v\n%q\n%q\nwant\n%q\n%q", tc.name, ok, plain, htmlOut, tc.plain, tc.html)
		}
	}
}

func TestCardLineIsShortAndEscaped(t *testing.T) {
	plain, htmlOut, _ := RenderSwiftCards(swiftCard(`{"body":[{"type":"RichTextBlock","inlines":[` +
		`{"text":"<script>a</script>"},{"text":"b"},{"text":"c"},{"text":"d"},{"text":"e"}]}],"images":[{"url":"https://example.com/?q=\"><svg>"}]}`))
	if want := "Card: <script>a</script> - b - c - d\n\n🔗 https://example.com/?q=\"><svg>"; plain != want {
		t.Errorf("plain %q, want %q", plain, want)
	}
	if want := `<p><b>Card:</b> &lt;script&gt;a&lt;/script&gt; - b - c - d</p>` +
		`<p>🔗 <a href="https://example.com/?q=&#34;&gt;&lt;svg&gt;">https://example.com/?q=&#34;&gt;&lt;svg&gt;</a></p>`; htmlOut != want {
		t.Errorf("html %q, want %q", htmlOut, want)
	}
	checkCardHTML(t, htmlOut)
	texts, _ := cardTexts(json.RawMessage(`{"a":{"text":"` + strings.Repeat("x", 301) + `"},"b":[{"text":"` + strings.Repeat("é", 300) + `"}]}`))
	if len(texts) != 2 || len(texts[0])+len(texts[1]) > maxCardTextBytes+len("…") || !strings.HasSuffix(texts[1], "é…") || !utf8.ValidString(texts[1]) {
		t.Errorf("texts over the cap: %d texts, %d bytes", len(texts), len(strings.Join(texts, "")))
	}
}

// nestedCard is a card whose body holds "outer", then Containers and ColumnSets in turn around a TextBlock "inner"
// whose depth is depth, the body's being 1.
func nestedCard(depth int) string {
	var b strings.Builder
	b.WriteString(`{"body":[{"type":"TextBlock","text":"outer"},`)
	var closers []string
	for level := 2; level <= depth; level++ {
		if level%2 == 0 {
			b.WriteString(`{"type":"Container","items":[`)
			closers = append(closers, `]}`)
		} else {
			b.WriteString(`{"type":"ColumnSet","columns":[{"items":[`)
			closers = append(closers, `]}]}`)
		}
	}
	b.WriteString(`{"type":"TextBlock","text":"inner"}`)
	for i := len(closers) - 1; i >= 0; i-- {
		b.WriteString(closers[i])
	}
	b.WriteString(`]}`)
	return b.String()
}

func TestCardNestedPastTheCapShowsAsACardLine(t *testing.T) {
	for _, tc := range []struct {
		depth int
		plain string
	}{{maxCardDepth, "outer\ninner"}, {maxCardDepth + 1, "Card: outer - inner"}, {2000, "Card: outer - inner"}} {
		if plain, _, ok := RenderSwiftCards(swiftCard(nestedCard(tc.depth))); !ok || plain != tc.plain {
			t.Errorf("depth %d: %v %q, want %q", tc.depth, ok, plain, tc.plain)
		}
	}
}

func TestCardDepthCapBoundsTheWork(t *testing.T) {
	var card map[string]json.RawMessage
	if err := json.Unmarshal([]byte(nestedCard(2000)), &card); err != nil {
		t.Fatal(err)
	}
	var w cardBlocks
	if w.render(rawList(card["body"]), 1) || w.parsed == 0 || w.parsed > 2*maxCardDepth*len(card["body"]) {
		t.Errorf("a card 2000 levels deep: %d bytes parsed for a body of %d, at most %d levels' worth wanted",
			w.parsed, len(card["body"]), maxCardDepth)
	}
}

func TestCardsThatAreNoCard(t *testing.T) {
	deep := `{"body":` + strings.Repeat("[", 5000) + strings.Repeat("]", 5000) + `}`
	plain, _, ok := RenderSwiftCards(swiftCard(deep))
	if !ok || plain != "Card: open it in Teams to see it" {
		t.Errorf("deeply nested card: %v %q", ok, plain)
	}
	for name, activity := range map[string]string{
		"null content":    `{"attachments":[{"content":null}]}`,
		"no content":      `{"attachments":[{"contentType":"application/vnd.microsoft.card.adaptive"}]}`,
		"a string":        `{"attachments":[{"content":"{\"body\":[]}"}]}`,
		"cut-off content": `{"attachments":[{"content":{"body":[`,
	} {
		if plain, htmlOut, ok := RenderSwiftCards(swiftContent([]byte(activity))); ok {
			t.Errorf("%s: rendered %q %q", name, plain, htmlOut)
		}
	}
}

// propertyCards is properties.cards in the shape purple-teams and rusty-teams read: JSON text of a list of entries.
const propertyCards = `[{"cardClientId":"c1","appId":"app","contentType":"application/vnd.microsoft.card.adaptive",` +
	`"content":{"type":"AdaptiveCard","body":[{"type":"TextBlock","text":"Meeting notes are ready"}]}}]`

func TestRenderPropertyCards(t *testing.T) {
	var list any
	if err := json.Unmarshal([]byte(propertyCards), &list); err != nil {
		t.Fatal(err)
	}
	for name, cards := range map[string]any{"JSON text": propertyCards, "a list": list} {
		if plain, htmlOut, ok := RenderPropertyCards(cards); !ok || plain != "Meeting notes are ready" || htmlOut != "<p>Meeting notes are ready</p>" {
			t.Errorf("%s: %v %q %q", name, ok, plain, htmlOut)
		}
	}
	for _, none := range []any{nil, "", "[]", []any{}, 1.0, `[{"contentType":`, `[{"cardClientId":"c1"}]`, `{"content":{"body":[]}}`} {
		if plain, htmlOut, ok := RenderPropertyCards(none); ok {
			t.Errorf("%#v: rendered %q %q", none, plain, htmlOut)
		}
	}
}

func swiftContent(activity []byte) string {
	return `<URIObject type="SWIFT.1"><Swift b64="` + base64.StdEncoding.EncodeToString(activity) + `" /></URIObject>`
}

var cardTag = regexp.MustCompile(`</?[pb]>|<br>|</a>|<a href="([^"<>]*)">`)

// checkCardHTML fails unless every <, > and " belongs to a tag the renderer writes, each href one the spec allows.
func checkCardHTML(t *testing.T, htmlOut string) {
	t.Helper()
	for _, m := range cardTag.FindAllStringSubmatch(htmlOut, -1) {
		if m[1] != "" && !specLink(html.UnescapeString(m[1])) {
			t.Errorf("href %q is no link the spec allows", m[1])
		}
	}
	if rest := cardTag.ReplaceAllString(htmlOut, ""); strings.ContainsAny(rest, `<>"`) {
		t.Errorf("html holds markup beyond the card's own tags:\n%s", htmlOut)
	}
}
