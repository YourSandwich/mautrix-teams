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
	"bytes"
	"encoding/base64"
	"encoding/json"
	"html"
	"net/url"
	"regexp"
	"strings"
	"unicode/utf8"
)

var swiftCardRe = regexp.MustCompile(`(?s)<URIObject type="SWIFT\.1"[^>]*>.*?<Swift b64="([^"]+)"`)
var mentionSpanRe = regexp.MustCompile(`(?s)<span[^>]*>(.*?)</span>`)
var boldRe = regexp.MustCompile(`\*\*([^*]+)\*\*`)
var mdLinkRe = regexp.MustCompile(`\[([^\]]+)\]\(([^)]+)\)`)

// cardEntry is one card of a message, as SWIFT attachments and properties.cards both carry it.
type cardEntry struct {
	Content json.RawMessage `json:"content"`
}

// RenderSwiftCards renders a message's SWIFT.1 Adaptive Cards as plain text and HTML; ok is false without one.
func RenderSwiftCards(content string) (plain, htmlOut string, ok bool) {
	var cards []cardEntry
	for _, m := range swiftCardRe.FindAllStringSubmatch(content, -1) {
		raw, err := base64.StdEncoding.DecodeString(m[1])
		if err != nil {
			continue
		}
		var activity struct {
			Attachments []cardEntry `json:"attachments"`
		}
		if json.Unmarshal(raw, &activity) == nil {
			cards = append(cards, activity.Attachments...)
		}
	}
	return renderCards(cards)
}

// RenderPropertyCards renders a message's properties.cards, the JSON text of a list of cards or the list itself, as
// plain text and HTML; ok is false without a card.
func RenderPropertyCards(v any) (plain, htmlOut string, ok bool) {
	text, isText := v.(string)
	if !isText {
		raw, err := json.Marshal(v)
		if err != nil {
			return "", "", false
		}
		text = string(raw)
	}
	var cards []cardEntry
	if json.Unmarshal([]byte(text), &cards) != nil {
		return "", "", false
	}
	return renderCards(cards)
}

// renderCards renders each card's blocks and links; a card with no rendered block, or nested past maxCardDepth,
// shows as a line naming it a card, with the texts and the link it holds, so a card is never an empty message.
func renderCards(cards []cardEntry) (plain, htmlOut string, ok bool) {
	var p, h strings.Builder
	for _, c := range cards {
		var card map[string]json.RawMessage
		if json.Unmarshal(c.Content, &card) != nil || card == nil {
			continue
		}
		var w cardBlocks
		shallow := w.render(rawList(card["body"]), 1)
		fallback := !shallow || strings.TrimSpace(w.p.String()) == ""
		link := ""
		if fallback {
			var texts []string
			texts, link = cardTexts(c.Content)
			w.p.Reset()
			w.h.Reset()
			writeCardFallback(texts, &w.p, &w.h)
		}
		linked := renderCardActions(card["actions"], &w.p, &w.h)
		if fallback && !linked && link != "" {
			w.p.WriteString("\n🔗 " + link + "\n")
			w.h.WriteString(`<p>🔗 <a href="` + html.EscapeString(link) + `">` + html.EscapeString(link) + `</a></p>`)
		}
		p.WriteString(w.p.String())
		h.WriteString(w.h.String())
		ok = true
	}
	if !ok {
		return "", "", false
	}
	return strings.Trim(p.String(), "\n"), strings.Trim(h.String(), "\n"), true
}

// renderCardActions writes a card's web and mail links and reports whether it wrote one.
func renderCardActions(raw json.RawMessage, p, h *strings.Builder) bool {
	var actions []struct {
		Type  string `json:"type"`
		Title string `json:"title"`
		URL   string `json:"url"`
	}
	if json.Unmarshal(raw, &actions) != nil {
		return false
	}
	linked := false
	for _, a := range actions {
		if a.Type != "Action.OpenUrl" || !linkable(a.URL) {
			continue
		}
		title := a.Title
		if title == "" {
			title = a.URL
		}
		p.WriteString("\n🔗 " + title + ": " + a.URL + "\n")
		h.WriteString(`<p>🔗 <a href="` + html.EscapeString(a.URL) + `">` + html.EscapeString(title) + `</a></p>`)
		linked = true
	}
	return linked
}

const (
	cardFallbackHeading = "Card:"
	cardFallbackEmpty   = "open it in Teams to see it"
	maxCardTexts        = 4
	maxCardTextBytes    = 500
)

func writeCardFallback(texts []string, p, h *strings.Builder) {
	if len(texts) == 0 {
		p.WriteString(cardFallbackHeading + " " + cardFallbackEmpty + "\n")
		h.WriteString("<p><b>" + cardFallbackHeading + "</b> " + cardFallbackEmpty + "</p>")
		return
	}
	plain, markup := make([]string, len(texts)), make([]string, len(texts))
	for i, text := range texts {
		plain[i], markup[i] = cardTextPlain(text), cardTextHTML(text)
	}
	p.WriteString(cardFallbackHeading + " " + strings.Join(plain, " - ") + "\n")
	h.WriteString("<p><b>" + cardFallbackHeading + "</b> " + strings.Join(markup, " - ") + "</p>")
}

// cardTexts reads a card's texts and its first web or mail link in document order, leaving out the card's own
// actions, which render as links: at most maxCardTexts texts of maxCardTextBytes together, the last cut on a rune
// boundary. One pass over the tokens; the decoder matches the delimiters and bounds the nesting.
func cardTexts(raw json.RawMessage) (texts []string, link string) {
	type frame struct {
		object, wantKey bool
		key             string
	}
	var stack []frame
	room := maxCardTextBytes
	take := func(key, s string) {
		switch key {
		case "text", "title", "subtitle", "altText":
			if s = strings.TrimSpace(s); s == "" || len(texts) == maxCardTexts || room == 0 {
				return
			}
			if len(s) > room {
				cut := room
				for cut > 0 && !utf8.RuneStart(s[cut]) {
					cut--
				}
				s, room = s[:cut]+"…", 0
			} else {
				room -= len(s)
			}
			texts = append(texts, s)
		case "url":
			if link == "" && linkable(s) {
				link = s
			}
		}
	}
	dec := json.NewDecoder(bytes.NewReader(raw))
	for (len(texts) < maxCardTexts && room > 0) || link == "" {
		tok, err := dec.Token()
		if err != nil {
			break
		}
		top := len(stack) - 1
		if key, isKey := tok.(string); isKey && top >= 0 && stack[top].wantKey {
			stack[top].key, stack[top].wantKey = key, false
			if key == "actions" && top == 0 {
				var skipped json.RawMessage
				if dec.Decode(&skipped) != nil {
					break
				}
				stack[top].wantKey = true
			}
			continue
		}
		switch tok := tok.(type) {
		case json.Delim:
			switch tok {
			case '{':
				stack = append(stack, frame{object: true, wantKey: true})
				continue
			case '[':
				stack = append(stack, frame{})
				continue
			}
			stack = stack[:top]
		case string:
			if top >= 0 {
				take(stack[top].key, tok)
			}
		}
		if n := len(stack) - 1; n >= 0 && stack[n].object {
			stack[n].wantKey = true
		}
	}
	return texts, link
}

// rawList is a JSON list's items, none when raw holds no list.
func rawList(raw json.RawMessage) []json.RawMessage {
	var items []json.RawMessage
	if json.Unmarshal(raw, &items) != nil {
		return nil
	}
	return items
}

// maxCardDepth is how deep a card's containers are read: real cards nest a handful, and each level parses its
// part of the card again, so the work grows with depth times size.
const maxCardDepth = 8

// cardBlocks writes a card's blocks as plain text and HTML and counts the bytes it parses.
type cardBlocks struct {
	p, h   strings.Builder
	parsed int
}

func (w *cardBlocks) unmarshal(raw json.RawMessage, v any) error {
	w.parsed += len(raw)
	return json.Unmarshal(raw, v)
}

// render writes blocks at depth, the body's being 1; false when they nest past maxCardDepth.
func (w *cardBlocks) render(blocks []json.RawMessage, depth int) bool {
	if depth > maxCardDepth {
		return false
	}
	for _, raw := range blocks {
		var block map[string]json.RawMessage
		if w.unmarshal(raw, &block) != nil {
			continue
		}
		text := rawString(block["text"])
		switch rawString(block["type"]) {
		case "TextBlock":
			w.p.WriteString(cardTextPlain(text) + "\n")
			if rawString(block["weight"]) == "bolder" {
				w.h.WriteString("<p><b>" + cardTextHTML(text) + "</b></p>")
			} else {
				w.h.WriteString("<p>" + cardTextHTML(text) + "</p>")
			}
		case "FactSet":
			var facts []struct {
				Title string `json:"title"`
				Value string `json:"value"`
			}
			if w.unmarshal(block["facts"], &facts) == nil {
				for _, f := range facts {
					w.p.WriteString(f.Title + ": " + cardTextPlain(f.Value) + "\n")
					w.h.WriteString("<p><b>" + html.EscapeString(f.Title) + ":</b> " + cardTextHTML(f.Value) + "</p>")
				}
			}
		case "Container":
			var items []json.RawMessage
			if w.unmarshal(block["items"], &items) == nil && !w.render(items, depth+1) {
				return false
			}
		case "ColumnSet":
			var columns []struct {
				Items []json.RawMessage `json:"items"`
			}
			if w.unmarshal(block["columns"], &columns) == nil {
				for _, col := range columns {
					if !w.render(col.Items, depth+1) {
						return false
					}
				}
			}
		}
	}
	return true
}

// cardTextPlain strips the markdown-lite markup card text may contain for the
// plain-text rendering.
func cardTextPlain(text string) string {
	text = mentionSpanRe.ReplaceAllString(text, "$1")
	text = boldRe.ReplaceAllString(text, "$1")
	text = mdLinkRe.ReplaceAllString(text, "$1 ($2)")
	return text
}

// cardTextHTML renders a card TextBlock's markdown-lite text as Matrix HTML:
// Skype mention spans become their display name, the rest is escaped, then
// **bold** and [text](url) links to web and mail addresses are re-applied.
func cardTextHTML(text string) string {
	text = mentionSpanRe.ReplaceAllString(text, "$1")
	text = html.EscapeString(text)
	text = boldRe.ReplaceAllString(text, "<b>$1</b>")
	text = mdLinkRe.ReplaceAllStringFunc(text, func(link string) string {
		m := mdLinkRe.FindStringSubmatch(link)
		// The text is escaped, so a < or > in the URL can only be a <b> tag from the bold pass.
		if len(m) != 3 || strings.ContainsAny(m[2], "<>") || !linkable(html.UnescapeString(m[2])) {
			return link
		}
		return `<a href="` + m[2] + `">` + m[1] + `</a>`
	})
	return strings.ReplaceAll(text, "\n", "<br>")
}

// linkable reports whether a card URL may become a link: web and mail addresses, never javascript: or data:.
func linkable(raw string) bool {
	u, err := url.Parse(raw)
	return err == nil && (u.Scheme == "https" || u.Scheme == "http" || u.Scheme == "mailto")
}

func rawString(raw json.RawMessage) string {
	var s string
	if json.Unmarshal(raw, &s) == nil {
		return s
	}
	return ""
}
