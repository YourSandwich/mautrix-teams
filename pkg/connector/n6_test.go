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
	"regexp"
	"strings"
	"testing"

	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/format"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const (
	n6Bob     = "8:orgid:00000000-0000-0000-0000-00000000000b"
	n6Channel = "19:0123456789abcdef0123456789abcdef@thread.tacv2"
	n6Room    = id.RoomID("!channel:example.com")
	n6Emoji   = "0-weu-d1-0123456789abcdef0123456789abcdef"
)

// n6Text is one converted message: its body, its second form (the Matrix HTML of a received message, the content
// type of a sent one) and who it mentions, joined by spaces.
type n6Text struct{ body, form, mentions string }

func n6Span(itemID, name string) string {
	return `<span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="` + itemID + `">` + name + `</span>`
}

func n6Pill(ghost, name string) string {
	return `<a href="https://matrix.to/#/@msteams_` + string(teamsid.MakeUserID(ghost)) + `:example.com">` + name + `</a>`
}

func n6Client(t *testing.T) *TeamsClient {
	t.Helper()
	ctx := context.Background()
	client, _, _ := newEditTestClient(t)
	br := client.Main.br
	if err := br.DB.Portal.Insert(ctx, &database.Portal{BridgeID: br.ID, PortalKey: teamsid.MakePortalKey(n6Channel, "login", false),
		MXID: n6Room, Metadata: &PortalMetadata{}}); err != nil {
		t.Fatal(err)
	}
	if err := br.DB.KV.SetWithError(ctx, customEmojiPictureKey(n6Emoji), "mxc://example.com/thankyou"); err != nil {
		t.Fatal(err)
	}
	return client
}

func TestN6ReceivedMessagesKeepTheirGoldenText(t *testing.T) {
	swift := base64.StdEncoding.EncodeToString([]byte(`{"attachments":[{"content":{"body":[{"type":"Image","url":"https://example.com/chart.png","altText":"Build chart"}]}}]}`))
	custom := `<img itemtype="http://schema.skype.com/CustomEmoji" itemid="thankyou;` + n6Emoji + `" alt="thankyou" src="https://eu-api.asm.skype.com/v1/objects/` + n6Emoji + `/views/imgt2_anim">`
	for _, tc := range []struct {
		name, content string
		mentions      []msteams.Mention
		props         map[string]any
		want          n6Text
	}{
		{"plain text", "hello there", nil, nil, n6Text{"hello there", "", ""}},
		{"plain text with markup characters", "x < y & z", nil, nil, n6Text{"x < y & z", "", ""}},
		{"paragraphs and line breaks", "<p>one</p><p>two<br>three</p>", nil, nil, n6Text{"one\n\ntwo\nthree", "<p>one</p><p>two<br>three</p>", ""}},
		{"bold, italic, underline, strike", "<p><b>bold</b> <i>it</i> <u>under</u> <s>gone</s></p>", nil, nil, n6Text{"**bold** _it_ under ~~gone~~", "<p><b>bold</b> <i>it</i> <u>under</u> <s>gone</s></p>", ""}},
		{"inline code", "<p>run <code>make all</code> now</p>", nil, nil, n6Text{"run `make all` now", "<p>run <code>make all</code> now</p>", ""}},
		{"code block", `<p itemtype="http://schema.skype.com/CodeBlockEditor" id="x_codeBlockEditor-1">&nbsp;</p>` +
			`<pre class="language-go language-was-manually-selected" itemid="codeBlockEditor-1"><code>x := 1<br>&nbsp;&nbsp;y</code></pre>`, nil, nil, n6Text{"```go\nx := 1\n  y\n```", "<pre><code class=\"language-go\">x := 1\n  y</code></pre>", ""}},
		{"quote", "<blockquote><p>quoted</p></blockquote><p>after</p>", nil, nil, n6Text{"> quoted\n\nafter", "<blockquote><p>quoted</p></blockquote><p>after</p>", ""}},
		{"lists", "<ul><li>a</li><li>b</li></ul><ol><li>one</li><li>two</li></ol>", nil, nil, n6Text{"* a\n* b\n\n1. one\n2. two", "<ul><li>a</li><li>b</li></ul><ol><li>one</li><li>two</li></ol>", ""}},
		{"heading and rule", "<h2>Title</h2><hr><p>x</p>", nil, nil, n6Text{"## Title\n\n---\n\nx", "<h2>Title</h2><hr><p>x</p>", ""}},
		{"table", "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>", nil, nil, n6Text{"abcd", "<table><tr><td>a</td><td>b</td></tr><tr><td>c</td><td>d</td></tr></table>", ""}},
		{"web link with its own text", `<p>see <a href="https://example.com/x">the site</a></p>`, nil, nil, n6Text{"see the site (https://example.com/x)", "<p>see <a href=\"https://example.com/x\">the site</a></p>", ""}},
		{"web link shown as itself", `<p><a href="https://example.com/x">https://example.com/x</a></p>`, nil, nil, n6Text{"https://example.com/x", "<p><a href=\"https://example.com/x\">https://example.com/x</a></p>", ""}},
		{"links that are no web address", `<p><a href="javascript:alert(1)">click</a> <a href="file:///etc/passwd">f</a> <a href="mailto:a@example.com">mail</a></p>`, nil, nil, n6Text{"click f mail", "<p><a>click</a> <a>f</a> <a href=\"mailto:a@example.com\">mail</a></p>", ""}},
		{"entities", "<p>&lt;tag&gt; &amp; &quot;q&quot;</p>", nil, nil, n6Text{"<tag> & \"q\"", "<p>&lt;tag&gt; &amp; &quot;q&quot;</p>", ""}},
		{"a picture that is no emoji", `<p>see <img src="https://example.com/a.png" alt="pic"></p>`, nil, nil, n6Text{"see pic (https://example.com/a.png)", "<p>see <a href=\"https://example.com/a.png\">pic</a></p>", ""}},
		{"an mxc picture that is no emoji", `<p>see <img src="mxc://example.com/pic" alt="pic"></p>`, nil, nil, n6Text{"see", "<p>see <img src=\"mxc://example.com/pic\" alt=\"pic\"></p>", ""}},
		{"organisation emoji inline", "<p>thanks " + custom + " a lot</p>", nil, nil, n6Text{"thanks :thankyou: a lot", "<p>thanks <img data-mx-emoticon src=\"mxc://example.com/thankyou\" alt=\":thankyou:\" title=\":thankyou:\" height=\"32\"> a lot</p>", ""}},
		{"organisation emoji alone", custom, nil, nil, n6Text{":thankyou:", "<img data-mx-emoticon src=\"mxc://example.com/thankyou\" alt=\":thankyou:\" title=\":thankyou:\" height=\"32\">", ""}},
		{"organisation emoji with no picture", `<p><img itemtype="http://schema.skype.com/CustomEmoji" itemid="wave;bad id" alt="wave"></p>`, nil, nil, n6Text{":wave:", "<p>:wave:</p>", ""}},
		{"legacy at mention", `<p><at id="` + editAlice + `">Alice Example</at> look</p>`, nil, nil, n6Text{"Alice Example look", "<p><a href=\"https://matrix.to/#/@msteams_00000000-0000-0000-0000-00000000000a:example.com\">Alice Example</a> look</p>", "@msteams_00000000-0000-0000-0000-00000000000a:example.com"}},
		{"everyone, channels and a person (R13)", "<p>" + n6Span("0", "Everyone") + " " + n6Span("1", "General") + " " + n6Span("2", "Standup") + " " +
			n6Span("3", "Jane") + "</p>", []msteams.Mention{{UserID: editChat}, {UserID: "19:unbridged@thread.tacv2"}, {UserID: n6Channel}, {UserID: editAlice}}, nil, n6Text{"**@Everyone** #General Standup (https://matrix.to/#/!channel:example.com) Jane", "<p><strong>@Everyone</strong> #General <a href=\"https://matrix.to/#/%21channel:example.com\">Standup</a> <a href=\"https://matrix.to/#/@msteams_00000000-0000-0000-0000-00000000000a:example.com\">Jane</a></p>", "@msteams_00000000-0000-0000-0000-00000000000a:example.com"}},
		{"a person's name split over spans", "<p>" + n6Span("0", "Alice") + " " + n6Span("1", "Example") + " hi</p>",
			[]msteams.Mention{{UserID: editAlice}, {UserID: editAlice}}, nil, n6Text{"Alice Example hi", "<p><a href=\"https://matrix.to/#/@msteams_00000000-0000-0000-0000-00000000000a:example.com\">Alice Example</a> hi</p>", "@msteams_00000000-0000-0000-0000-00000000000a:example.com"}},
		{"reply", `<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1700000000001"><strong itemprop="mri" itemid="` + editAlice +
			`">Alice Example</strong><span itemprop="time" itemid="1700000000001"></span><p itemprop="preview">earlier</p></blockquote><p>answer</p>`, nil, nil, n6Text{"answer", "<p>answer</p>", ""}},
		{"marked important", "<p>now</p>", nil, map[string]any{"importance": "urgent"}, n6Text{"🔔 Urgent\nnow", "<p><strong>🔔 Urgent</strong></p><p>now</p>", ""}},
		{"a card of the properties after the text", "<p>see <b>below</b></p>", nil,
			map[string]any{"cards": `[{"content":{"body":[{"type":"TextBlock","text":"Meeting notes are ready"}]}}]`}, n6Text{"see **below**\n\nMeeting notes are ready", "<p>see <b>below</b></p><p>Meeting notes are ready</p>", ""}},
		{"a card with no rendered block", `<URIObject type="SWIFT.1"><Swift b64="` + swift + `" /></URIObject>`, nil, nil, n6Text{"Card: Build chart\n\n🔗 https://example.com/chart.png", "<p><b>Card:</b> Build chart</p><p>🔗 <a href=\"https://example.com/chart.png\">https://example.com/chart.png</a></p>", ""}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			client := n6Client(t)
			data := &msteams.Message{ID: "1700000000050", ThreadID: editChat, From: n6Bob, Content: tc.content, Mentions: tc.mentions, Properties: tc.props}
			out, err := client.convertIncomingMessage(context.Background(), nil, nil, data)
			if err != nil || len(out.Parts) != 1 {
				t.Fatalf("convert: %v, %+v", err, out)
			}
			c := out.Parts[0].Content
			got := n6Text{c.Body, c.FormattedBody, ""}
			if c.Mentions != nil {
				for _, u := range c.Mentions.UserIDs {
					got.mentions = strings.TrimSpace(got.mentions + " " + string(u))
				}
			}
			if got != tc.want {
				t.Errorf("got\n\t\t\tn6Text{%q, %q, %q}}", got.body, got.form, got.mentions)
			}
		})
	}
}

func TestN6AMessageNestedPastTheParsersBoundKeepsItsText(t *testing.T) {
	deep := "<p>" + strings.Repeat("<b>", 600) + "deep" + strings.Repeat("</b>", 600) + "</p>"
	if parsed, _ := format.HTMLToMarkdownFull(plainBodyParser, deep); parsed != "" {
		t.Errorf("the parser read %q past its nesting bound; the flat-text fallback may be dead", parsed)
	}
	data := &msteams.Message{ID: "1700000000050", ThreadID: editChat, From: n6Bob, Content: deep}
	out, err := n6Client(t).convertIncomingMessage(context.Background(), nil, nil, data)
	if err != nil || len(out.Parts) != 1 || out.Parts[0].Content.Body != "deep" {
		t.Errorf("convert: %v, %+v; want one part with the body \"deep\"", err, out)
	}
}

var n6CodeBlockID = regexp.MustCompile(`codeBlockEditor-[0-9a-f-]{36}`)

func TestN6MatrixMessagesKeepTheirGoldenTeamsForm(t *testing.T) {
	alice, bob := string(teamsid.MakeUserID(editAlice)), string(teamsid.MakeUserID(n6Bob))
	for _, tc := range []struct {
		name    string
		content *event.MessageEventContent
		want    n6Text
	}{
		{"a pill", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: n6Pill(editAlice, "Alice Example") + " look"}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Alice Example</span> look", "html", "8:orgid:00000000-0000-0000-0000-00000000000a"}},
		{"a pill with its class first", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<a class="pill" href="https://matrix.to/#/@msteams_` + alice + `:example.com">Alice Example</a> look`}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Alice Example</span> look", "html", "8:orgid:00000000-0000-0000-0000-00000000000a"}},
		{"a pill with an entity in the name (R13)", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: n6Pill(editAlice, "Alice &amp; Co") + " look"}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Alice &amp; Co</span> look", "html", "8:orgid:00000000-0000-0000-0000-00000000000a"}},
		{"two people", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: n6Pill(editAlice, "Alice") + " and " + n6Pill(n6Bob, "Bob")}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Alice</span> and <span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"1\">Bob</span>", "html", "8:orgid:00000000-0000-0000-0000-00000000000a 8:orgid:00000000-0000-0000-0000-00000000000b"}},
		{"a Matrix user who is no Teams ghost", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<a href="https://matrix.to/#/@carol:example.org">Carol</a> hi`}, n6Text{"<a href=\"https://matrix.to/#/@carol:example.org\">Carol</a> hi", "html", ""}},
		{"a percent-encoded pill", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<a href="https://matrix.to/#/%40msteams_` + bob + `%3Aexample.com">Bob</a> hi`}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Bob</span> hi", "html", "8:orgid:00000000-0000-0000-0000-00000000000b"}},
		{"a matrix: URI pill", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: `<a href="matrix:u/msteams_` + bob + `:example.com">Bob</a> hi`}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Bob</span> hi", "html", "8:orgid:00000000-0000-0000-0000-00000000000b"}},
		{"a pill with via", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<a href="https://matrix.to/#/@msteams_` + bob + `:example.com?via=example.com">Bob</a> hi`}, n6Text{"<span itemscope=\"\" itemtype=\"http://schema.skype.com/Mention\" itemid=\"0\">Bob</span> hi", "html", "8:orgid:00000000-0000-0000-0000-00000000000b"}},
		{"a room alias link", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: `<a href="https://matrix.to/#/#room:example.com">#room</a>`}, n6Text{"<a href=\"https://matrix.to/#/#room:example.com\">#room</a>", "html", ""}},
		{"an event link", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<a href="https://matrix.to/#/!room:example.com/$event">that</a>`}, n6Text{"<a href=\"https://matrix.to/#/!room:example.com/$event\">that</a>", "html", ""}},
		{"a web link", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: `see <a href="https://example.com/x">the site</a>`}, n6Text{"see <a href=\"https://example.com/x\">the site</a>", "html", ""}},
		{"code", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: "<p>run <code>make</code></p><pre><code class=\"language-go\">x := 1\n  y\n</code></pre>"}, n6Text{"run <code>make</code><p itemtype=\"http://schema.skype.com/CodeBlockEditor\" id=\"x_codeBlockEditor-ID\">&nbsp;</p><pre class=\"language-go language-was-manually-selected\" itemid=\"codeBlockEditor-ID\"><code>x := 1<br>&nbsp;&nbsp;y<br></code></pre>", "html", ""}},
		{"a quote", &event.MessageEventContent{Format: event.FormatHTML, FormattedBody: "<blockquote><p>quoted</p></blockquote><p>after</p>"}, n6Text{"<blockquote>quoted</blockquote>after", "html", ""}},
		{"a reply with its fallback", &event.MessageEventContent{Format: event.FormatHTML,
			FormattedBody: `<mx-reply><blockquote><a href="https://matrix.to/#/!room:example.com/$e">In reply to</a> earlier</blockquote></mx-reply>answer`}, n6Text{"answer", "html", ""}},
		{"plain text with m.mentions", &event.MessageEventContent{Body: "Alice look",
			Mentions: &event.Mentions{UserIDs: []id.UserID{id.UserID("@msteams_" + alice + ":example.com")}}}, n6Text{"Alice look", "text", "8:orgid:00000000-0000-0000-0000-00000000000a"}},
	} {
		t.Run(tc.name, func(t *testing.T) {
			client := n6Client(t)
			tc.content.MsgType = event.MsgText
			body, contentType, mentions := client.matrixContentToTeams(context.Background(), tc.content)
			var named []string
			for _, m := range mentions {
				named = append(named, m.UserID)
			}
			got := n6Text{n6CodeBlockID.ReplaceAllString(body, "codeBlockEditor-ID"), contentType, strings.Join(named, " ")}
			if got != tc.want {
				t.Errorf("got\n\t\t\tn6Text{%q, %q, %q}}", got.body, got.form, got.mentions)
			}
		})
	}
}
