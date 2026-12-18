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
	"net/url"
	"slices"
	"strings"
	"testing"

	"golang.org/x/net/html"
)

func TestTeamsLinksKeepOnlySpecSchemes(t *testing.T) {
	for in, want := range map[string]string{
		`<a href="javascript:alert(1)">x</a>`:                                         `<a>x</a>`,
		`<A HREF="JavaScript:alert(1)">x</A>`:                                         `<a>x</A>`,
		`<a href=javascript:alert(1)>x</a>`:                                           `<a>x</a>`,
		`<a href=" javascript:alert(1)">x</a>`:                                        `<a>x</a>`,
		`<a href="jav&#x09;ascript:alert(1)">x</a>`:                                   `<a>x</a>`,
		`<a href="java&#10;script:alert(1)">x</a>`:                                    `<a>x</a>`,
		`<a href="&#106;avascript:alert(1)">x</a>`:                                    `<a>x</a>`,
		`<a href="file:///etc/passwd">f</a>`:                                          `<a>f</a>`,
		`<a href="FiLe:///C:/x">f</a>`:                                                `<a>f</a>`,
		`<a href="data:text/html;base64,PHNjcmlwdD4=">d</a>`:                          `<a>d</a>`,
		`<a href="vbscript:msgbox(1)">v</a> <a href="VBScript:msgbox(1)">V</a>`:       `<a>v</a> <a>V</a>`,
		`<a title="t" href='javascript:alert(1)' target="_blank">x</a>`:               `<a>x</a>`,
		`<a href="javascript:alert(1)" href="https://example.org/">x</a>`:             `<a>x</a>`,
		`<a href="https://example.org/?a=1&amp;b=2" HREF="javascript:alert(1)">x</a>`: `<a href="https://example.org/?a=1&amp;b=2">x</a>`,
		`<a href="/path">r</a> <a href="//example.org/x">s</a> <a href="">e</a>`:      `<a>r</a> <a>s</a> <a>e</a>`,
		`<a href="javascript:alert(1)"/>t`:                                            `<a>t`,
		`<p>see <a href="javascript:alert(1)"><b>this</b></a> now</p>`:                `<p>see <a><b>this</b></a> now</p>`,
		`<textarea><a href="javascript:alert(1)">y</a></textarea>`:                    `<textarea><a>y</a></textarea>`,
	} {
		if got := TeamsFormattingToMatrix(in); got != want {
			t.Errorf("%s\n got %s\nwant %s", in, got, want)
		}
	}
}

func TestTeamsLinksWithSpecSchemesPassUnchanged(t *testing.T) {
	for _, in := range []string{
		`<a href="https://example.org/x?a=1&amp;b=2">s</a>`,
		`<a href="http://example.org" title="t" target="_blank">h</a>`,
		`<a href="HTTPS://example.org/">H</a>`,
		`<a href="mailto:someone@example.org">m</a>`,
		`<a href="https://matrix.to/#/@msteams_a:example.org">Alice</a>`,
		`<a href="ftp://example.org/f">ftp</a> <a href="magnet:?xt=urn:btih:00">mag</a>`,
		`<a>no address</a> <a name="anchor">named</a>`,
		`<p title='x'>a &amp; b &lt;c&gt;</p><!-- <a href="javascript:x"> --><br/>`,
		`1 < 2 and x<`,
	} {
		if got := TeamsFormattingToMatrix(in); got != in {
			t.Errorf("%s\n got %s", in, got)
		}
	}
}

// FuzzTeamsLinks checks that no link with a scheme the spec does not allow survives the conversion.
func FuzzTeamsLinks(f *testing.F) {
	for _, seed := range []string{
		`<a href="javascript:alert(1)">x</a>`, `<a href="https://example.org">x</a>`, `<a href="jav&#x09;ascript:x">`,
		`<a href=x`, `<textarea><a href="data:x">`, `<a href="a" href="vbscript:x">`, "<a\x00href=javascript:x>",
	} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, in string) {
		out := TeamsFormattingToMatrix(in)
		tok := html.NewTokenizer(strings.NewReader(out))
		for tt := tok.Next(); tt != html.ErrorToken; tt = tok.Next() {
			if tt != html.StartTagToken && tt != html.SelfClosingTagToken {
				continue
			}
			tok.NextIsNotRawText()
			if name, hasAttr := tok.TagName(); string(name) == "a" && hasAttr {
				for more := true; more; {
					var key, val []byte
					key, val, more = tok.TagAttr()
					if string(key) == "href" && !n9SpecLink(string(val)) {
						t.Fatalf("%q kept the link %q", in, val)
					}
				}
			}
		}
	})
}

// n9SpecLink is the client-server spec v1.20's a[href] rule, read apart from the code under test.
func n9SpecLink(href string) bool {
	u, err := url.Parse(href)
	return err == nil && slices.Contains([]string{"https", "http", "ftp", "mailto", "magnet"}, u.Scheme)
}
