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
	"strings"
	"testing"

	"golang.org/x/net/html"
)

func TestTeamsPicturesOffMxcBecomeLinksOrText(t *testing.T) {
	for in, want := range map[string]string{
		`<p>see <img src="https://example.org/a.png" alt="pic"></p>`:                          `<p>see <a href="https://example.org/a.png">pic</a></p>`,
		`<img src="https://example.org/a.png">`:                                               `<a href="https://example.org/a.png">image</a>`,
		`<img src="https://example.org/a.png?x=1&amp;y=2" alt="a &amp; <b>">`:                 `<a href="https://example.org/a.png?x=1&amp;y=2">a &amp; &lt;b&gt;</a>`,
		`<img src="https://example.org/a.png" alt="x" onerror="alert(1)"/>`:                   `<a href="https://example.org/a.png">x</a>`,
		`<img src="javascript:alert(1)" alt="x">`:                                             `x`,
		`<IMG SRC="JavaScript:alert(1)" ALT="X">`:                                             `X`,
		`<img src="jav&#x09;ascript:alert(1)" alt="t">`:                                       `t`,
		`<img src=" https://example.org/a.png" alt="s">`:                                      `s`,
		`<img src="data:image/png;base64,AAAA" alt="d">`:                                      `d`,
		`<img src="file:///etc/passwd" alt="f"/>`:                                             `f`,
		`<img src="vbscript:msgbox(1)">`:                                                      ``,
		`<img src="/relative.png" alt="r"> <img alt="no source">`:                             `r no source`,
		`<img src="mxc://example.org/e" SRC="javascript:alert(1)" alt=":e:">`:                 `:e:`,
		`<img src="mxc://example.org/e" alt="a src=b">`:                                       `a src=b`,
		`<a href="https://example.org/"><img src="https://example.org/a.png" alt="logo"></a>`: `<a href="https://example.org/">logo</a>`,
		`<a href="https://example.org/"><img src="https://example.org/a.png"></a>`:            `<a href="https://example.org/">image</a>`,
	} {
		if got := TeamsFormattingToMatrix(in); got != want {
			t.Errorf("%s\n got %s\nwant %s", in, got, want)
		}
	}
}

func TestTeamsPicturesOnMxcPassUnchanged(t *testing.T) {
	for _, in := range []string{
		`<img data-mx-emoticon src="mxc://example.org/thankyou" alt=":thankyou:" title=":thankyou:" height="32">`,
		`<img data-mx-emoticon src="mxc://example.org/srcery" alt=":srcery:" title=":srcery:" height="32">`,
		`<p>a <IMG SRC="MXC://example.org/e" alt="e"> b</p>`,
	} {
		if got := TeamsFormattingToMatrix(in); got != in {
			t.Errorf("%s\n got %s", in, got)
		}
	}
}

// FuzzTeamsPictures checks that every picture left after the conversion shows from mxc.
func FuzzTeamsPictures(f *testing.F) {
	for _, seed := range []string{
		`<img src="https://example.org/a.png" alt="p">`, `<img src="javascript:x">`, `<img src="mxc://a/b" src="data:x">`,
		`<a href="https://example.org"><img src="https://example.org/a.png"></a>`, `<textarea><img src="data:x">`, `<img src=x`,
	} {
		f.Add(seed)
	}
	f.Fuzz(func(t *testing.T, in string) {
		tok := html.NewTokenizer(strings.NewReader(TeamsFormattingToMatrix(in)))
		for tt := tok.Next(); tt != html.ErrorToken; tt = tok.Next() {
			if tt != html.StartTagToken && tt != html.SelfClosingTagToken {
				continue
			}
			tok.NextIsNotRawText()
			if name, hasAttr := tok.TagName(); string(name) == "img" {
				src := ""
				for more := hasAttr; more; {
					var key, val []byte
					key, val, more = tok.TagAttr()
					if string(key) == "src" {
						src = string(val)
					}
				}
				if u, err := url.Parse(src); err != nil || u.Scheme != "mxc" {
					t.Fatalf("%q kept a picture from %q", in, src)
				}
			}
		}
	})
}
