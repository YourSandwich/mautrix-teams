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
	"errors"
	"testing"
)

func TestC15bPasteDropsOneClosingMarkOfTheSentence(t *testing.T) {
	const state = "state-1"
	stateLast := authCodeRedirectURI + "?code=the-code&state=" + state
	codeLast := authCodeRedirectURI + "?state=" + state + "&code=the-code"
	for _, tc := range []struct{ name, pasted, want string }{
		{"state last, a full stop", "here it is: " + stateLast + ".", "the-code"},
		{"state last, a comma", stateLast + ", thanks", "the-code"},
		{"state last, a semicolon", stateLast + ";", "the-code"},
		{"code last, a comma", codeLast + ",", "the-code"},
		{"code last, a semicolon", codeLast + ";", "the-code"},
		{"code last, a full stop stays: a code may hold dots", codeLast + ".", "the-code."},
		{"dots inside the code", authCodeRedirectURI + "?state=" + state + "&code=0.AXoA.x", "0.AXoA.x"},
	} {
		if code, err := CodeFromRedirect(tc.pasted, state); err != nil || code != tc.want {
			t.Errorf("%s: code %q, %v; want %q", tc.name, code, err, tc.want)
		}
	}
	var refused *PasteRefusedError
	if _, err := CodeFromRedirect(stateLast+"..", state); !errors.As(err, &refused) || refused.Reason != "state" {
		t.Errorf("two closing marks: %v; want only one dropped and the state refused", err)
	}
}

func TestC15bCardLinksAreEscapedOnce(t *testing.T) {
	for _, tc := range []struct{ name, text, want string }{
		{"a web link", `[a & "b"](https://example.com/?x=1&y=2)`, `<a href="https://example.com/?x=1&amp;y=2">a &amp; &#34;b&#34;</a>`},
		{"a quote in the address", `[x](https://example.com/"onmouseover="y)`, `<a href="https://example.com/&#34;onmouseover=&#34;y">x</a>`},
		{"no web address", `[x](javascript:alert(1))`, `[x](javascript:alert(1))`},
	} {
		if got := cardTextHTML(tc.text); got != tc.want {
			t.Errorf("%s: %q, want %q", tc.name, got, tc.want)
		}
	}
}
