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
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"
)

const n8Icon = id.ContentURIString("mxc://example.org/teams")

// iconBot stands in for the bridge bot's media upload and profile calls.
type iconBot struct {
	bridgev2.MatrixAPI
	uploads int
	avatars []id.ContentURIString
}

func (b *iconBot) UploadMedia(context.Context, id.RoomID, []byte, string, string) (id.ContentURIString, *event.EncryptedFileInfo, error) {
	b.uploads++
	return n8Icon, nil, nil
}

func (b *iconBot) SetAvatarURL(_ context.Context, avatar id.ContentURIString) error {
	b.avatars = append(b.avatars, avatar)
	return nil
}

func TestNetworkIconUploadsOnceThenComesFromTheCache(t *testing.T) {
	t.Chdir(t.TempDir())
	for _, run := range []struct {
		name    string
		uploads int
	}{{"first start", 1}, {"next start", 0}} {
		bot := &iconBot{}
		tc := &TeamsConnector{br: &bridgev2.Bridge{Bot: bot}}
		tc.uploadNetworkIcon(context.Background())
		if bot.uploads != run.uploads || tc.GetName().NetworkIcon != n8Icon {
			t.Errorf("%s: %d uploads and icon %q, want %d and %q", run.name, bot.uploads, tc.GetName().NetworkIcon, run.uploads, n8Icon)
		}
	}
}

func TestNetworkIconLeavesTheBotAvatarToBridgev2(t *testing.T) {
	t.Chdir(t.TempDir())
	bot := &iconBot{}
	tc := &TeamsConnector{br: &bridgev2.Bridge{Bot: bot}}
	tc.uploadNetworkIcon(context.Background())
	if bot.uploads != 1 || len(bot.avatars) != 0 {
		t.Errorf("%d uploads, bot avatar set to %q; want 1 upload and appservice.bot.avatar left to bridgev2", bot.uploads, bot.avatars)
	}
}
