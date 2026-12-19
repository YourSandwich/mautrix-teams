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
	"slices"
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/matrix"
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

// n8FreshIconCache points every icon cache folder at an empty one, so no icon
// cached on the machine running the tests is read.
func n8FreshIconCache(t *testing.T) {
	t.Chdir(t.TempDir())
	t.Setenv("XDG_CACHE_HOME", t.TempDir())
	t.Setenv("TMPDIR", t.TempDir())
}

func TestNetworkIconUploadsOnceThenComesFromTheCache(t *testing.T) {
	n8FreshIconCache(t)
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
	for _, key := range []string{"mxc://example.org/chosen", "remove"} {
		if avatars := n8BotAvatars(t, key); len(avatars) != 0 {
			t.Errorf("appservice.bot.avatar %q: the bridge set the bot avatar to %q", key, avatars)
		}
	}
}

func TestNetworkIconIsTheBotAvatarWhileTheKeyIsEmpty(t *testing.T) {
	if avatars := n8BotAvatars(t, ""); !slices.Equal(avatars, []id.ContentURIString{n8Icon}) {
		t.Errorf("empty appservice.bot.avatar: bot avatar set to %q, want the icon %q", avatars, n8Icon)
	}
}

// n8BotAvatars is every bot avatar the first start sets with appservice.bot.avatar at key.
func n8BotAvatars(t *testing.T, key string) []id.ContentURIString {
	n8FreshIconCache(t)
	cfg := &bridgeconfig.Config{AppService: bridgeconfig.AppserviceConfig{Bot: bridgeconfig.BotUserConfig{Avatar: key}}}
	bot := &iconBot{}
	tc := &TeamsConnector{br: &bridgev2.Bridge{Bot: bot, Matrix: &matrix.Connector{Config: cfg}}}
	tc.uploadNetworkIcon(context.Background())
	if bot.uploads != 1 {
		t.Errorf("appservice.bot.avatar %q: %d uploads, want 1", key, bot.uploads)
	}
	return bot.avatars
}
