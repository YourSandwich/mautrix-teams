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
	"path/filepath"
	"slices"
	"testing"

	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"
)

// reactedBot is sentByBot that also counts the bot's reactions.
type reactedBot struct {
	sentByBot
	reactions int
}

func (b *reactedBot) SendMessage(ctx context.Context, roomID id.RoomID, evtType event.Type, content *event.Content, extra *bridgev2.MatrixSendExtra) (*mautrix.RespSendEvent, error) {
	if _, ok := content.Parsed.(*event.ReactionEventContent); ok {
		b.reactions++
	}
	return b.sentByBot.SendMessage(ctx, roomID, evtType, content, extra)
}

func TestDefaultCommandsAnswerWithBridgev2Gates(t *testing.T) {
	ctx := context.Background()
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	perms := bridgeconfig.PermissionConfig{
		"*":                  &bridgeconfig.Permissions{Commands: true, Login: true},
		"@admin:example.org": &bridgeconfig.Permissions{Commands: true, Login: true, Admin: true},
	}
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{Permissions: perms}, commandRoom{}, &TeamsConnector{}, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	const (
		portalOnly = "That command can only be ran in portal rooms."
		adminOnly  = "That command is limited to bridge administrators."
		loginOnly  = "That command requires you to be logged in."
	)
	for _, tc := range []struct {
		user      id.UserID
		command   string
		replies   []string
		reactions int
	}{
		{"@alice:example.org", "set-relay", []string{portalOnly}, 0},
		{"@alice:example.org", "unset-relay", []string{portalOnly}, 0},
		{"@alice:example.org", "debug-account-data", []string{adminOnly}, 0},
		{"@alice:example.org", "debug-register-push", []string{adminOnly}, 0},
		{"@alice:example.org", "debug-reset-network", []string{adminOnly}, 0},
		{"@admin:example.org", "debug-account-data", []string{portalOnly}, 0},
		{"@admin:example.org", "debug-register-push", []string{loginOnly}, 0},
		{"@admin:example.org", "debug-reset-network", nil, 1},
	} {
		user, err := br.GetUserByMXID(ctx, tc.user)
		if err != nil {
			t.Fatal(err)
		}
		bot := &reactedBot{}
		br.Bot = bot
		br.Commands.Handle(ctx, "!management:example.org", "$command", user, tc.command, "")
		if !slices.Equal(bot.replies, tc.replies) || bot.reactions != tc.reactions {
			t.Errorf("%s by %s: replies %q and %d reactions, want %q and %d", tc.command, tc.user, bot.replies, bot.reactions, tc.replies, tc.reactions)
		}
	}
}
