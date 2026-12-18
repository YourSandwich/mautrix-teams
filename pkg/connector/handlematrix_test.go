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
	"errors"
	"net/http"
	"net/http/httptest"
	"path/filepath"
	"slices"
	"strconv"
	"strings"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	"go.mau.fi/util/variationselector"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func TestCaptionToTeams(t *testing.T) {
	tc := &TeamsClient{}
	tests := []struct {
		name    string
		content event.MessageEventContent
		want    string
	}{
		{"no filename: body is the filename", event.MessageEventContent{MsgType: event.MsgFile, Body: "report.zip"}, ""},
		{"filename equals body", event.MessageEventContent{MsgType: event.MsgFile, Body: "a.png", FileName: "a.png"}, ""},
		{"plain caption", event.MessageEventContent{MsgType: event.MsgImage, Body: "look <here>", FileName: "photo.jpg"}, "<p>look &lt;here&gt;</p>"},
		{"html caption", event.MessageEventContent{
			MsgType: event.MsgImage, Body: "look here", FileName: "photo.jpg",
			Format: event.FormatHTML, FormattedBody: "<p>look <b>here</b></p>",
		}, "look <b>here</b>"},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got, _ := tc.captionToTeams(context.Background(), &tt.content)
			if got != tt.want {
				t.Errorf("got %q, want %q", got, tt.want)
			}
		})
	}
}

func TestHandleMatrixMembership(t *testing.T) {
	var requests []string
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests = append(requests, r.Method+" "+r.URL.Path)
	}))
	t.Cleanup(srv.Close)
	client, err := msteams.NewClient(msteams.ClientConfig{
		UserMRI:    "8:orgid:me",
		SkypeToken: "skype",
		Endpoints:  msteams.Endpoints{ChatSvcBase: srv.URL},
		Logger:     zerolog.Nop(),
	})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = client.Close() })
	tc := &TeamsClient{Main: &TeamsConnector{Config: loadConfig(t, "")}, Client: client, UserMRI: "8:orgid:me"}

	change := func(thread string, target bridgev2.GhostOrUserLogin, typ bridgev2.MembershipChangeType) *bridgev2.MatrixMembershipChange {
		msg := &bridgev2.MatrixMembershipChange{Target: target, Type: typ}
		msg.Portal = &bridgev2.Portal{Portal: &database.Portal{PortalKey: networkid.PortalKey{ID: networkid.PortalID(thread)}}}
		return msg
	}
	ghost := &bridgev2.Ghost{Ghost: &database.Ghost{ID: "00000000-0000-0000-0000-00000000000a"}}
	ctx := context.Background()

	for _, typ := range []bridgev2.MembershipChangeType{bridgev2.Invite, bridgev2.Kick} {
		if _, err := tc.HandleMatrixMembership(ctx, change("19:g@thread.v2", ghost, typ)); err != nil {
			t.Errorf("%+v: %v", typ, err)
		}
	}
	if _, err := tc.HandleMatrixMembership(ctx, change("19:g@thread.v2", &bridgev2.UserLogin{}, bridgev2.Leave)); err != nil {
		t.Errorf("self leave: %v", err)
	}
	if _, err := tc.HandleMatrixMembership(ctx, change("19:a_b@unq.gbl.spaces", ghost, bridgev2.Invite)); !errors.Is(err, bridgev2.ErrMembershipNotSupported) {
		t.Errorf("DM invite: got %v", err)
	}
	want := []string{
		"PUT /v1/threads/19:g@thread.v2/members/8:orgid:00000000-0000-0000-0000-00000000000a",
		"DELETE /v1/threads/19:g@thread.v2/members/8:orgid:00000000-0000-0000-0000-00000000000a",
	}
	if !slices.Equal(requests, want) {
		t.Errorf("requests = %v, want %v", requests, want)
	}
}

func TestChannelGroupID(t *testing.T) {
	teams := []msteams.Team{
		{ID: "19:a@thread.tacv2", GroupID: "group-a", Channels: []msteams.TeamChannel{{ID: "19:a@thread.tacv2"}}},
		{ID: "19:b@thread.tacv2", GroupID: "group-b", Channels: []msteams.TeamChannel{{ID: "19:b@thread.tacv2"}, {ID: "19:b2@thread.tacv2"}}},
	}
	for channel, want := range map[string]string{
		"19:a@thread.tacv2":  "group-a",
		"19:b2@thread.tacv2": "group-b",
		"19:c@thread.tacv2":  "",
	} {
		if got := channelGroupID(teams, channel); got != want {
			t.Errorf("channelGroupID(%q) = %q, want %q", channel, got, want)
		}
	}
}

func TestMatrixFileGoesToTheChatsOrTheChannelsStore(t *testing.T) {
	srv := httptest.NewServer(http.NotFoundHandler())
	t.Cleanup(srv.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
		AuthToken: "aad-access", RefreshToken: "refresh", Transport: toFake{srv.Listener.Addr().String()}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	client := &TeamsClient{Client: teams}
	for _, tc := range []struct{ thread, step string }{
		{"19:0123456789abcdef0123456789abcdef@thread.v2", "upload to onedrive: "},
		{"19:0123456789abcdef0123456789abcdef@thread.tacv2", "find the channel's team: "},
	} {
		if _, err := client.uploadFile(context.Background(), tc.thread, "a.zip", []byte("zip")); err == nil || !strings.HasPrefix(err.Error(), tc.step) {
			t.Errorf("file to %s: error %v, want one from the step %q", tc.thread, err, tc.step)
		}
	}
}

func TestTeamsArrivalTime(t *testing.T) {
	if got := teamsArrivalTime("1790340165616"); !got.Equal(time.UnixMilli(1790340165616)) {
		t.Errorf("got %v", got)
	}
	if got := teamsArrivalTime("not-a-number"); time.Since(got) > time.Minute {
		t.Errorf("fallback should be the current time, got %v", got)
	}
}

func TestTakeImportance(t *testing.T) {
	for _, tc := range []struct{ body, formatted, want, wantBody, wantFormatted string }{
		{"!urgent test", "", "urgent", "test", ""},
		{"!urgent Disk full", "", "urgent", "Disk full", ""},
		{"!Important\nDeploy at 5", "<p>!Important<br>Deploy at 5</p>", "high", "Deploy at 5", "<p>Deploy at 5</p>"},
		{"!importantly not", "", "", "!importantly not", ""},
		{"say !important later", "", "", "say !important later", ""},
	} {
		content := event.MessageEventContent{Body: tc.body, FormattedBody: tc.formatted}
		if got := takeImportance(&content); got != tc.want || content.Body != tc.wantBody || content.FormattedBody != tc.wantFormatted {
			t.Errorf("%q: %q, body %q, formatted %q", tc.body, got, content.Body, content.FormattedBody)
		}
	}
}

func TestMarkImportance(t *testing.T) {
	plain, formatted := markImportance("hi", "<p>hi</p>", map[string]any{"importance": "high"})
	if plain != "❗ Important\nhi" || formatted != "<p><strong>❗ Important</strong></p><p>hi</p>" {
		t.Errorf("marked %q, %q", plain, formatted)
	}
	if plain, _ := markImportance("hi", "hi", map[string]any{"importance": "normal"}); plain != "hi" {
		t.Errorf("normal message marked: %q", plain)
	}
}

func TestFailedSendShowsNotice(t *testing.T) {
	var status bridgev2.MessageStatus
	if err := failedSend(msteams.ErrForbidden); !errors.As(err, &status) || !status.SendNotice || !errors.Is(err, msteams.ErrForbidden) {
		t.Errorf("failedSend = %#v", err)
	}
	if failedSend(nil) != nil {
		t.Error("success became a failure")
	}
}

// A link to a Matrix room goes to Teams as a link, never as a mention.
func TestRoomLinksStayLinks(t *testing.T) {
	in := `see <a href="https://matrix.to/#/!abc:example.org">Standup</a> and <a href="https://matrix.to/#/#team:example.org">#team</a>`
	out, mentions := (&TeamsClient{}).matrixHTMLToTeams(in)
	if out != in || len(mentions) != 0 {
		t.Errorf("out %s, mentions %v", out, mentions)
	}
}

// A nil Teams client proves nothing reaches Teams.
func TestMatrixChangesSwitchedOff(t *testing.T) {
	tc := &TeamsClient{Main: &TeamsConnector{Config: loadConfig(t, "matrix_to_teams: {invite: false, kick: false, rename: false}")}}
	portal := &bridgev2.Portal{Portal: &database.Portal{PortalKey: networkid.PortalKey{ID: "19:group@thread.v2"}}}
	ghost := &bridgev2.Ghost{Ghost: &database.Ghost{ID: "00000000-0000-0000-0000-00000000000a"}}
	for _, change := range []bridgev2.MembershipChangeType{bridgev2.Invite, bridgev2.Kick, bridgev2.RevokeInvite} {
		msg := &bridgev2.MatrixMembershipChange{Target: ghost, Type: change}
		msg.Portal = portal
		if _, err := tc.HandleMatrixMembership(context.Background(), msg); !errors.Is(err, bridgev2.ErrMembershipNotSupported) {
			t.Errorf("%+v: %v", change, err)
		}
	}
	rename := &bridgev2.MatrixRoomName{}
	rename.Portal = portal
	if _, err := tc.HandleMatrixRoomName(context.Background(), rename); !errors.Is(err, bridgev2.ErrRoomMetadataNotSupported) {
		t.Errorf("rename: %v", err)
	}
}

func TestReactionToBridgedReaction(t *testing.T) {
	const (
		chat   = "19:0123456789abcdef0123456789abcdef@thread.v2"
		person = "8:orgid:00000000-0000-0000-0000-00000000000a"
		custom = "thankyou;0-weu-d1-0123456789abcdef0123456789abcdef"
	)
	ctx := context.Background()
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	tc := &TeamsConnector{}
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{}, fakeMatrix{}, tc, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	portal := &database.Portal{PortalKey: teamsid.MakePortalKey(chat, "login", false), MXID: "!chat:example.com", Metadata: &PortalMetadata{}}
	if err = br.DB.Portal.Insert(ctx, portal); err != nil {
		t.Fatal(err)
	}
	reactors := []networkid.UserID{teamsid.MakeUserID(person), teamsid.MakeUserID("8:orgid:00000000-0000-0000-0000-00000000000c")}
	for _, reactor := range reactors {
		if err = br.DB.Ghost.Insert(ctx, &database.Ghost{ID: reactor}); err != nil {
			t.Fatal(err)
		}
	}
	client := &TeamsClient{Main: tc, UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b"}
	const picture = "mxc://example.com/thankyou"
	br.DB.KV.Set(ctx, customEmojiPictureKey("0-weu-d1-0123456789abcdef0123456789abcdef"), picture)
	react := func(target *database.Message, key string) (networkid.EmojiID, error) {
		resp, err := client.PreHandleMatrixReaction(ctx, &bridgev2.MatrixReaction{
			MatrixEventBase: bridgev2.MatrixEventBase[*event.ReactionEventContent]{
				Content: &event.ReactionEventContent{RelatesTo: event.RelatesTo{Type: event.RelAnnotation, EventID: target.MXID, Key: key}},
				Portal:  &bridgev2.Portal{Portal: portal},
			},
			TargetMessage: target,
		})
		return resp.EmojiID, err
	}
	shown := func(key string) string { return variationselector.Add(msteams.DecodeReactionKey(key)) }
	var target, pictured *database.Message
	for i, c := range []struct {
		name   string
		stored []string
		click  string
		want   string
	}{
		{"an organisation's emoji", []string{custom}, shown(custom), custom},
		{"an organisation's emoji shown as its picture", []string{"2603_snowman", custom}, picture, custom},
		{"a glyph the catalog keys otherwise", []string{"2603_snowman"}, shown("2603_snowman"), "2603_snowman"},
		{"the catalog's key", []string{"like"}, shown("like"), "like"},
		{"a stored glyph with its variation selector", []string{"rainbowheart2"}, "❤", "rainbowheart2"},
		{"the catalog's key before a smaller one", []string{"cactuslove", "heart"}, "❤️", "heart"},
		{"the smallest key, not the first row", []string{"rainbowheart2", "cactuslove"}, "❤️", "cactuslove"},
		{"a Teams emoji before text Teams kept", []string{":thankyou:", custom}, ":thankyou:", custom},
		{"an acknowledgement is no reaction", []string{msteams.AcknowledgementKey}, "✅", "2705_whiteheavycheckmark"},
		{"the catalog on no reaction", nil, "❤️", "heart"},
		{"text on no reaction", nil, ":nothing:", ":nothing:"},
	} {
		target = &database.Message{ID: teamsid.MakeMessageID(chat, strconv.Itoa(i+1)), MXID: id.EventID("$message" + strconv.Itoa(i+1)),
			Room: portal.PortalKey, SenderID: teamsid.MakeUserID(person), Timestamp: time.UnixMilli(1)}
		if err = br.DB.Message.Insert(ctx, target); err != nil {
			t.Fatal(err)
		}
		for j, key := range c.stored {
			reaction := &database.Reaction{Room: portal.PortalKey, MessageID: target.ID, SenderID: reactors[j],
				EmojiID: networkid.EmojiID(key), MXID: id.EventID("$" + key + strconv.Itoa(i)), Timestamp: time.UnixMilli(2)}
			if err = br.DB.Reaction.Upsert(ctx, reaction); err != nil {
				t.Fatal(err)
			}
		}
		if got, err := react(target, c.click); err != nil || got != networkid.EmojiID(c.want) {
			t.Errorf("%s: adding %q sends %q (err %v), want %q", c.name, c.click, got, err, c.want)
		}
		if c.click == picture {
			pictured = target
		}
	}
	if got, err := react(pictured, "mxc://example.com/other"); !errors.Is(err, errUnknownPictureReaction) {
		t.Errorf("adding a picture no reaction on the message shows sends %q (err %v), want %v", got, err, errUnknownPictureReaction)
	}
	if err = db.Close(); err != nil {
		t.Fatal(err)
	}
	if got, err := react(target, "❤️"); err == nil {
		t.Errorf("with the database gone, adding a reaction sends %q, want an error", got)
	}
}
