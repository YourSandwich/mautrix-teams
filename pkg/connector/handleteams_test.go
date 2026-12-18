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
	"bytes"
	"context"
	"encoding/base64"
	"fmt"
	"net/http"
	"net/http/httptest"
	"path/filepath"
	"strings"
	"sync/atomic"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	_ "go.mau.fi/util/dbutil/litestream"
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

func TestStripMRIPrefix(t *testing.T) {
	for in, want := range map[string]string{
		"8:orgid:00000000-0000-0000-0000-00000000000a": "00000000-0000-0000-0000-00000000000a",
		"8:live:.cid.0123456789abcdef":                 "live:.cid.0123456789abcdef",
		"8:jane.doe":                                   "jane.doe",
		"4:+4312345":                                   "+4312345",
		"plain":                                        "plain",
	} {
		if got := stripMRIPrefix(in); got != want {
			t.Errorf("stripMRIPrefix(%q) = %q, want %q", in, got, want)
		}
	}
}

func TestMentionTarget(t *testing.T) {
	const here = "19:chat@thread.v2"
	for _, tc := range []struct{ mri, user, conversation string }{
		{"8:orgid:00000000-0000-0000-0000-00000000000a", "8:orgid:00000000-0000-0000-0000-00000000000a", ""},
		{"8:live:.cid.0123456789abcdef", "8:live:.cid.0123456789abcdef", ""},
		{"28:00000000-0000-0000-0000-00000000000b", "28:00000000-0000-0000-0000-00000000000b", ""},
		{"19:0123456789abcdef0123456789abcdef@thread.tacv2", "", "19:0123456789abcdef0123456789abcdef@thread.tacv2"},
		{"19:0123456789abcdef0123456789abcdef@thread.tacv2;messageid=1790000000000", "", "19:0123456789abcdef0123456789abcdef@thread.tacv2"},
		{here, "", ""},
		{"tag:0f3a", "", ""},
		{"", "", ""},
	} {
		if user, conversation := mentionTarget(tc.mri, here); user != tc.user || conversation != tc.conversation {
			t.Errorf("%q: user %q, conversation %q", tc.mri, user, conversation)
		}
	}
}

// fakeMatrix stands in for the homeserver: ghost MXIDs and a room's members.
type fakeMatrix struct {
	bridgev2.MatrixConnector
	members map[id.UserID]*event.MemberEventContent
}

func (fakeMatrix) Init(*bridgev2.Bridge)         {}
func (fakeMatrix) BotIntent() bridgev2.MatrixAPI { return fakeIntent{} }
func (f fakeMatrix) GhostIntent(userID networkid.UserID) bridgev2.MatrixAPI {
	return fakeIntent{mxid: f.FormatGhostMXID(userID)}
}
func (fakeMatrix) FormatGhostMXID(userID networkid.UserID) id.UserID {
	return id.NewUserID("msteams_"+string(userID), "example.com")
}
func (fakeMatrix) ParseGhostMXID(userID id.UserID) (networkid.UserID, bool) {
	local, server, err := userID.Parse()
	if err != nil || server != "example.com" {
		return "", false
	}
	ghost, ok := strings.CutPrefix(local, "msteams_")
	return networkid.UserID(ghost), ok
}
func (f fakeMatrix) GetMembers(context.Context, id.RoomID) (map[id.UserID]*event.MemberEventContent, error) {
	return f.members, nil
}

type fakeIntent struct {
	bridgev2.MatrixAPI
	mxid id.UserID
}

func (f fakeIntent) GetMXID() id.UserID { return f.mxid }

func TestRenderConversationMentions(t *testing.T) {
	const (
		chat    = "19:chat@thread.v2"
		channel = "19:0123456789abcdef0123456789abcdef@thread.tacv2"
		person  = "8:orgid:00000000-0000-0000-0000-00000000000a"
		room    = id.RoomID("!channel:example.com")
	)
	mention := func(idx, name string) string {
		return `<span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="` + idx + `">` + name + `</span>`
	}
	body := "<p>" + mention("0", "Standup") + " " + mention("1", "Elsewhere") + " " +
		mention("2", "Everyone") + " " + mention("3", "Oncall") + " " + mention("4", "Jane") + "</p>"
	mentions := []msteams.Mention{{UserID: channel}, {UserID: "19:unbridged@thread.tacv2"}, {UserID: chat}, {UserID: "tag:0f3a"}, {UserID: person}}
	for _, split := range []bool{false, true} {
		ctx := context.Background()
		db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
		if err != nil {
			t.Fatal(err)
		}
		tc := &TeamsConnector{}
		br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{SplitPortals: split}, fakeMatrix{}, tc, commands.NewProcessor)
		br.BackgroundCtx = ctx
		if err = br.DB.Upgrade(ctx); err != nil {
			t.Fatal(err)
		}
		if err = br.DB.Portal.Insert(ctx, &database.Portal{BridgeID: br.ID, PortalKey: teamsid.MakePortalKey(channel, "login", split), MXID: room, Metadata: &PortalMetadata{}}); err != nil {
			t.Fatal(err)
		}
		client := &TeamsClient{Main: tc, UserLogin: &bridgev2.UserLogin{UserLogin: &database.UserLogin{ID: "login"}}}

		plain, html, mentioned := client.renderTeamsHTML(ctx, chat, body, mentions)
		jane := id.NewUserID("msteams_00000000-0000-0000-0000-00000000000a", "example.com")
		want := `<p><a href="` + room.URI().MatrixToURL() + `">Standup</a> #Elsewhere <strong>@Everyone</strong> <strong>@Oncall</strong> <a href="https://matrix.to/#/` + jane.String() + `">Jane</a></p>`
		if html != want {
			t.Errorf("split %v:\n got %s\nwant %s", split, html, want)
		}
		if plain != "Standup (https://matrix.to/#/!channel:example.com) #Elsewhere **@Everyone** **@Oncall** Jane" {
			t.Errorf("split %v: plain %q", split, plain)
		}
		if len(mentioned) != 1 || mentioned[0] != jane {
			t.Errorf("split %v: mentioned %v", split, mentioned)
		}
		var ghosts int
		if err = br.DB.QueryRow(ctx, "SELECT COUNT(*) FROM ghost").Scan(&ghosts); err != nil || ghosts != 1 {
			t.Errorf("split %v: %d ghost rows, %v", split, ghosts, err)
		}
		db.Close()
	}
}

func TestCallLogNoticeSide(t *testing.T) {
	for _, tc := range []struct {
		direction, state, want string
	}{
		{"outgoing", "missed", "📵 No answer from Bob Example"},
		{"incoming", "missed", "📵 Missed call from Bob Example"},
		{"outgoing", "declined", "🚫 Call declined by Bob Example"},
		{"incoming", "declined", "🚫 Declined call from Bob Example"},
	} {
		cl := &msteams.CallLog{Direction: tc.direction, State: tc.state, OriginatorName: "Alice Example", TargetName: "Bob Example"}
		if tc.direction == "incoming" {
			cl.OriginatorName, cl.TargetName = "Bob Example", "Alice Example"
		}
		if plain, _ := formatCallLogNotice(cl); plain != tc.want {
			t.Errorf("%s %s: %q, want %q", tc.direction, tc.state, plain, tc.want)
		}
	}
}

type emojiBot struct {
	bridgev2.MatrixAPI
	uploads       []string
	started, hold chan struct{}
}

func (b *emojiBot) UploadMedia(_ context.Context, _ id.RoomID, _ []byte, _, mimeType string) (id.ContentURIString, *event.EncryptedFileInfo, error) {
	if b.hold != nil {
		b.started <- struct{}{}
		<-b.hold
	}
	b.uploads = append(b.uploads, mimeType)
	return id.ContentURIString(fmt.Sprintf("mxc://example.com/emoji%d", len(b.uploads))), nil, nil
}

func newEmojiTestClient(t *testing.T, pattern, amsBase string) (*TeamsClient, *emojiBot) {
	t.Helper()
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
	bot := &emojiBot{}
	br.Bot = bot
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
		Endpoints: msteams.Endpoints{AMSBase: amsBase, CustomEmojiURL: pattern}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	return &TeamsClient{Main: tc, Client: teams, UserLogin: &bridgev2.UserLogin{UserLogin: &database.UserLogin{ID: "login"}}}, bot
}

func TestReactionsKeepCustomEmojiAsText(t *testing.T) {
	const (
		alice  = "8:orgid:00000000-0000-0000-0000-00000000000a"
		object = "0-weu-d1-0123456789abcdef0123456789abcdef"
	)
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
	}))
	t.Cleanup(srv.Close)
	client, bot := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	client.Main.br.DB.KV.Set(context.Background(), customEmojiPictureKey(object), "mxc://example.com/stored")
	msg := &msteams.Message{ID: "1", Reactions: []msteams.Reaction{
		{Type: "thankyou;" + object, UserID: alice}, {Type: "thanks;0-other", UserID: alice},
	}}
	user := client.reactionSync(msteams.Event{ThreadID: "19:chat@thread.v2", Message: msg}).Reactions.Users[teamsid.MakeUserID(alice)]
	backfilled := backfillReactionsFor(msg)
	if user == nil || len(user.Reactions) != 2 || len(backfilled) != 2 {
		t.Fatalf("synced %+v, backfilled %+v", user, backfilled)
	}
	for _, r := range append(user.Reactions, backfilled...) {
		name, _, _ := strings.Cut(string(r.EmojiID), ";")
		if r.Emoji != ":"+name+":" || r.ExtraContent != nil {
			t.Errorf("%s shows as %q with %v, want :%s: alone", r.EmojiID, r.Emoji, r.ExtraContent, name)
		}
	}
	if n := requests.Load(); n != 0 || len(bot.uploads) != 0 {
		t.Errorf("%d requests and %d uploads for reactions; want none", n, len(bot.uploads))
	}
}

// customEmojiImg is Teams' markup of an organisation's own emoji, its src on a host no Teams token goes to.
func customEmojiImg(name, objectID string) string {
	return `<span contenteditable="false"><img alt="` + name + `" itemid="` + name + `;` + objectID +
		`" itemtype="http://schema.skype.com/CustomEmoji" src="https://media.example.org/v1/objects/` + objectID +
		`/views/imgt2_anim" style="width:20px;height:20px;"></span>`
}

func convertedText(ctx context.Context, t *testing.T, client *TeamsClient, content string) *event.MessageEventContent {
	t.Helper()
	out, err := client.convertIncomingMessage(ctx, nil, nil, &msteams.Message{ID: "1", ThreadID: "19:chat@thread.v2",
		MessageType: "RichText/Html", Content: content})
	if err != nil || len(out.Parts) != 1 {
		t.Fatalf("converted %+v, %v; want one part", out, err)
	}
	return out.Parts[0].Content
}

func TestCustomEmojiShowsAsItsPictureInline(t *testing.T) {
	const object = "0-weu-d1-0123456789abcdef0123456789abcdef"
	png := append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...)
	served := map[string]func(w http.ResponseWriter){
		object:       func(w http.ResponseWriter) { _, _ = w.Write(png) },
		"0-refused":  func(w http.ResponseWriter) { w.WriteHeader(http.StatusForbidden) },
		"0-oversize": func(w http.ResponseWriter) { _, _ = w.Write(append(png, make([]byte, 2<<20)...)) },
		"0-page":     func(w http.ResponseWriter) { _, _ = w.Write([]byte("<!DOCTYPE html><html></html>")) },
	}
	requests := map[string]int{}
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		objectID := strings.TrimSuffix(strings.TrimPrefix(r.URL.Path, "/v1/objects/"), "/views/emoji")
		requests[objectID]++
		if serve := served[objectID]; serve != nil {
			serve(w)
			return
		}
		w.WriteHeader(http.StatusNotFound)
	}))
	t.Cleanup(srv.Close)
	var logs bytes.Buffer
	ctx := zerolog.New(&logs).WithContext(context.Background())
	client, bot := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	content := "<p>nice " + customEmojiImg("thankyou", object) + " work " + customEmojiImg("refused", "0-refused") +
		customEmojiImg("oversize", "0-oversize") + customEmojiImg("page", "0-page") + "</p>"
	picture := `<img data-mx-emoticon src="mxc://example.com/emoji1" alt=":thankyou:" title=":thankyou:" height="32">`
	for round := range 2 {
		got := convertedText(ctx, t, client, content)
		if got.Body != "nice :thankyou: work :refused::oversize::page:" {
			t.Errorf("round %d: body %q", round, got.Body)
		}
		if !strings.Contains(got.FormattedBody, picture) || strings.Count(got.FormattedBody, "data-mx-emoticon") != 1 {
			t.Errorf("round %d: formatted %q lacks the one picture %s", round, got.FormattedBody, picture)
		}
		for _, name := range []string{":refused:", ":oversize:", ":page:"} {
			if !strings.Contains(got.FormattedBody, name) {
				t.Errorf("round %d: formatted %q lacks %s", round, got.FormattedBody, name)
			}
		}
		if strings.Contains(got.FormattedBody, "media.example.org") || strings.Contains(got.FormattedBody, "CustomEmoji") {
			t.Errorf("round %d: formatted %q keeps Teams' image", round, got.FormattedBody)
		}
	}
	if want := map[string]int{object: 1, "0-refused": 1, "0-oversize": 1, "0-page": 1}; fmt.Sprint(requests) != fmt.Sprint(want) {
		t.Errorf("requests %v, want %v", requests, want)
	}
	if len(bot.uploads) != 1 || bot.uploads[0] != "image/png" {
		t.Errorf("uploads %v, want one PNG", bot.uploads)
	}
	if n := strings.Count(logs.String(), "Showing an organisation's own emoji as its name"); n != 3 {
		t.Errorf("%d log lines for pictures not had, want one each for three:\n%s", n, logs.String())
	}
	gaveUp, stop := context.WithCancel(ctx)
	stop()
	if picture := client.customEmojiPicture(gaveUp, "later", "0-later", ""); picture != "" {
		t.Errorf("a caller that gave up got %q", picture)
	}
	if fetch, _ := client.Main.customEmoji.begin("0-later"); !fetch {
		t.Error("a caller that gave up marked the picture as failed")
	}
}

func TestCustomEmojiOnlyMessageIsBridged(t *testing.T) {
	const object = "0-weu-d1-0123456789abcdef0123456789abcdef"
	for _, tc := range []struct {
		name   string
		status int
		html   string
	}{
		{"with its picture", http.StatusOK, `<img data-mx-emoticon src="mxc://example.com/emoji1" alt=":thankyou:"`},
		{"without its picture", http.StatusNotFound, `<span contenteditable="false">:thankyou:</span>`},
	} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			w.WriteHeader(tc.status)
			_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
		}))
		client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
		got := convertedText(context.Background(), t, client, customEmojiImg("thankyou", object))
		srv.Close()
		if got.Body != ":thankyou:" || !strings.Contains(got.FormattedBody, tc.html) {
			t.Errorf("%s: body %q, formatted %q; want :thankyou: and %s", tc.name, got.Body, got.FormattedBody, tc.html)
		}
	}
}

func TestCustomEmojiPicturesPerMessageAreCapped(t *testing.T) {
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
	}))
	t.Cleanup(srv.Close)
	client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	var content strings.Builder
	for i := 1; i <= maxNewPicturesPerMessage+1; i++ {
		content.WriteString(customEmojiImg(fmt.Sprintf("e%d", i), fmt.Sprintf("0-cap%d", i)))
	}
	got := convertedText(context.Background(), t, client, content.String())
	last := fmt.Sprintf(":e%d:", maxNewPicturesPerMessage+1)
	if n := strings.Count(got.FormattedBody, "data-mx-emoticon"); n != maxNewPicturesPerMessage || !strings.Contains(got.FormattedBody, ">"+last+"<") ||
		requests.Load() != maxNewPicturesPerMessage {
		t.Errorf("%d pictures after %d requests, formatted %q; want %d and %s as text", n, requests.Load(), got.FormattedBody, maxNewPicturesPerMessage, last)
	}
	again := convertedText(context.Background(), t, client, content.String())
	if n := strings.Count(again.FormattedBody, "data-mx-emoticon"); n != maxNewPicturesPerMessage+1 || requests.Load() != maxNewPicturesPerMessage+1 {
		t.Errorf("seen again: %d pictures after %d requests; want all %d after one more", n, requests.Load(), maxNewPicturesPerMessage+1)
	}
}

func TestCustomEmojiWithoutAnObjectStaysText(t *testing.T) {
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		w.WriteHeader(http.StatusNotFound)
	}))
	t.Cleanup(srv.Close)
	var logs bytes.Buffer
	ctx := zerolog.New(&logs).WithContext(context.Background())
	client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	for _, objectID := range []string{"0-a/../b", "0-a b", strings.Repeat("a", 129)} {
		client.Main.br.DB.KV.Set(ctx, customEmojiPictureKey(objectID), "mxc://example.com/stored")
		if got := convertedText(ctx, t, client, customEmojiImg("bad", objectID)); got.Body != ":bad:" || strings.Contains(got.FormattedBody, "mxc://") {
			t.Errorf("%q shows as %q / %q, want :bad: as text", objectID, got.Body, got.FormattedBody)
		}
	}
	noID := `<img alt="party" itemtype="http://schema.skype.com/CustomEmoji" src="https://media.example.org/x">`
	nothing := `<img itemtype="http://schema.skype.com/CustomEmoji">`
	for markup, want := range map[string]string{noID: ":party:", nothing: ":emoji:"} {
		if got := convertedText(ctx, t, client, markup); got.Body != want {
			t.Errorf("%s shows as %q, want %s", markup, got.Body, want)
		}
	}
	if n, failed := requests.Load(), client.Main.customEmoji.failed; n != 0 || len(failed) != 0 || logs.Len() != 0 {
		t.Errorf("%d requests, failed list %v, logs %q; want none", n, failed, logs.String())
	}
}

func TestCustomEmojiNameIsEscaped(t *testing.T) {
	for _, tc := range []struct {
		name   string
		status int
	}{{"with its picture", http.StatusOK}, {"without its picture", http.StatusNotFound}} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			w.WriteHeader(tc.status)
			_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
		}))
		client, _ := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
		got := convertedText(context.Background(), t, client, "<p>a "+customEmojiImg(`&lt;b onclick=&quot;x&quot;&gt;`, "0-escaped")+"</p>")
		srv.Close()
		if got.Body != `a :<b onclick="x">:` || strings.Contains(got.FormattedBody, "<b") || !strings.Contains(got.FormattedBody, ":&lt;b onclick=&#34;x&#34;&gt;:") {
			t.Errorf("%s: body %q, formatted %q", tc.name, got.Body, got.FormattedBody)
		}
	}
}

func TestCustomEmojiFetches(t *testing.T) {
	var f customEmojiFetches
	if fetch, wait := f.begin("a"); !fetch || wait != nil {
		t.Fatalf("first caller for a: fetch %v, wait %v", fetch, wait)
	}
	fetch, wait := f.begin("a")
	if fetch || wait == nil {
		t.Fatalf("second caller for a: fetch %v, wait %v; want to wait", fetch, wait)
	}
	if fetch, _ := f.begin("b"); !fetch {
		t.Error("b waits for a")
	}
	f.end("a", false)
	select {
	case <-wait:
	default:
		t.Error("the end of a's fetch left its waiter waiting")
	}
	if fetch, _ := f.begin("a"); !fetch {
		t.Error("a is not fetched again after a fetch that did not fail")
	}
	f.end("a", true)
	if fetch, wait := f.begin("a"); fetch || wait != nil {
		t.Errorf("after a failed: fetch %v, wait %v; want neither", fetch, wait)
	}
	f.end("never begun", false)

	var capped customEmojiFetches
	for i := range maxFailedCustomEmoji {
		capped.begin(fmt.Sprint(i))
		capped.end(fmt.Sprint(i), true)
	}
	if len(capped.failed) != maxFailedCustomEmoji {
		t.Fatalf("%d ids kept as failed, want %d", len(capped.failed), maxFailedCustomEmoji)
	}
	capped.begin("one more")
	capped.end("one more", true)
	if len(capped.failed) != 1 || !capped.failed["one more"] {
		t.Errorf("past the cap: %d ids kept as failed, want the last alone", len(capped.failed))
	}
}

func TestCustomEmojiPictureIsFetchedOnceForCallersAtOnce(t *testing.T) {
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		_, _ = w.Write(append([]byte("\x89PNG\r\n\x1a\n"), make([]byte, 100)...))
	}))
	t.Cleanup(srv.Close)
	client, bot := newEmojiTestClient(t, srv.URL+"/v1/objects/<id>/views/emoji", srv.URL)
	bot.started, bot.hold = make(chan struct{}, 2), make(chan struct{})
	ctx := context.Background()
	first, second := make(chan id.ContentURIString, 1), make(chan id.ContentURIString, 1)
	go func() { first <- client.customEmojiPicture(ctx, "slow", "0-slow", "") }()
	bound := time.After(10 * time.Second)
	select {
	case <-bot.started:
	case <-bound:
		t.Fatal("the picture was never uploaded")
	}
	go func() { second <- client.customEmojiPicture(ctx, "slow", "0-slow", "") }()
	close(bot.hold)
	for _, got := range []chan id.ContentURIString{first, second} {
		select {
		case picture := <-got:
			if picture != "mxc://example.com/emoji1" {
				t.Errorf("a caller got %q, want the one fetch's picture", picture)
			}
		case <-bound:
			t.Fatal("a caller never got the picture")
		}
	}
	if n := requests.Load(); n != 1 || len(bot.uploads) != 1 {
		t.Errorf("%d requests and %d uploads for two callers, want one each", n, len(bot.uploads))
	}
}

func TestReactionQueueFullDrops(t *testing.T) {
	client := &TeamsClient{reactions: make(chan msteams.Event, 1)}
	var logs bytes.Buffer
	ctx := zerolog.New(&logs).WithContext(context.Background())
	ev := msteams.Event{Type: msteams.EventTypeReaction, ThreadID: "19:chat@thread.v2", Message: &msteams.Message{ID: "1"}}
	handled := make(chan int, 1)
	go func() {
		for n := range 2 {
			client.HandleTeamsEvent(ctx, ev)
			handled <- n + 1
		}
	}()
	bound := time.After(10 * time.Second)
	for want := 1; want <= 2; want++ {
		select {
		case n := <-handled:
			if n != want {
				t.Fatalf("event %d handled, want %d", n, want)
			}
		case <-bound:
			t.Fatalf("handling reaction update %d waited for the reaction loop", want)
		}
	}
	if len(client.reactions) != 1 {
		t.Errorf("%d updates queued, want 1", len(client.reactions))
	}
	if n := strings.Count(logs.String(), "Reaction queue full; dropping a reaction update"); n != 1 {
		t.Errorf("%d drop warnings, want 1:\n%s", n, logs.String())
	}
}

func TestPastedImageTriesItsFullSizeViewFirst(t *testing.T) {
	const views = "/v1/objects/0-weu-d1-0123456789abcdef0123456789abcdef/views/"
	body := `<p><img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com` + views + `imgo" alt="pasted"></p>`
	for _, tc := range []struct {
		fullSize          int
		want              string
		fullAsks, srcAsks int32
	}{
		{http.StatusOK, "image/png", 1, 0},
		{http.StatusBadRequest, "image/jpeg", 1, 1},
	} {
		var fullAsks, srcAsks atomic.Int32
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			switch r.URL.Path {
			case views + "imgpsh_fullsize":
				fullAsks.Add(1)
				w.Header().Set("Content-Type", "image/png")
				w.WriteHeader(tc.fullSize)
			case views + "imgo":
				srcAsks.Add(1)
				w.Header().Set("Content-Type", "image/jpeg")
			default:
				w.WriteHeader(http.StatusNotFound)
			}
		}))
		t.Cleanup(srv.Close)
		teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
			Transport: toFake{srv.Listener.Addr().String()}, Logger: zerolog.Nop()})
		if err != nil {
			t.Fatal(err)
		}
		t.Cleanup(func() { _ = teams.Close() })
		parts := (&TeamsClient{Client: teams}).convertAttachments(context.Background(), &emojiBot{}, body)
		got := ""
		if len(parts) == 1 && parts[0].Content.Info != nil {
			got = parts[0].Content.Info.MimeType
		}
		if got != tc.want || fullAsks.Load() != tc.fullAsks || srcAsks.Load() != tc.srcAsks {
			t.Errorf("full-size view answering %d: %d parts, image type %q after %d full-size and %d src requests, want one %s image after %d and %d",
				tc.fullSize, len(parts), got, fullAsks.Load(), srcAsks.Load(), tc.want, tc.fullAsks, tc.srcAsks)
		}
	}
}

func TestRepliesKeepTheirThreadAndQuote(t *testing.T) {
	quote := `<blockquote itemtype="http://schema.skype.com/Reply" itemid="1700000000001"><p>quoted</p></blockquote>`
	card := base64.StdEncoding.EncodeToString([]byte(`{"attachments":[{"content":{"body":[{"type":"TextBlock","text":"build done"}]}}]}`))
	for _, tc := range []struct{ name, content string }{
		{"card", quote + `<URIObject type="SWIFT.1"><Swift b64="` + card + `" /></URIObject>`},
		{"text", quote + "<p>build done</p>"},
	} {
		data := &msteams.Message{ThreadID: "19:cards@thread.tacv2", ParentID: "1700000000000", Content: tc.content}
		out, err := (&TeamsClient{}).convertIncomingMessage(context.Background(), nil, nil, data)
		if err != nil {
			t.Fatalf("%s: %v", tc.name, err)
		}
		if len(out.Parts) != 1 || out.Parts[0].Content.Body != "build done" {
			t.Errorf("%s: %d parts, want one with the message's text", tc.name, len(out.Parts))
		}
		if out.ThreadRoot == nil || *out.ThreadRoot != teamsid.MakeMessageID(data.ThreadID, data.ParentID) {
			t.Errorf("%s: the reply left its channel thread", tc.name)
		}
		if out.ReplyTo == nil || out.ReplyTo.MessageID != teamsid.MakeMessageID(data.ThreadID, "1700000000001") {
			t.Errorf("%s: the reply lost the message it quotes", tc.name)
		}
	}
}

func TestCardMessagesAreNeverEmpty(t *testing.T) {
	picture := base64.StdEncoding.EncodeToString([]byte(`{"attachments":[{"content":{"body":[{"type":"Image","url":"https://example.com/chart.png","altText":"Build chart"}]}}]}`))
	cards := `[{"contentType":"application/vnd.microsoft.card.adaptive","content":{"type":"AdaptiveCard","body":[{"type":"TextBlock","text":"Meeting notes are ready"}]}}]`
	cardList := []any{map[string]any{"content": map[string]any{"body": []any{map[string]any{"type": "TextBlock", "text": "Meeting notes are ready"}}}}}
	for _, tc := range []struct {
		name, content string
		cards         any
		body, html    string
		htmlText      string
	}{
		{"a card with no rendered block", `<URIObject type="SWIFT.1"><Swift b64="` + picture + `" /></URIObject>`, nil,
			"Card: Build chart\n\n🔗 https://example.com/chart.png",
			`<p><b>Card:</b> Build chart</p><p>🔗 <a href="https://example.com/chart.png">https://example.com/chart.png</a></p>`, ""},
		{"a card of the properties after the text", "<p>see below</p>", cards, "see below\n\nMeeting notes are ready", "<p>Meeting notes are ready</p>", "see below"},
		{"the properties' cards as a list", "<p>see below</p>", cardList, "see below\n\nMeeting notes are ready", "<p>Meeting notes are ready</p>", "see below"},
		{"a card of the properties alone", "", cards, "Meeting notes are ready", "<p>Meeting notes are ready</p>", ""},
		{"a text with no HTML of its own, escaped", "a & b", cards, "a & b\n\nMeeting notes are ready", "<p>Meeting notes are ready</p>", "<p>a &amp; b</p>"},
	} {
		data := &msteams.Message{ThreadID: "19:cards@thread.tacv2", Content: tc.content, Properties: map[string]any{"cards": tc.cards}}
		out, err := (&TeamsClient{}).convertIncomingMessage(context.Background(), nil, nil, data)
		if err != nil || len(out.Parts) != 1 {
			t.Fatalf("%s: %v, %+v", tc.name, err, out)
		}
		got := out.Parts[0].Content
		if got.Body != tc.body || !strings.HasSuffix(got.FormattedBody, tc.html) || !strings.Contains(got.FormattedBody, tc.htmlText) || got.Format != event.FormatHTML {
			t.Errorf("%s: body %q, html %q; want %q, html holding %q and ending in %q", tc.name, got.Body, got.FormattedBody, tc.body, tc.htmlText, tc.html)
		}
	}
}

func TestTextPartKeepsMentionsAndImportanceWithCards(t *testing.T) {
	client, _, _ := newEditTestClient(t)
	data := &msteams.Message{ThreadID: editChat, Mentions: []msteams.Mention{{UserID: editAlice}},
		Content:    `<p><span itemscope="" itemtype="http://schema.skype.com/Mention" itemid="0">Alice Example</span> look</p>`,
		Properties: map[string]any{"importance": "high", "cards": `[{"content":{"body":[{"type":"TextBlock","text":"Meeting notes are ready"}]}}]`}}
	out, err := client.convertIncomingMessage(context.Background(), nil, nil, data)
	if err != nil || len(out.Parts) != 1 {
		t.Fatalf("%v, %+v", err, out)
	}
	got := out.Parts[0].Content
	if got.Body != "❗ Important\nAlice Example look\n\nMeeting notes are ready" || !strings.HasPrefix(got.FormattedBody, "<p><strong>❗ Important</strong></p>") {
		t.Errorf("body %q, html %q", got.Body, got.FormattedBody)
	}
	if got.Mentions == nil || len(got.Mentions.UserIDs) != 1 {
		t.Errorf("mentions %+v; want the one person mentioned", got.Mentions)
	}
}

func TestBlankMessagesAreIgnored(t *testing.T) {
	for name, data := range map[string]*msteams.Message{
		"blank text marked important": {Content: "<p> </p>", Properties: map[string]any{"importance": "high"}},
		"no text and no card":         {Content: "", Properties: map[string]any{"cards": "[]"}},
	} {
		data.ThreadID = "19:chat@thread.v2"
		if out, err := (&TeamsClient{}).convertIncomingMessage(context.Background(), nil, nil, data); err != bridgev2.ErrIgnoringRemoteEvent {
			t.Errorf("%s: %v, %+v; want it ignored, never an empty message", name, err, out)
		}
	}
}

func TestSharedFileLinkPartEscapesItsLink(t *testing.T) {
	for _, tc := range []struct {
		name        string
		file        msteams.SharedFile
		plain, html string
	}{
		{"a link holding a quote and markup", msteams.SharedFile{Name: "report.pdf", ShareURL: `https://files.example.org/a"onmouseover="x<b>`},
			`📎 report.pdf - https://files.example.org/a"onmouseover="x<b>`,
			`📎 <a href="https://files.example.org/a&#34;onmouseover=&#34;x&lt;b&gt;">report.pdf</a>`},
		{"a link of another scheme", msteams.SharedFile{Name: "report.pdf", ShareURL: `javascript:alert("x")`},
			`📎 report.pdf - javascript:alert("x")`, `📎 report.pdf - javascript:alert(&#34;x&#34;)`},
		{"a link without a host", msteams.SharedFile{Name: "report.pdf", ShareURL: "https:///report.pdf"},
			"📎 report.pdf - https:///report.pdf", "📎 report.pdf - https:///report.pdf"},
		{"a data link", msteams.SharedFile{Name: "report.pdf", ShareURL: `data:text/html,<b onclick="x">`},
			`📎 report.pdf - data:text/html,<b onclick="x">`, `📎 report.pdf - data:text/html,&lt;b onclick=&#34;x&#34;&gt;`},
		{"a link without a scheme", msteams.SharedFile{Name: "report.pdf", ShareURL: "files.example.org/report.pdf"},
			"📎 report.pdf - files.example.org/report.pdf", "📎 report.pdf - files.example.org/report.pdf"},
		{"the file's own address when there is no share", msteams.SharedFile{Name: "a<b>.pdf", FileURL: "http://files.example.org/a.pdf"},
			"📎 a<b>.pdf - http://files.example.org/a.pdf", `📎 <a href="http://files.example.org/a.pdf">a&lt;b&gt;.pdf</a>`},
		{"no link", msteams.SharedFile{Name: "report.pdf"}, "📎 report.pdf", "📎 report.pdf"},
	} {
		content := sharedFileLinkPart(tc.file).Content
		if content.Body != tc.plain || content.FormattedBody != tc.html {
			t.Errorf("%s: body %q, formatted %q; want %q and %q", tc.name, content.Body, content.FormattedBody, tc.plain, tc.html)
		}
	}
}

func TestCallNoticeJoinLinkIsAnHTMLAttribute(t *testing.T) {
	const join = `https://teams.microsoft.com/l/meetup-join/19%3ameeting@thread.v2/0?context=a\b&amp`
	plain, formatted := formatCallNotice(&msteams.Message{MessageType: "ThreadActivity/CallStarted", Content: "<p>" + join + "</p>"}, "")
	if want := `📞 Call started - join: https://teams.microsoft.com/l/meetup-join/19%3ameeting@thread.v2/0?context=a\b&`; plain != want {
		t.Errorf("plain %q, want %q", plain, want)
	}
	if want := `📞 Call started - <a href="https://teams.microsoft.com/l/meetup-join/19%3ameeting@thread.v2/0?context=a\b&amp;">Join in Teams</a>`; formatted != want {
		t.Errorf("formatted %q, want %q", formatted, want)
	}
}

const (
	aliceMRI = "8:orgid:00000000-0000-0000-0000-00000000000a"
	bobMRI   = "8:orgid:00000000-0000-0000-0000-00000000000b"
	// Event/Call contents in the shape docs/openapi/teams-webclient.yaml EventCallContent records.
	callStartXML = `<partlist alt =""></partlist><callEventType>callStarted</callEventType>` +
		`<conversationStartTime>01/01/2026 12:00:00</conversationStartTime><callId>00000000-0000-4000-8000-0000000000d1</callId>`
	callEndXML = `<ended/><partlist alt="" count="1"><part identity="` + bobMRI + `"><name>` + bobMRI + `</name>` +
		`<displayName>Bob Example</displayName><duration>272</duration></part></partlist><callEventType>callEnded</callEventType>` +
		`<conversationStartTime>01/01/2026 12:00:00</conversationStartTime><callId>00000000-0000-4000-8000-0000000000d1</callId>`
)

func newStarterTestClient(t *testing.T, ghosts map[string]string) (*TeamsClient, *bridgev2.Portal) {
	t.Helper()
	client, _ := newEmojiTestClient(t, "", "")
	for mri, name := range ghosts {
		if err := client.Main.br.DB.Ghost.Insert(context.Background(), &database.Ghost{ID: teamsid.MakeUserID(mri), Name: name}); err != nil {
			t.Fatal(err)
		}
	}
	return client, &bridgev2.Portal{Portal: &database.Portal{MXID: "!chat:example.com"}}
}

func showLiveState(client *TeamsClient, roomID id.RoomID, meeting *msteams.LiveMeeting) {
	log := zerolog.Nop()
	client.liveCallsLock.Lock()
	defer client.liveCallsLock.Unlock()
	client.keepLiveMeeting(&log, roomID, &liveCall{meeting: meeting})
}

func liveNotice(ctx context.Context, t *testing.T, client *TeamsClient, portal *bridgev2.Portal, messageType, content string) string {
	t.Helper()
	out, err := client.convertLiveMessage(ctx, portal, nil, &msteams.Message{MessageType: messageType, ThreadID: "19:chat@thread.v2", Content: content})
	if err != nil || len(out.Parts) != 1 {
		t.Fatalf("converting a %s notice: %v", messageType, err)
	}
	return out.Parts[0].Content.Body
}

func TestCallNoticesNameTheStarterInBothOrders(t *testing.T) {
	ctx := context.Background()
	for _, tc := range []struct {
		name                     string
		liveFirst, liveEndsFirst bool
		wantStart                string
	}{
		{"live state before the start notice, it ends before the end notice", true, true, "📞 Call started by Alice Example"},
		{"live state before the start notice, it ends after the end notice", true, false, "📞 Call started by Alice Example"},
		{"live state after the start notice", false, true, "📞 Call started"},
	} {
		client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
		live := &msteams.LiveMeeting{Initiator: aliceMRI}
		if tc.liveFirst {
			showLiveState(client, portal.MXID, live)
		}
		if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != tc.wantStart {
			t.Errorf("%s: start notice %q, want %q", tc.name, got, tc.wantStart)
		}
		if !tc.liveFirst {
			showLiveState(client, portal.MXID, live)
		}
		if got := liveNotice(ctx, t, client, portal, "ThreadActivity/CallRecordingFinished", ""); got != "📞 Call recording finished" {
			t.Errorf("%s: recording notice %q", tc.name, got)
		}
		if tc.liveEndsFirst {
			client.syncLiveMeeting(ctx, portal, nil)
		}
		if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended by Alice Example" {
			t.Errorf("%s: end notice %q, want it named", tc.name, got)
		}
		if got := liveNotice(ctx, t, client, portal, "ThreadActivity/CallEnded", ""); got != "📞 Call ended by Alice Example" {
			t.Errorf("%s: a second end notice %q, want it named", tc.name, got)
		}
	}
}

func TestCallNoticeNamesNoStaleStarter(t *testing.T) {
	ctx := context.Background()
	client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	client.syncLiveMeeting(ctx, portal, nil)
	// The first call's end notice never comes; the next call's live state is never seen.
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != "📞 Call started" {
		t.Errorf("next call's start notice %q", got)
	}
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended" {
		t.Errorf("next call's end notice %q, want today's text", got)
	}
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	client.leaveLiveCalls(ctx)
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended" {
		t.Errorf("end notice after the login left its calls %q, want today's text", got)
	}
}

func TestCallNoticeNamesOnlyTheInitiator(t *testing.T) {
	ctx := context.Background()
	for _, tc := range []struct {
		name    string
		ghosts  map[string]string
		meeting *msteams.LiveMeeting
	}{
		{"an organizer and no initiator", map[string]string{bobMRI: "Bob Example"}, &msteams.LiveMeeting{OrganizerID: bobMRI, TenantID: "tenant"}},
		{"an initiator without a ghost", map[string]string{bobMRI: "Bob Example"}, &msteams.LiveMeeting{Initiator: aliceMRI}},
		{"an initiator whose ghost has no name", map[string]string{aliceMRI: ""}, &msteams.LiveMeeting{Initiator: aliceMRI}},
		{"an initiator whose ghost is named after its id", map[string]string{aliceMRI: stripMRIPrefix(aliceMRI)}, &msteams.LiveMeeting{Initiator: aliceMRI}},
		{"an initiator whose ghost name holds a line break", map[string]string{aliceMRI: "Alice\n📞 Call ended"}, &msteams.LiveMeeting{Initiator: aliceMRI}},
	} {
		client, portal := newStarterTestClient(t, tc.ghosts)
		showLiveState(client, portal.MXID, tc.meeting)
		if got := liveNotice(ctx, t, client, portal, "Event/Call", callStartXML); got != "📞 Call started" {
			t.Errorf("%s: start notice %q, want today's text", tc.name, got)
		}
		if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended" {
			t.Errorf("%s: end notice %q, want today's text", tc.name, got)
		}
	}
}

func TestCallNoticeEscapesTheStartersName(t *testing.T) {
	const join = "https://teams.microsoft.com/l/meetup-join/19%3ameeting@thread.v2/0"
	client, portal := newStarterTestClient(t, map[string]string{aliceMRI: `Alice <b>&"Co"`})
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	out, err := client.convertLiveMessage(context.Background(), portal, nil, &msteams.Message{MessageType: "ThreadActivity/CallStarted", Content: "<p>" + join + "</p>"})
	if err != nil {
		t.Fatal(err)
	}
	content := out.Parts[0].Content
	if want := `📞 Call started by Alice <b>&"Co" - join: ` + join; content.Body != want {
		t.Errorf("body %q, want %q", content.Body, want)
	}
	if want := `📞 Call started by Alice &lt;b&gt;&amp;&#34;Co&#34; - <a href="` + join + `">Join in Teams</a>`; content.FormattedBody != want {
		t.Errorf("formatted %q, want %q", content.FormattedBody, want)
	}
}

func TestBackfilledCallNoticesKeepTodaysText(t *testing.T) {
	ctx := context.Background()
	client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	for _, content := range []string{callStartXML, callEndXML} {
		out, err := client.convertIncomingMessage(ctx, portal, nil, &msteams.Message{MessageType: "Event/Call", Content: content})
		if err != nil {
			t.Fatal(err)
		}
		if got := out.Parts[0].Content.Body; strings.Contains(got, "Alice") {
			t.Errorf("backfilled notice %q names the live call's starter", got)
		}
	}
	if got := liveNotice(ctx, t, client, portal, "Event/Call", callEndXML); got != "📞 Call ended by Alice Example" {
		t.Errorf("live end notice after the backfill %q, want it named", got)
	}
}

func TestQueuedCallNoticesAndEditsNameTheStarter(t *testing.T) {
	ctx := context.Background()
	client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
	showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
	started := &msteams.Message{ID: "1", ThreadID: "19:chat@thread.v2", MessageType: "Event/Call", Content: callStartXML}
	queued := client.messageEvent(msteams.Event{Type: msteams.EventTypeCall, ThreadID: started.ThreadID, Message: started}, false)
	out, err := queued.ConvertMessageFunc(ctx, portal, nil, queued.Data)
	if err != nil || out.Parts[0].Content.Body != "📞 Call started by Alice Example" {
		t.Errorf("queued start notice %+v (%v), want it named", out, err)
	}
	ended := &msteams.Message{ID: "1", ThreadID: started.ThreadID, MessageType: "Event/Call", Content: callEndXML}
	edit := client.messageEvent(msteams.Event{Type: msteams.EventTypeEditMessage, ThreadID: ended.ThreadID, Message: ended}, false)
	converted, err := edit.ConvertEditFunc(ctx, portal, nil, nil, edit.Data)
	if err != nil || converted.AddedParts == nil || converted.AddedParts.Parts[0].Content.Body != "📞 Call ended by Alice Example" {
		t.Errorf("queued edit into the end notice %+v (%v), want it named", converted, err)
	}
}

func TestCallStarterIsLoggedAtDebugOnly(t *testing.T) {
	for _, tc := range []struct {
		level zerolog.Level
		want  bool
	}{{zerolog.InfoLevel, false}, {zerolog.DebugLevel, true}} {
		var logged bytes.Buffer
		ctx := zerolog.New(&logged).Level(tc.level).WithContext(context.Background())
		client, portal := newStarterTestClient(t, map[string]string{aliceMRI: "Alice Example"})
		showLiveState(client, portal.MXID, &msteams.LiveMeeting{Initiator: aliceMRI})
		liveNotice(ctx, t, client, portal, "Event/Call", callStartXML)
		liveNotice(ctx, t, client, portal, "Event/Call", callEndXML)
		for _, needle := range []string{"00000000000a", "Alice Example"} {
			if strings.Contains(logged.String(), needle) != tc.want {
				t.Errorf("%s: %q in the log is %v, want %v: %s", tc.level, needle, !tc.want, tc.want, logged.String())
			}
		}
	}
}
