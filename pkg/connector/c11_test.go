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
	"encoding/json"
	"io"
	"net/http"
	"net/http/httptest"
	"path/filepath"
	"slices"
	"strings"
	"sync"
	"testing"
	"time"

	"github.com/rs/zerolog"
	"go.mau.fi/util/dbutil"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/bridgeconfig"
	"maunium.net/go/mautrix/bridgev2/commands"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const (
	c11Me      = "8:orgid:00000000-0000-0000-0000-00000000000a"
	c11Partner = "8:orgid:00000000-0000-0000-0000-00000000000b"
	c11Chat    = "19:00000000-0000-0000-0000-00000000000a_00000000-0000-0000-0000-00000000000b@unq.gbl.spaces"
)

// c11LeftRooms says the user left every room, so syncChats skips the chat's portal and queues nothing.
type c11LeftRooms struct{ fakeMatrix }

func (c11LeftRooms) GetStateEvent(context.Context, id.RoomID, event.Type, string) (*event.Event, error) {
	return &event.Event{Content: event.Content{Parsed: &event.MemberEventContent{Membership: event.MembershipLeave}}}, nil
}

// c11Teams serves the chat list with one direct chat and the presence read, and refuses the rest.
type c11Teams struct {
	mu       sync.Mutex
	asked    [][]string
	requests []string
}

func (f *c11Teams) ServeHTTP(w http.ResponseWriter, r *http.Request) {
	f.mu.Lock()
	f.requests = append(f.requests, r.Method+" "+r.Host+r.URL.Path)
	f.mu.Unlock()
	switch {
	case strings.HasSuffix(r.URL.Path, "/oauth2/v2.0/token"):
		_, _ = io.WriteString(w, `{"access_token":"scoped","refresh_token":"refresh","expires_in":3600}`)
	case r.URL.Path == "/v1/users/ME/conversations":
		_, _ = io.WriteString(w, `{"conversations":[{"id":"`+c11Chat+`","threadProperties":{"uniquerosterthread":"true"}}]}`)
	case r.Method == http.MethodPost && r.URL.Path == "/v1/presence/getpresence/":
		var ask []struct {
			MRI string `json:"mri"`
		}
		_ = json.NewDecoder(io.LimitReader(r.Body, 1<<20)).Decode(&ask)
		var mris []string
		for _, a := range ask {
			mris = append(mris, a.MRI)
		}
		f.mu.Lock()
		f.asked = append(f.asked, mris)
		f.mu.Unlock()
		_, _ = io.WriteString(w, `[{"mri":"`+c11Partner+`","presence":{"availability":"Busy"}}]`)
	default:
		w.WriteHeader(http.StatusNotFound)
	}
}

func TestSyncChatsReadsPresenceAndStartsItsRenewal(t *testing.T) {
	ctx, cancel := context.WithCancel(context.Background())
	t.Cleanup(cancel)
	db, err := dbutil.NewWithDialect("file:"+filepath.Join(t.TempDir(), "bridge.db")+"?_txlock=immediate", "sqlite3-fk-wal")
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = db.Close() })
	tc := &TeamsConnector{}
	tc.Config.Presence.SyncTeamsPresence = true
	br := bridgev2.NewBridge("msteams", db, zerolog.Nop(), &bridgeconfig.BridgeConfig{}, c11LeftRooms{}, tc, commands.NewProcessor)
	br.BackgroundCtx = ctx
	if err = br.DB.Upgrade(ctx); err != nil {
		t.Fatal(err)
	}
	if err = br.DB.Portal.Insert(ctx, &database.Portal{BridgeID: br.ID, PortalKey: teamsid.MakePortalKey(c11Chat, "login", false),
		MXID: "!left:example.com", Metadata: &PortalMetadata{}}); err != nil {
		t.Fatal(err)
	}
	f := &c11Teams{}
	srv := httptest.NewServer(f)
	t.Cleanup(srv.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: c11Me, SkypeToken: "skype-value", AuthToken: "aad-access",
		RefreshToken: "refresh", Transport: toFake{srv.Listener.Addr().String()}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	started := make(chan context.Context, 1)
	client := &TeamsClient{Main: tc, Client: teams, UserMRI: c11Me,
		UserLogin:       &bridgev2.UserLogin{UserLogin: &database.UserLogin{ID: "login", UserMXID: "@owner:example.com"}, Bridge: br},
		presenceRenewal: func(loopCtx context.Context) { started <- loopCtx }}

	client.syncChats(ctx)
	f.mu.Lock()
	asked, requests := slices.Clone(f.asked), slices.Clone(f.requests)
	f.mu.Unlock()
	if len(asked) != 1 || !slices.Equal(asked[0], []string{c11Partner}) {
		t.Errorf("presence reads %q, want one for the direct chat's partner; requests %q", asked, requests)
	}
	select {
	case loopCtx := <-started:
		if loopCtx != ctx {
			t.Error("the presence renewal started with another context than the login's")
		}
	case <-time.After(10 * time.Second):
		t.Fatal("the presence renewal never started")
	}
}
