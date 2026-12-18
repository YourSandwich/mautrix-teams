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
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

type mediaBot struct{ bridgev2.MatrixAPI }

func (mediaBot) DownloadMedia(context.Context, id.ContentURIString, *event.EncryptedFileInfo) ([]byte, error) {
	return []byte("media"), nil
}

func TestC14f2TeamsValuesInMediaAttributesAreEscapedOnce(t *testing.T) {
	ams := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if r.Method == http.MethodPost && strings.HasSuffix(r.URL.Path, "/v1/objects") {
			_, _ = w.Write([]byte(`{"id":"0-weu-d1-obj"}`))
			return
		}
		w.WriteHeader(http.StatusCreated)
	}))
	t.Cleanup(ams.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:me", SkypeToken: "skype-value",
		Endpoints: msteams.Endpoints{AMSBase: ams.URL + `/a"b<c`}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	client := &TeamsClient{Main: &TeamsConnector{br: &bridgev2.Bridge{Bot: mediaBot{}}}, Client: teams}
	for _, mime := range []string{"image/png", "video/mp4", "audio/ogg"} {
		msg := &bridgev2.MatrixMessage{}
		msg.Content = &event.MessageEventContent{MsgType: event.MsgFile, Body: "m", URL: "mxc://example.com/m", Info: &event.FileInfo{MimeType: mime}}
		msg.Portal = &bridgev2.Portal{Portal: &database.Portal{PortalKey: networkid.PortalKey{ID: "19:chat@thread.v2"}}}
		media, _, err := client.matrixMediaToTeams(context.Background(), msg)
		if err != nil {
			t.Fatalf("%s: %v", mime, err)
		}
		if !strings.Contains(media, `/a&#34;b&lt;c/v1/objects/0-weu-d1-obj/views/`) || strings.Contains(media, `a"b`) || strings.Contains(media, `b<c`) {
			t.Errorf("%s: %q; want the media address escaped once in every attribute", mime, media)
		}
	}
}
