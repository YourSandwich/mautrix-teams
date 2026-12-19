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
	"encoding/json"
	"errors"
	"net/http"
	"net/http/httptest"
	"strings"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
)

// linesAboveDebug is every logged line whose level is info or higher, as raw JSON.
func linesAboveDebug(t *testing.T, logged *bytes.Buffer) []string {
	t.Helper()
	var out []string
	for raw := range strings.Lines(logged.String()) {
		var line struct {
			Level string `json:"level"`
		}
		if err := json.Unmarshal([]byte(raw), &line); err != nil {
			t.Fatalf("log line %q: %v", raw, err)
		}
		if line.Level != "debug" && line.Level != "trace" {
			out = append(out, raw)
		}
	}
	return out
}

// refusingUploadBot refuses every media upload to Matrix.
type refusingUploadBot struct{ bridgev2.MatrixAPI }

func (refusingUploadBot) UploadMedia(context.Context, id.RoomID, []byte, string, string) (id.ContentURIString, *event.EncryptedFileInfo, error) {
	return "", nil, errors.New("upload refused")
}

func TestFileWarningsNameNoFile(t *testing.T) {
	const file, picture = "private-file-7a2c.pdf", "private-picture-3b9e"
	shared := []msteams.SharedFile{{Name: file, ItemID: "item-1",
		FileURL: "https://contoso-my.sharepoint.com/personal/a_contoso_com/Documents/Microsoft%20Teams%20Chat%20Files/" + file}}
	pictureBody := `<p><img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/0-weu-d1-0a0b0c/views/imgo" alt="` +
		picture + `"></p>`
	for _, tc := range []struct {
		name     string
		download int
		picture  bool
		warning  string
	}{
		{"a refused download", http.StatusInternalServerError, false, "SharePoint download failed"},
		{"a refused upload of a shared file", http.StatusOK, false, "Matrix media upload failed"},
		{"a refused upload of a picture", http.StatusOK, true, "Matrix media upload failed"},
	} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			if strings.Contains(r.URL.Path, "/oauth2/") {
				_, _ = w.Write([]byte(`{"access_token":"access-value","expires_in":3600,"token_type":"Bearer"}`))
				return
			}
			w.Header().Set("Content-Type", "application/pdf")
			w.WriteHeader(tc.download)
		}))
		teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
			RefreshToken: "refresh-value", TenantID: "00000000-0000-0000-0000-0000000000aa", Transport: toFake{srv.Listener.Addr().String()},
			Logger: zerolog.Nop()})
		if err != nil {
			t.Fatal(err)
		}
		logged := new(bytes.Buffer)
		ctx, client := zerolog.New(logged).WithContext(context.Background()), &TeamsClient{Client: teams}
		if tc.picture {
			client.convertAttachments(ctx, refusingUploadBot{}, pictureBody)
		} else {
			client.convertSharedFiles(ctx, refusingUploadBot{}, shared)
		}
		_ = teams.Close()
		srv.Close()
		warned := false
		for _, raw := range linesAboveDebug(t, logged) {
			warned = warned || strings.Contains(raw, tc.warning)
			if strings.Contains(raw, file) || strings.Contains(raw, picture) {
				t.Errorf("%s: a line above debug names the file: %s", tc.name, raw)
			}
		}
		if !warned {
			t.Errorf("%s: no %q warning in %q", tc.name, tc.warning, logged.String())
		}
	}
}

func TestNetworkIconUploadLineHoldsNoAddress(t *testing.T) {
	n8FreshIconCache(t)
	logged := new(bytes.Buffer)
	tc := &TeamsConnector{br: &bridgev2.Bridge{Bot: &iconBot{}}}
	tc.uploadNetworkIcon(zerolog.New(logged).WithContext(context.Background()))
	told := false
	for _, raw := range linesAboveDebug(t, logged) {
		told = told || strings.Contains(raw, "Network icon uploaded")
		if strings.Contains(raw, "mxc://") {
			t.Errorf("a line above debug holds the icon's address: %s", raw)
		}
	}
	if !told {
		t.Errorf("no line tells of the upload in %q", logged.String())
	}
}

func TestAttachmentFetchFailureWarnsWithoutItsAddress(t *testing.T) {
	const object = "0-weu-d1-feedfacefeedfacefeedfacefeedface"
	body := `<p><img itemtype="http://schema.skype.com/AMSImage" src="https://eu-api.asm.skype.com/v1/objects/` + object + `/views/imgo" alt="pasted"></p>`
	refusing := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) { w.WriteHeader(http.StatusInternalServerError) }))
	t.Cleanup(refusing.Close)
	closed := httptest.NewServer(http.NotFoundHandler())
	closed.Close()
	for name, addr := range map[string]string{"a refusal": refusing.Listener.Addr().String(), "no connection": closed.Listener.Addr().String()} {
		teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:00000000-0000-0000-0000-00000000000b", SkypeToken: "skype-value",
			Transport: toFake{addr}, Logger: zerolog.Nop()})
		if err != nil {
			t.Fatal(err)
		}
		logged := new(bytes.Buffer)
		ctx := zerolog.New(logged).WithContext(context.Background())
		(&TeamsClient{Client: teams}).convertAttachments(ctx, &emojiBot{}, body)
		_ = teams.Close()
		warned := false
		for _, raw := range linesAboveDebug(t, logged) {
			warned = warned || strings.Contains(raw, "Failed to fetch Teams attachment")
			if strings.Contains(raw, object) {
				t.Errorf("%s: a line above debug holds the attachment's address: %s", name, raw)
			}
		}
		if !warned {
			t.Errorf("%s: no warning in %q", name, logged.String())
		}
	}
}
