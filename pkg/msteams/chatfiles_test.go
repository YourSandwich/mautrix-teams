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
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/http/httptest"
	"strconv"
	"strings"
	"testing"

	"github.com/rs/zerolog"
)

func TestUploadChatFile(t *testing.T) {
	const me = "11111111-1111-1111-1111-111111111111"
	const peer = "22222222-2222-2222-2222-222222222222"
	tokens := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		_ = r.ParseForm()
		_, _ = w.Write([]byte(`{"access_token":"tok-` + strings.Fields(r.PostForm.Get("scope"))[0] + `","expires_in":3600}`))
	}))
	t.Cleanup(tokens.Close)

	var srv *httptest.Server
	var uploaded, invite []byte
	srv = httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		site := srv.URL + "/personal/me_contoso_com"
		switch {
		case r.URL.Path == "/me" && r.URL.Query().Get("$select") == "mySite":
			fmt.Fprintf(w, `{"mySite":"%s/"}`, site)
		case r.Method == "PUT" && r.URL.Path == "/personal/me_contoso_com/_api/v2.0/drive/root:/Microsoft Teams Chat Files/a_b.zip:/content":
			if got := r.Header.Get("Authorization"); got != "Bearer tok-https://"+r.Host+"/.default" {
				t.Errorf("upload auth = %q", got)
			}
			if r.URL.Query().Get("@name.conflictBehavior") != "rename" {
				t.Errorf("upload query = %q", r.URL.RawQuery)
			}
			uploaded, _ = io.ReadAll(r.Body)
			fmt.Fprintf(w, `{"name":"a_b 1.zip","webUrl":"%s/Documents/a_b%%201.zip","sharepointIds":{"listItemUniqueId":"ca6e3870","siteId":"07e47470"}}`, site)
		case r.Method == "POST" && r.URL.Path == "/personal/me_contoso_com/_api/v2.0/sites/root/items/ca6e3870/driveItem/invite":
			if got := r.Header.Get("Prefer"); got != "ReturnSpecificErrorCode,getDefaultLink" {
				t.Errorf("invite prefer = %q", got)
			}
			invite, _ = io.ReadAll(r.Body)
			// SharePoint answered with mainLink, not link, on 2026-12-17.
			_, _ = w.Write([]byte(`{"value":[{"id":"870486d4","roles":["read"],"mainLink":{"audience":"OnlyPeopleAdded","webUrl":"https://contoso-my.sharepoint.com/:u:/g/personal/me/IQC"}}]}`))
		default:
			t.Errorf("unexpected %s %s", r.Method, r.URL)
			w.WriteHeader(http.StatusTeapot)
		}
	}))
	t.Cleanup(srv.Close)

	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:" + me, TenantID: "tenant", RefreshToken: "rt", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.tokenEndpointForTest = tokens.URL
	c.graphURLForTest = srv.URL

	file, err := c.UploadChatFile(context.Background(), "19:"+me+"_"+peer+"@unq.gbl.spaces", "a:b.zip", []byte("zip-bytes"))
	if err != nil {
		t.Fatalf("UploadChatFile: %v", err)
	}
	if string(uploaded) != "zip-bytes" {
		t.Errorf("uploaded %q", uploaded)
	}
	if want := `{"recipients":[{"objectId":"` + peer + `"}],"roles":["read"],"requireSignIn":true,"sendInvitation":false}`; string(invite) != want {
		t.Errorf("invite body = %s", invite)
	}
	want := ChatFile{
		Name:     "a_b 1.zip",
		WebURL:   srv.URL + "/personal/me_contoso_com/Documents/a_b%201.zip",
		SiteURL:  srv.URL + "/personal/me_contoso_com/",
		SiteID:   "07e47470",
		UniqueID: "ca6e3870",
		ShareURL: "https://contoso-my.sharepoint.com/:u:/g/personal/me/IQC",
		ShareID:  "870486d4",
	}
	if *file != want {
		t.Errorf("got  %+v\nwant %+v", *file, want)
	}
}

func TestUploadChannelFile(t *testing.T) {
	const group = "2c44f146-f6c8-430b-8370-36909b49a19b"
	const channel = "19:abc123@thread.tacv2"
	tokens := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		_, _ = w.Write([]byte(`{"access_token":"graph-token","expires_in":3600}`))
	}))
	t.Cleanup(tokens.Close)

	var uploaded []byte
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		if got := r.Header.Get("Authorization"); got != "Bearer graph-token" {
			t.Errorf("%s %s auth = %q", r.Method, r.URL.Path, got)
		}
		switch {
		case r.Method == "GET" && r.URL.Path == "/teams/"+group+"/channels/"+channel+"/filesFolder":
			_, _ = w.Write([]byte(`{"id":"01FOLDER","name":"General","parentReference":{"driveId":"b!drive","driveType":"documentLibrary"},"webUrl":"https://contoso.sharepoint.com/sites/Team/Shared%20Documents/General"}`))
		case r.Method == "PUT" && r.URL.Path == "/drives/b!drive/items/01FOLDER:/a_b.zip:/content":
			if r.URL.Query().Get("@microsoft.graph.conflictBehavior") != "rename" {
				t.Errorf("upload query = %q", r.URL.RawQuery)
			}
			uploaded, _ = io.ReadAll(r.Body)
			_, _ = w.Write([]byte(`{"id":"01FILE","name":"a_b 1.zip"}`))
		case r.Method == "GET" && r.URL.Path == "/drives/b!drive/items/01FILE":
			if got := r.URL.Query().Get("$select"); got != "name,webUrl,sharepointIds" {
				t.Errorf("item select = %q", got)
			}
			_, _ = w.Write([]byte(`{"name":"a_b 1.zip","webUrl":"https://contoso.sharepoint.com/sites/Team/Shared%20Documents/General/a_b%201.zip","sharepointIds":{"listItemUniqueId":"7399cf53","siteId":"a7cdddaa","siteUrl":"https://contoso.sharepoint.com/sites/Team"}}`))
		default:
			t.Errorf("unexpected %s %s", r.Method, r.URL)
			w.WriteHeader(http.StatusTeapot)
		}
	}))
	t.Cleanup(srv.Close)

	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", TenantID: "tenant", RefreshToken: "rt", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	c.tokenEndpointForTest = tokens.URL
	c.graphURLForTest = srv.URL

	file, err := c.UploadChannelFile(context.Background(), group, channel, "a:b.zip", []byte("zip-bytes"))
	if err != nil {
		t.Fatalf("UploadChannelFile: %v", err)
	}
	if string(uploaded) != "zip-bytes" {
		t.Errorf("uploaded %q", uploaded)
	}
	want := ChatFile{
		Name:      "a_b 1.zip",
		WebURL:    "https://contoso.sharepoint.com/sites/Team/Shared%20Documents/General/a_b%201.zip",
		SiteURL:   "https://contoso.sharepoint.com/sites/Team",
		SiteID:    "a7cdddaa",
		UniqueID:  "7399cf53",
		InChannel: true,
	}
	if *file != want {
		t.Errorf("got  %+v\nwant %+v", *file, want)
	}

	if _, err := c.UploadChannelFile(context.Background(), "", channel, "a.zip", nil); err == nil {
		t.Error("no error without a group id")
	}
}

func TestUploadChannelFileRefusesAnswersWithoutIDs(t *testing.T) {
	const item = `{"name":"a.zip","webUrl":"https://contoso.sharepoint.com/sites/Team/a.zip","sharepointIds":{"listItemUniqueId":"7399cf53","siteId":"a7cdddaa","siteUrl":"https://contoso.sharepoint.com/sites/Team"}}`
	tokens := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		_, _ = w.Write([]byte(`{"access_token":"graph-token","expires_in":3600}`))
	}))
	t.Cleanup(tokens.Close)
	for _, tc := range []struct{ name, upload, item, step string }{
		{"upload without an item id", `{"name":"a.zip"}`, item, "upload: no item id"},
		{"item without a url", `{"id":"01FILE"}`, strings.Replace(item, `"webUrl"`, `"otherUrl"`, 1), "read the uploaded file: no url"},
		{"item without a site id", `{"id":"01FILE"}`, strings.Replace(item, `"siteId"`, `"otherId"`, 1), "read the uploaded file: no url"},
		{"item without sharepoint ids", `{"id":"01FILE"}`, `{"name":"a.zip","webUrl":"https://contoso.sharepoint.com/sites/Team/a.zip"}`, "read the uploaded file: no url"},
	} {
		srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
			switch {
			case strings.HasSuffix(r.URL.Path, "/filesFolder"):
				_, _ = w.Write([]byte(`{"id":"01FOLDER","parentReference":{"driveId":"b!drive"}}`))
			case r.Method == "PUT":
				_, _ = w.Write([]byte(tc.upload))
			default:
				_, _ = w.Write([]byte(tc.item))
			}
		}))
		t.Cleanup(srv.Close)
		c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", TenantID: "tenant", RefreshToken: "rt", Logger: zerolog.Nop()})
		if err != nil {
			t.Fatal(err)
		}
		t.Cleanup(func() { _ = c.Close() })
		c.tokenEndpointForTest = tokens.URL
		c.graphURLForTest = srv.URL
		if _, err := c.UploadChannelFile(context.Background(), "group", "19:abc123@thread.tacv2", "a.zip", []byte("zip")); err == nil || !strings.HasPrefix(err.Error(), tc.step) {
			t.Errorf("%s: error %v, want one from the step %q", tc.name, err, tc.step)
		}
	}
}

func TestBearerJSONBoundsTheAnswerToTheByte(t *testing.T) {
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		size, _ := strconv.Atoi(r.URL.Query().Get("size"))
		_, _ = w.Write([]byte(`{"name":"` + strings.Repeat("a", size-len(`{"name":""}`)) + `"}`))
	}))
	t.Cleanup(srv.Close)
	c, err := NewClient(ClientConfig{UserMRI: "8:orgid:me", Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = c.Close() })
	var out struct{ Name string }
	if err := c.bearerJSON(context.Background(), "GET", srv.URL+"?size="+strconv.Itoa(maxBearerAnswer), "token", nil, "", &out); err != nil {
		t.Errorf("an answer of exactly %d bytes gave %v", maxBearerAnswer, err)
	}
	if err := c.bearerJSON(context.Background(), "GET", srv.URL+"?size="+strconv.Itoa(maxBearerAnswer+1), "token", nil, "", &out); !errors.Is(err, ErrTooLarge) {
		t.Errorf("an answer of %d bytes gave %v, want ErrTooLarge", maxBearerAnswer+1, err)
	}
}

func TestBuildPropertiesWithFiles(t *testing.T) {
	props, ok := buildProperties(SendOptions{
		Mentions: []Mention{{UserID: "8:orgid:bob"}},
		Files:    []ChatFile{{Name: "Report.PDF", UniqueID: "ca6e3870", SiteID: "07e47470", ShareURL: "https://share"}},
	}).(map[string]any)
	if !ok || props["mentions"] == nil {
		t.Fatalf("properties = %v", props)
	}
	var cards []struct {
		FileName string `json:"fileName"`
		Type     string `json:"type"`
		FileInfo struct {
			ShareURL string `json:"shareUrl"`
		} `json:"fileInfo"`
		SharepointIDs struct {
			ListItemUniqueID string `json:"listItemUniqueId"`
		} `json:"sharepointIds"`
	}
	if err := json.Unmarshal([]byte(props["files"].(string)), &cards); err != nil || len(cards) != 1 {
		t.Fatalf("files = %v (%v)", props["files"], err)
	}
	card := cards[0]
	if card.FileName != "Report.PDF" || card.Type != "pdf" || card.FileInfo.ShareURL != "https://share" || card.SharepointIDs.ListItemUniqueID != "ca6e3870" {
		t.Errorf("card = %+v", card)
	}
}

func TestChannelFileCard(t *testing.T) {
	var cards []map[string]any
	if err := json.Unmarshal([]byte(fileCardsJSON([]ChatFile{{Name: "a.pdf", UniqueID: "7399cf53", SiteURL: "https://contoso.sharepoint.com/sites/Team", InChannel: true}})), &cards); err != nil || len(cards) != 1 {
		t.Fatalf("cards = %v (%v)", cards, err)
	}
	card := cards[0]
	info, _ := card["fileInfo"].(map[string]any)
	chiclet, _ := card["fileChicletState"].(map[string]any)
	if card["permissionScope"] != nil || info["shareUrl"] != nil || info["shareId"] != nil || chiclet["serviceName"] != "teams" ||
		card["baseUrl"] != "https://contoso.sharepoint.com/sites/Team" {
		t.Errorf("card = %v", card)
	}
}
