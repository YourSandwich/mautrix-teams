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
	"fmt"
	"net/http"
	"net/http/httptest"
	"strconv"
	"sync/atomic"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"
	"maunium.net/go/mautrix/bridgev2/networkid"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

const r08Thread = "19:abc@thread.v2"

// backfillOver serves history pages by their syncState cursor ("" for the newest) and counts the requests.
func backfillOver(t *testing.T, pages func(cursor string) string) (*TeamsClient, *bridgev2.Portal, *atomic.Int32) {
	t.Helper()
	var requests atomic.Int32
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		requests.Add(1)
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(pages(r.URL.Query().Get("syncState"))))
	}))
	t.Cleanup(srv.Close)
	teams, err := msteams.NewClient(msteams.ClientConfig{UserMRI: "8:orgid:me", SkypeToken: "skype-value",
		Endpoints: msteams.Endpoints{ChatSvcBase: srv.URL}, Logger: zerolog.Nop()})
	if err != nil {
		t.Fatal(err)
	}
	t.Cleanup(func() { _ = teams.Close() })
	client := &TeamsClient{Main: &TeamsConnector{br: &bridgev2.Bridge{}}, Client: teams,
		UserLogin: &bridgev2.UserLogin{UserLogin: &database.UserLogin{ID: "login"}}}
	portal := &bridgev2.Portal{Portal: &database.Portal{PortalKey: networkid.PortalKey{ID: teamsid.MakePortalID(r08Thread)}}}
	return client, portal, &requests
}

func r08Message(id, version, body string) string {
	return fmt.Sprintf(`{"id":%q,"version":%q,"from":"8:orgid:a","content":%q,"contenttype":"text","messagetype":"Text","composetime":%q}`,
		id, version, body, id)
}

func r08Link(cursor string) string {
	return `"_metadata": {"backwardLink": "https://example/v1/users/ME/conversations/19:abc@thread.v2/messages?syncState=` + cursor + `"}`
}

func TestR08BackfillPagesOverAnEmptyPageAndKeepsTheNewestVersionInPlace(t *testing.T) {
	pages := map[string]string{
		"":   `{"messages": [` + r08Message("3000", "3000", "c") + `,` + r08Message("1000", "4000", "a edited") + `], ` + r08Link("p2") + `}`,
		"p2": `{"messages": [], ` + r08Link("p3") + `}`,
		"p3": `{"messages": [` + r08Message("2000", "2000", "b") + `,` + r08Message("1000", "1000", "a") + `]}`,
	}
	client, portal, requests := backfillOver(t, func(cursor string) string { return pages[cursor] })
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50})
	if err != nil {
		t.Fatalf("pageHistory: %v", err)
	}
	var got []string
	for _, m := range resp.Messages {
		_, id, _ := teamsid.ParseMessageID(m.ID)
		got = append(got, id+"="+m.Parts[0].Content.Body)
	}
	if want := []string{"1000=a edited", "2000=b", "3000=c"}; fmt.Sprint(got) != fmt.Sprint(want) {
		t.Errorf("backfilled %v; want %v", got, want)
	}
	if resp.HasMore || requests.Load() != 3 {
		t.Errorf("HasMore %v after %d requests; want false after 3", resp.HasMore, requests.Load())
	}
}

func TestR08BackfillBoundsARunOfEmptyPagesAndKeepsTheCursor(t *testing.T) {
	client, portal, requests := backfillOver(t, func(cursor string) string {
		if cursor == "" {
			return `{"messages": [` + r08Message("1000", "1000", "a") + `], ` + r08Link("1") + `}`
		}
		n, _ := strconv.Atoi(cursor)
		return `{"messages": [], ` + r08Link(strconv.Itoa(n+1)) + `}`
	})
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50})
	if err != nil {
		t.Fatalf("pageHistory: %v", err)
	}
	want := strconv.Itoa(maxIdlePages + 1)
	if !resp.HasMore || string(resp.Cursor) != want || requests.Load() != maxIdlePages+1 || len(resp.Messages) != 1 {
		t.Errorf("HasMore %v, cursor %q, %d requests, %d messages; want true, %s, %d, 1",
			resp.HasMore, resp.Cursor, requests.Load(), len(resp.Messages), want, maxIdlePages+1)
	}
}

func TestR08BackfillCountsOnlyIdlePagesInARow(t *testing.T) {
	pages := map[string]string{
		"":   `{"messages": [], ` + r08Link("p1") + `}`,
		"p1": `{"messages": [], ` + r08Link("p2") + `}`,
		"p2": `{"messages": [` + r08Message("2000", "2000", "b") + `], ` + r08Link("p3") + `}`,
		"p3": `{"messages": [], ` + r08Link("p4") + `}`,
		"p4": `{"messages": [], ` + r08Link("p5") + `}`,
		"p5": `{"messages": [` + r08Message("1000", "1000", "a") + `]}`,
	}
	client, portal, requests := backfillOver(t, func(cursor string) string { return pages[cursor] })
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50})
	if err != nil {
		t.Fatalf("pageHistory: %v", err)
	}
	if len(resp.Messages) != 2 || resp.HasMore || requests.Load() != 6 {
		t.Errorf("%d messages, HasMore %v after %d requests; want 2, false after 6: a page that adds starts the idle count over",
			len(resp.Messages), resp.HasMore, requests.Load())
	}
}
