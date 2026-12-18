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
	"net/http"
	"net/http/httptest"
	"testing"
)

func historyPage(t *testing.T, page string) *HistoryResult {
	t.Helper()
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, _ *http.Request) {
		w.Header().Set("Content-Type", "application/json")
		_, _ = w.Write([]byte(page))
	}))
	t.Cleanup(srv.Close)
	res, err := newClientAt(t, srv.URL).FetchHistory(context.Background(), "19:abc@thread.v2", HistoryOptions{Limit: 10})
	if err != nil {
		t.Fatalf("FetchHistory: %v", err)
	}
	return res
}

func TestR08EmptyPageWithBackwardLinkIsNotTheEnd(t *testing.T) {
	res := historyPage(t, `{"messages": [], "_metadata": {
		"backwardLink": "https://example/v1/users/ME/conversations/19:abc@thread.v2/messages?startTime=1&syncState=older"}}`)
	if !res.HasMore || res.Next != "older" || len(res.Messages) != 0 {
		t.Errorf("empty page with a backward link: HasMore %v, Next %q, %d messages; want true, older, 0", res.HasMore, res.Next, len(res.Messages))
	}
}

func TestR08NoBackwardLinkIsTheEnd(t *testing.T) {
	res := historyPage(t, `{"messages": [{"id":"1","from":"8:orgid:a","content":"first","messagetype":"Text","composetime":"1"}],
		"_metadata": {"syncState": "https://example/v1/users/ME/conversations/19:abc@thread.v2/messages?syncState=forward"}}`)
	if res.HasMore || res.Next != "" || len(res.Messages) != 1 {
		t.Errorf("page without a backward link: HasMore %v, Next %q, %d messages; want false, empty, 1", res.HasMore, res.Next, len(res.Messages))
	}
}

func TestR08OneEntryPerMessageIDItsNewestVersion(t *testing.T) {
	tests := []struct {
		name, page string
	}{
		{"older version listed first", `{"messages": [
			{"id":"5","version":"10","from":"8:orgid:a","content":"old","messagetype":"Text","composetime":"5"},
			{"id":"6","from":"8:orgid:a","content":"other","messagetype":"Text","composetime":"6"},
			{"id":"5","version":20,"from":"8:orgid:a","content":"new","messagetype":"Text","composetime":"5"}]}`},
		{"newer version listed first", `{"messages": [
			{"id":"5","version":"20","from":"8:orgid:a","content":"new","messagetype":"Text","composetime":"5"},
			{"id":"6","from":"8:orgid:a","content":"other","messagetype":"Text","composetime":"6"},
			{"id":"5","version":"10","from":"8:orgid:a","content":"old","messagetype":"Text","composetime":"5"}]}`},
		{"a version against the arrival", `{"messages": [
			{"id":"5","from":"8:orgid:a","content":"old","messagetype":"Text","composetime":"5"},
			{"id":"6","from":"8:orgid:a","content":"other","messagetype":"Text","composetime":"6"},
			{"id":"5","version":"7","from":"8:orgid:a","content":"new","messagetype":"Text","composetime":"5"}]}`},
	}
	for _, tt := range tests {
		t.Run(tt.name, func(t *testing.T) {
			got := historyPage(t, tt.page).Messages
			if len(got) != 2 || got[0].ID != "5" || got[0].Content != "new" || got[1].ID != "6" {
				t.Errorf("messages = %+v; want 5 (new) then 6", got)
			}
		})
	}
}
