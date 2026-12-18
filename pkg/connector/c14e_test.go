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
	"strconv"
	"testing"

	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/database"

	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func TestC14eAChainOfEmptyPagesEndsTheBackfill(t *testing.T) {
	const last = 100
	client, portal, requests := backfillOver(t, func(cursor string) string {
		n, _ := strconv.Atoi(cursor)
		if n == last {
			return `{"messages": []}`
		}
		return `{"messages": [], ` + r08Link(strconv.Itoa(n+1)) + `}`
	})
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50})
	if err != nil {
		t.Fatalf("pageHistory: %v", err)
	}
	if resp.HasMore || requests.Load() != 10 || len(resp.Messages) != 0 {
		t.Errorf("HasMore %v after %d requests, %d messages; want the backfill ended after 10 empty pages", resp.HasMore, requests.Load(), len(resp.Messages))
	}
}

func TestC14eACatchUpReadsPastAnOldMessageEditedWhileAway(t *testing.T) {
	pages := map[string]string{
		"":   `{"messages": [], ` + r08Link("p1") + `}`,
		"p1": `{"messages": [` + r08Message("50", "400", "old, edited") + `,` + r08Message("300", "300", "new 2") + `], ` + r08Link("p2") + `}`,
		"p2": `{"messages": [` + r08Message("250", "250", "new 1") + `,` + r08Message("200", "200", "bridged") + `], ` + r08Link("p3") + `}`,
		"p3": `{"messages": [` + r08Message("150", "150", "older") + `]}`,
	}
	client, portal, requests := backfillOver(t, func(cursor string) string { return pages[cursor] })
	anchor := &database.Message{ID: teamsid.MakeMessageID(r08Thread, "200")}
	resp, err := client.pageHistory(context.Background(), bridgev2.FetchMessagesParams{Portal: portal, Count: 50, Forward: true, AnchorMessage: anchor})
	if err != nil {
		t.Fatalf("pageHistory: %v", err)
	}
	var got []string
	for _, m := range resp.Messages {
		_, id, _ := teamsid.ParseMessageID(m.ID)
		got = append(got, id)
	}
	if fmt.Sprint(got) != "[250 300]" || resp.HasMore || requests.Load() != 3 {
		t.Errorf("caught up %v, HasMore %v after %d requests; want [250 300], false after 3: the page reaching 200 ends it", got, resp.HasMore, requests.Load())
	}
}
