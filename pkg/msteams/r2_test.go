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
	"net/http"
	"net/http/httptest"
	"sync/atomic"
	"testing"
)

const (
	r2Thread  = "19:r2@thread.v2"
	r2Message = "1766100000000"
)

// r2Echo is the Trouter push of our own message, or of our own edit of it.
func r2Echo(t *testing.T, clientMessageID string, edit bool) (string, json.RawMessage) {
	t.Helper()
	res := trouterMessageResource{
		ID:               r2Message,
		From:             "https://notifications.skype.net/v1/users/ME/contacts/8:orgid:me",
		ConversationLink: "https://notifications.skype.net/v1/users/ME/conversations/" + r2Thread,
		MessageType:      "RichText/Html",
		ContentType:      "text",
		Content:          "<p>hello</p>",
		ComposeTime:      "2026-12-19T00:00:00.000Z",
		ClientMessageID:  clientMessageID,
	}
	resourceType := "NewMessage"
	if edit {
		resourceType = "MessageUpdate"
		res.Properties = map[string]any{"edittime": "1766100005000"}
	}
	raw, err := json.Marshal(res)
	if err != nil {
		t.Fatal(err)
	}
	return resourceType, raw
}

// r2Client's chat service answers every send or edit with status; with echoFirst it pushes that request's
// Trouter echo to the client before it answers. The ids it was sent come out of the channel.
func r2Client(t *testing.T, status int, echoFirst bool) (*Client, <-chan string) {
	t.Helper()
	var target atomic.Pointer[Client]
	ids := make(chan string, 1)
	srv := httptest.NewServer(http.HandlerFunc(func(w http.ResponseWriter, r *http.Request) {
		var sent sendMessageRequest
		if err := json.NewDecoder(r.Body).Decode(&sent); err != nil {
			t.Errorf("request body: %v", err)
		}
		select {
		case ids <- sent.ClientMessageID:
		default:
			t.Errorf("a second request: %s %s", r.Method, r.URL.Path)
		}
		if echoFirst {
			target.Load().handleEventMessage(r2Echo(t, sent.ClientMessageID, r.Method == http.MethodPut))
		}
		w.WriteHeader(status)
		_, _ = w.Write([]byte(`{}`))
	}))
	t.Cleanup(srv.Close)
	c := newClientAt(t, srv.URL)
	target.Store(c)
	return c, ids
}

func r2Send(c *Client, edit bool) error {
	ctx := context.Background()
	if edit {
		return c.EditMessage(ctx, r2Thread, r2Message, "<p>hello again</p>", SendOptions{ContentType: "html"})
	}
	_, err := c.SendMessage(ctx, r2Thread, "<p>hello</p>", SendOptions{ContentType: "html"})
	return err
}

func TestR2OwnEchoIsClaimedBeforeOrAfterTheAnswer(t *testing.T) {
	for _, tc := range []struct{ edit, echoFirst bool }{{false, true}, {true, true}, {false, false}, {true, false}} {
		c, ids := r2Client(t, http.StatusCreated, tc.echoFirst)
		if err := r2Send(c, tc.edit); err != nil {
			t.Fatalf("%+v: %v", tc, err)
		}
		id := <-ids
		if !tc.echoFirst {
			c.handleEventMessage(r2Echo(t, id, tc.edit))
		}
		select {
		case ev := <-c.Events():
			t.Errorf("%+v: our own echo came back as %s", tc, ev.Type)
		default:
		}
	}
}

func TestR2FailedSendOrEditLeavesNoMark(t *testing.T) {
	for _, edit := range []bool{false, true} {
		c, ids := r2Client(t, http.StatusInternalServerError, false)
		if err := r2Send(c, edit); err == nil {
			t.Fatalf("edit %v: a 500 answer gave no error", edit)
		}
		c.handleEventMessage(r2Echo(t, <-ids, edit))
		select {
		case ev := <-c.Events():
			if ev.Message == nil || ev.Message.ID != r2Message {
				t.Errorf("edit %v: event %+v", edit, ev)
			}
		default:
			t.Errorf("edit %v: a message carrying a failed send's id was taken for our own echo", edit)
		}
	}
}
