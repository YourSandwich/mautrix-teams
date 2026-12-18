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
	"bytes"
	"encoding/json"
	"strings"
	"testing"

	"github.com/rs/zerolog"
)

const (
	r07MessageID = "1766088000000"
	r07Content   = "words of the message"
	r07Name      = "Sender Name"
	r07Sender    = "8:orgid:sender-id"
	r07Thread    = "19:chat@thread.v2"
)

func r07LivePush(t *testing.T, messageType string) json.RawMessage {
	t.Helper()
	raw, err := json.Marshal(trouterMessageResource{
		ID:               r07MessageID,
		From:             "https://notifications.skype.net/v1/users/ME/contacts/" + r07Sender,
		ConversationLink: "https://notifications.skype.net/v1/users/ME/conversations/" + r07Thread,
		MessageType:      messageType,
		ContentType:      "text",
		Content:          r07Content,
		ComposeTime:      "2026-12-18T20:00:00.000Z",
		IMDisplayName:    r07Name,
	})
	if err != nil {
		t.Fatal(err)
	}
	return raw
}

func TestLiveTakesWhatBackfillTakes(t *testing.T) {
	kinds := []string{
		"", "Text", "RichText", "RichText/Html", "RichText/UriObject",
		"RichText/Media_GenericFile", "RichText/Media_Card", "RichText/Media_FlikMsg",
		"Event/Call", "RichText/Media_Call",
		"ThreadActivity/CallStarted", "ThreadActivity/CallEnded", "ThreadActivity/CallRecordingFinished",
		"RichText/Media_CallRecording", "RichText/Media_NotYetKnown",
	}
	if !isChatMessage("RichText/UriObject") {
		t.Fatal("backfill no longer takes RichText/UriObject; this table pins the live side to it")
	}
	for _, kind := range kinds {
		c := newTestClient(t)
		c.handleEventMessage("NewMessage", r07LivePush(t, kind))
		var got *Event
		select {
		case ev := <-c.Events():
			got = &ev
		default:
		}
		live := got != nil && got.Message != nil && got.Message.ID == r07MessageID
		if backfill := isChatMessage(kind); live != backfill {
			t.Errorf("kind %q: live emitted a message %v, backfill takes it %v", kind, live, backfill)
		}
	}

	c := newTestClient(t)
	c.handleEventMessage("NewMessage", r07LivePush(t, "RichText/UriObject"))
	select {
	case ev := <-c.Events():
		if ev.Type != EventTypeNewMessage || ev.Message == nil || ev.Message.Content != r07Content || ev.Message.From != r07Sender {
			t.Errorf("a live UriObject push gave %+v", ev)
		}
	default:
		t.Fatal("a live UriObject push made no event")
	}
}

func TestLiveDroppedKindLogsTheKindAlone(t *testing.T) {
	var buf bytes.Buffer
	c, err := NewClient(ClientConfig{
		UserMRI:    "8:orgid:test",
		SkypeToken: "skype-value",
		AuthToken:  "auth-value",
		Logger:     zerolog.New(&buf),
	})
	if err != nil {
		t.Fatalf("NewClient: %v", err)
	}
	t.Cleanup(func() { _ = c.Close() })

	const kind = "RichText/Media_NotYetKnown"
	c.handleEventMessage("NewMessage", r07LivePush(t, kind))
	select {
	case ev := <-c.Events():
		t.Errorf("a dropped kind made an event: %+v", ev)
	default:
	}

	lines := strings.Split(strings.TrimSpace(buf.String()), "\n")
	if len(lines) != 1 {
		t.Fatalf("want one log line, got %d: %q", len(lines), buf.String())
	}
	var line map[string]any
	if err := json.Unmarshal([]byte(lines[0]), &line); err != nil {
		t.Fatalf("log line %q: %v", lines[0], err)
	}
	if line["level"] != "debug" || line["message_type"] != kind {
		t.Errorf("log line = %v", line)
	}
	for key := range line {
		switch key {
		case "level", "component", "message", "message_type":
		default:
			t.Errorf("log line carries %q: %v", key, line)
		}
	}
	for _, leak := range []string{r07Content, r07Name, r07Sender, r07Thread} {
		if strings.Contains(lines[0], leak) {
			t.Errorf("log line names %q: %s", leak, lines[0])
		}
	}
}
