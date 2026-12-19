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
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"maps"
	"net/http"
	"net/url"
	"slices"
	"time"
)

const (
	defaultPresenceBase    = "https://presence.teams.microsoft.com"
	presenceClientVersion  = "49/25113001312"
	presenceBatchSize      = 100
	presenceAnswerMaxBytes = 4 << 20
	// rusty-teams' figures: up to 650 ids per read, a resubscribe every 30 minutes. The service documents neither
	// its read limit nor how long a subscription lives.
	presenceReadBatchSize = 650
	presenceRenewInterval = 30 * time.Minute
)

type Presence struct {
	MRI          string
	Availability string
	Activity     string
	Note         string
	OutOfOffice  bool
}

// presenceEntry is one contact's presence as both a push and a read answer carry it.
type presenceEntry struct {
	MRI      string `json:"mri"`
	Etag     string `json:"etag"`
	Presence struct {
		Availability string `json:"availability"`
		Activity     string `json:"activity"`
		Note         struct {
			Message string `json:"message"`
		} `json:"note"`
		CalendarData struct {
			IsOutOfOffice bool `json:"isOutOfOffice"`
		} `json:"calendarData"`
	} `json:"presence"`
}

func (e *presenceEntry) presence() (Presence, bool) {
	if e.MRI == "" || e.Presence.Availability == "" {
		return Presence{}, false
	}
	return Presence{
		MRI:          e.MRI,
		Availability: e.Presence.Availability,
		Activity:     e.Presence.Activity,
		Note:         stripHTML(e.Presence.Note.Message),
		OutOfOffice:  e.Presence.CalendarData.IsOutOfOffice,
	}, true
}

// GetPresence reads the current presence of mris; a subscription reports only the changes after it.
func (c *Client) GetPresence(ctx context.Context, mris []string) ([]Presence, error) {
	var out []Presence
	for batch := range slices.Chunk(mris, presenceReadBatchSize) {
		ask := make([]map[string]string, len(batch))
		for i, mri := range batch {
			ask[i] = map[string]string{"mri": mri}
		}
		answer, err := c.presenceAnswer(ctx, http.MethodPost, "/v1/presence/getpresence/", ask)
		if err != nil {
			return nil, fmt.Errorf("presence read: %w", err)
		}
		found, err := parsePresenceAnswer(answer)
		if err != nil {
			return nil, fmt.Errorf("presence read: %w", err)
		}
		out = append(out, found...)
	}
	return out, nil
}

func parsePresenceAnswer(data []byte) ([]Presence, error) {
	var entries []presenceEntry
	if err := json.Unmarshal(data, &entries); err != nil {
		return nil, err
	}
	var out []Presence
	for i := range entries {
		if p, ok := entries[i].presence(); ok {
			out = append(out, p)
		}
	}
	return out, nil
}

// PresenceRenewalLoop resubscribes on a timer until ctx or the client ends, for subscriptions that lapse while the
// socket stays up; a new socket renews them by itself.
func (c *Client) PresenceRenewalLoop(ctx context.Context) {
	ticks, stop := c.trouterTicks(presenceRenewInterval)
	defer stop()
	for {
		select {
		case <-ctx.Done():
			return
		case <-c.stopCtx.Done():
			return
		case <-ticks:
			c.renewPresence(ctx)
		}
	}
}

func (c *Client) SubscribePresence(ctx context.Context, mris []string) error {
	c.presenceLock.Lock()
	if c.presenceSubs == nil {
		c.presenceSubs = make(map[string]struct{}, len(mris))
	}
	for _, mri := range mris {
		c.presenceSubs[mri] = struct{}{}
	}
	c.presenceLock.Unlock()
	if len(mris) == 0 {
		return nil
	}
	return c.postPresenceSubscriptions(ctx, mris)
}

func (c *Client) renewPresence(ctx context.Context) {
	c.presenceLock.Lock()
	mris := slices.Collect(maps.Keys(c.presenceSubs))
	c.presenceLock.Unlock()
	if len(mris) == 0 {
		return
	}
	if err := c.postPresenceSubscriptions(ctx, mris); err != nil {
		c.log.Warn().Err(err).Msg("Renewing presence subscriptions failed")
	}
}

func (c *Client) postPresenceSubscriptions(ctx context.Context, mris []string) error {
	surl := c.trouterSURL.Load()
	if surl == nil || *surl == "" {
		return errors.New("trouter is not connected")
	}
	path := "/v1/pubsub/subscriptions/" + url.PathEscape(c.trouterEndpointID())
	for batch := range slices.Chunk(mris, presenceBatchSize) {
		add := make([]map[string]string, len(batch))
		for i, mri := range batch {
			add[i] = map[string]string{"mri": mri}
		}
		err := c.presenceRequest(ctx, http.MethodPost, path, map[string]any{
			"trouterUri":                       *surl + "TeamsUnifiedPresenceService",
			"subscriptionsToAdd":               add,
			"subscriptionsToRemove":            []any{},
			"shouldPurgePreviousSubscriptions": false,
		})
		if err != nil {
			return fmt.Errorf("presence subscribe: %w", err)
		}
	}
	return nil
}

func (c *Client) presenceRequest(ctx context.Context, method, path string, body any) error {
	_, err := c.presenceAnswer(ctx, method, path, body)
	return err
}

func (c *Client) presenceAnswer(ctx context.Context, method, path string, body any) ([]byte, error) {
	token, err := c.scopedToken(ctx, &c.presenceAuth, c.RefreshPresenceToken)
	if err != nil {
		return nil, fmt.Errorf("presence token: %w", err)
	}
	raw, err := json.Marshal(body)
	if err != nil {
		return nil, err
	}
	c.tokenLock.RLock()
	base := firstNonEmpty(c.presenceBase, defaultPresenceBase)
	c.tokenLock.RUnlock()
	req, err := http.NewRequestWithContext(ctx, method, base+path, bytes.NewReader(raw))
	if err != nil {
		return nil, err
	}
	req.Header.Set("Authorization", "Bearer "+token)
	req.Header.Set("Content-Type", "application/json")
	req.Header.Set("Accept", "application/json")
	req.Header.Set("x-ms-client-user-agent", "Teams-V2-Desktop")
	req.Header.Set("x-ms-correlation-id", "1")
	req.Header.Set("x-ms-client-version", presenceClientVersion)
	req.Header.Set("x-ms-endpoint-id", c.trouterEndpointID())
	resp, err := c.http.Do(req)
	if err != nil {
		return nil, withoutURL(&c.log, err)
	}
	defer resp.Body.Close()
	if resp.StatusCode >= 300 {
		data, _ := io.ReadAll(io.LimitReader(resp.Body, 1024))
		c.log.Debug().Str("method", method).Str("path", path).Int("status", resp.StatusCode).Str("body", loggableBody(data)).
			Msg("Teams presence: error")
		return nil, &StatusError{Method: method, URL: path, Status: resp.StatusCode, Body: string(data)}
	}
	data, err := io.ReadAll(io.LimitReader(resp.Body, presenceAnswerMaxBytes+1))
	if err != nil {
		return nil, err
	}
	if len(data) > presenceAnswerMaxBytes {
		return nil, fmt.Errorf("answer over %d bytes", presenceAnswerMaxBytes)
	}
	return data, nil
}

func (c *Client) handlePresencePush(body []byte) {
	var push struct {
		Presence []presenceEntry `json:"presence"`
	}
	if err := json.Unmarshal(body, &push); err != nil {
		c.log.Debug().Err(err).Msg("Trouter: bad presence push")
		return
	}
	for i := range push.Presence {
		entry := &push.Presence[i]
		p, ok := entry.presence()
		if !ok || !c.newPresenceEtag(entry.MRI, entry.Etag) {
			continue
		}
		c.emit(Event{Type: EventTypePresence, Presence: &p}, "")
	}
}

func (c *Client) newPresenceEtag(mri, etag string) bool {
	if etag == "" {
		return true
	}
	c.presenceLock.Lock()
	defer c.presenceLock.Unlock()
	if c.presenceEtags[mri] == etag {
		return false
	}
	if c.presenceEtags == nil {
		c.presenceEtags = make(map[string]string)
	}
	c.presenceEtags[mri] = etag
	return true
}
