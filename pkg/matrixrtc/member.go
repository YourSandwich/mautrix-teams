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
package matrixrtc

import (
	"context"
	"errors"
	"fmt"
	"net"
	"net/url"
	"os"
	"sync"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"
)

// Element Call's defaults: the homeserver sends the leave 10 s after the last
// restart, and the member restarts it every 5 s.
const (
	leaveDelay    = 10 * time.Second
	restartPeriod = 5 * time.Second
)

// Client is the part of a (ghost's) Matrix client a membership needs.
type Client interface {
	SendStateEvent(ctx context.Context, roomID id.RoomID, eventType event.Type, stateKey string, content any, extra ...mautrix.ReqSendEvent) (*mautrix.RespSendEvent, error)
	UpdateDelayedEvent(ctx context.Context, req *mautrix.ReqUpdateDelayedEvent) (*mautrix.RespUpdateDelayedEvent, error)
}

// Member is one user's call membership in a room, kept alive until Leave.
type Member struct {
	EventID id.EventID

	cli       Client
	roomID    id.RoomID
	userID    id.UserID
	deviceID  string
	transport Transport
	created   time.Time
	delayID   id.DelayID
	log       zerolog.Logger

	stop     chan struct{}
	stopOnce sync.Once
	done     chan struct{}
}

// Join schedules the delayed leave first, so a crash never leaves a stale
// member, then sends the membership and keeps both alive in the background.
func Join(ctx context.Context, cli Client, roomID id.RoomID, userID id.UserID, deviceID string, transport Transport) (*Member, error) {
	m := &Member{
		cli:       cli,
		roomID:    roomID,
		userID:    userID,
		deviceID:  deviceID,
		transport: transport,
		created:   time.Now(),
		log:       zerolog.Ctx(ctx).With().Stringer("room_id", roomID).Logger(),
		stop:      make(chan struct{}),
		done:      make(chan struct{}),
	}
	stateKey := StateKey(userID, deviceID)
	delayed, err := cli.SendStateEvent(ctx, roomID, MemberEvent, stateKey, map[string]any{}, mautrix.ReqSendEvent{UnstableDelay: leaveDelay})
	if err != nil {
		m.warn(err, "Homeserver refused a delayed leave; a crash would leave the membership until it expires")
	} else {
		m.delayID = delayed.UnstableDelayID
	}
	resp, err := cli.SendStateEvent(ctx, roomID, MemberEvent, stateKey, memberContent(userID, deviceID, transport, m.created, membershipLifetime))
	if err != nil {
		m.cancelDelayedLeave(ctx)
		return nil, err
	}
	m.EventID = resp.EventID
	go m.keepAlive()
	return m, nil
}

func (m *Member) keepAlive() {
	defer close(m.done)
	restart := time.NewTicker(restartPeriod)
	defer restart.Stop()
	refresh := time.NewTicker(membershipLifetime - time.Minute)
	defer refresh.Stop()
	renewals := 1
	for {
		select {
		case <-m.stop:
			return
		case <-restart.C:
			if m.delayID == "" {
				continue
			}
			if _, err := m.cli.UpdateDelayedEvent(context.Background(), &mautrix.ReqUpdateDelayedEvent{DelayID: m.delayID, Action: event.DelayActionRestart}); err != nil {
				m.warn(err, "Failed to restart the delayed leave")
			}
		case <-refresh.C:
			renewals++
			content := memberContent(m.userID, m.deviceID, m.transport, m.created, membershipLifetime*time.Duration(renewals))
			if _, err := m.cli.SendStateEvent(context.Background(), m.roomID, MemberEvent, StateKey(m.userID, m.deviceID), content); err != nil {
				m.warn(err, "Failed to renew the call membership")
			}
		}
	}
}

// Leave ends the membership, through the delayed leave when there is one. A
// nil Member, for a call member that hasn't joined yet, has nothing to end.
func (m *Member) Leave(ctx context.Context) error {
	if m == nil {
		return nil
	}
	m.stopOnce.Do(func() { close(m.stop) })
	<-m.done
	if m.delayID != "" {
		if _, err := m.cli.UpdateDelayedEvent(ctx, &mautrix.ReqUpdateDelayedEvent{DelayID: m.delayID, Action: event.DelayActionSend}); err == nil {
			return nil
		}
	}
	_, err := m.cli.SendStateEvent(ctx, m.roomID, MemberEvent, StateKey(m.userID, m.deviceID), map[string]any{})
	return err
}

func (m *Member) cancelDelayedLeave(ctx context.Context) {
	if m.delayID == "" {
		return
	}
	if _, err := m.cli.UpdateDelayedEvent(ctx, &mautrix.ReqUpdateDelayedEvent{DelayID: m.delayID, Action: event.DelayActionCancel}); err != nil {
		m.warn(err, "Failed to cancel the delayed leave")
	}
}

// warn logs a failure by its class alone; a debug line with the same message names the member and the whole error.
func (m *Member) warn(err error, msg string) {
	m.log.Warn().Err(LogError(err)).Msg(msg)
	m.log.Debug().Err(err).Stringer("member", m.userID).Msg(msg)
}

// LogError is err for logs above debug: a homeserver's answer by its errcode and HTTP status without its text, a
// failed request without its URL, address or host name. The whole err belongs on a debug line beside it.
func LogError(err error) error {
	var httpErr mautrix.HTTPError
	if !errors.As(err, &httpErr) || httpErr.Response == nil {
		return withoutURL(err)
	}
	text := fmt.Sprintf("HTTP %d", httpErr.Response.StatusCode)
	switch {
	case httpErr.RespError != nil:
		text = fmt.Sprintf("%s (%s)", httpErr.RespError.ErrCode, text)
	case httpErr.Message != "":
		text = fmt.Sprintf("%s (%s)", httpErr.Message, text)
	}
	return &classError{text: text, cause: err}
}

// withoutURL is a request's transport error without the address *url.Error writes into its text; what failed stays
// wrapped for errors.Is and errors.As.
func withoutURL(err error) error {
	var ue *url.Error
	if !errors.As(err, &ue) {
		return err
	}
	return &classError{text: ue.Op + ": " + causeClass(ue.Err), cause: err}
}

// causeClass names a transport failure without the address or host name a dial or lookup error writes.
func causeClass(err error) string {
	var dnsErr *net.DNSError
	if errors.As(err, &dnsErr) {
		switch {
		case dnsErr.IsNotFound:
			return "lookup: no such host"
		case dnsErr.IsTimeout:
			return "lookup: timeout"
		case dnsErr.IsTemporary:
			return "lookup: temporary failure"
		}
		return "lookup: failed"
	}
	var opErr *net.OpError
	if !errors.As(err, &opErr) {
		return err.Error()
	}
	text := opErr.Op + " " + opErr.Net
	var sysErr *os.SyscallError
	switch {
	case errors.As(opErr.Err, &sysErr) && sysErr.Err != nil:
		return text + ": " + sysErr.Err.Error()
	case opErr.Err != nil:
		return text + ": " + opErr.Err.Error()
	}
	return text
}

// classError is an error whose text names only its class; Unwrap keeps the whole error for errors.Is and errors.As.
type classError struct {
	text  string
	cause error
}

func (e *classError) Error() string { return e.text }

func (e *classError) Unwrap() error { return e.cause }
