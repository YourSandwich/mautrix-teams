// mautrix-teams - A Matrix-Microsoft Teams puppeting bridge.
// Copyright (C) 2024 Tulir Asokan (mautrix-slack)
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
	"errors"
	"fmt"
	"net"
	"sync"
	"time"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/networkid"
	"maunium.net/go/mautrix/bridgev2/status"
	"maunium.net/go/mautrix/event"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

func init() {
	status.BridgeStateHumanErrors.Update(status.BridgeStateErrorMap{
		"msteams-not-logged-in": "Please log in again",
		"msteams-invalid-auth":  "Invalid credentials, please log in again",
		"msteams-connect-error": "Failed to connect to Teams",
		"msteams-connect-retry": "Teams can't be reached, trying again",
		"msteams-token-expired": "Teams session expired, please log in again",
	})
}

type TeamsClient struct {
	Main      *TeamsConnector
	UserLogin *bridgev2.UserLogin
	Client    *msteams.Client
	UserMRI   string

	loopsLock    sync.Mutex
	stopPump     context.CancelFunc
	connecting   chan struct{}
	disconnected bool
	reactions    chan msteams.Event

	liveCallsLock sync.Mutex
	liveCalls     map[id.RoomID]*liveCall
	// The Teams user each room's live state named as its call's starter, kept
	// for the call's end notice; guarded by liveCallsLock.
	callStarters map[id.RoomID]string
	// The IDs of calls Teams is transcribing, whose transcripts go to their
	// rooms once they end.
	transcribed sync.Map

	// Guards this login's meeting notices record; noticesSet wakes the calendar
	// loop when the meeting-notices command changes it.
	noticesLock sync.Mutex
	noticesSet  chan struct{}
	lastRead    *calendarRead

	// presenceRenewal stands in for Client.PresenceRenewalLoop in this package's tests; nil runs the loop.
	presenceRenewal func(context.Context)
}

var (
	_ bridgev2.NetworkAPI                             = (*TeamsClient)(nil)
	_ status.BridgeStateFiller                        = (*TeamsClient)(nil)
	_ bridgev2.PersonalFilteringCustomizingNetworkAPI = (*TeamsClient)(nil)
)

func (tc *TeamsConnector) LoadUserLogin(ctx context.Context, login *bridgev2.UserLogin) error {
	cfg := clientConfig(login)
	client, err := msteams.NewClient(cfg)
	if err != nil {
		return fmt.Errorf("new teams client: %w", err)
	}
	login.Client = &TeamsClient{
		Main:       tc,
		UserLogin:  login,
		Client:     client,
		UserMRI:    cfg.UserMRI,
		reactions:  make(chan msteams.Event, reactionQueueSize),
		noticesSet: make(chan struct{}, 1),
	}
	return nil
}

// clientConfig is the Teams client config a stored login reconnects with.
func clientConfig(login *bridgev2.UserLogin) msteams.ClientConfig {
	meta := login.Metadata.(*UserLoginMetadata)
	cfg := msteams.ClientConfig{
		Personal:          accountKind(login.ID) == "personal",
		TenantID:          meta.TenantID,
		UserMRI:           meta.UserMRI,
		SkypeToken:        meta.SkypeToken,
		AuthToken:         meta.AuthToken,
		RefreshToken:      meta.RefreshToken,
		Logger:            login.Log,
		TrouterEndpointID: meta.TrouterEndpointID,
	}
	if meta.ChatSvcBase != "" {
		cfg.Endpoints.ChatSvcBase = meta.ChatSvcBase
	}
	return cfg
}

func (t *TeamsClient) Connect(_ context.Context) {
	if t.Client == nil {
		t.UserLogin.BridgeState.Send(status.BridgeState{
			StateEvent: status.StateBadCredentials,
			Error:      "msteams-not-logged-in",
		})
		return
	}
	t.connect(t.storingTokens(t.Client.Connect), time.After, t.start)
}

func (t *TeamsClient) storingTokens(attempt func(context.Context) error) func(context.Context) error {
	return func(ctx context.Context) error {
		err := attempt(ctx)
		if err != nil && ctx.Err() == nil {
			t.persistTokens(ctx)
		}
		return err
	}
}

func (t *TeamsClient) connect(attempt func(context.Context) error, after func(time.Duration) <-chan time.Time, start func(context.Context)) {
	t.stopLoops()
	ctx, cancel := context.WithCancel(context.Background())
	ctx = t.UserLogin.Log.With().Str("component", "teams events").Logger().WithContext(ctx)
	done := make(chan struct{})
	t.loopsLock.Lock()
	if t.disconnected {
		t.loopsLock.Unlock()
		cancel()
		return
	}
	t.stopPump, t.connecting = cancel, done
	t.loopsLock.Unlock()
	err := attempt(ctx)
	if err == nil {
		if ctx.Err() == nil {
			start(ctx)
		}
		close(done)
		return
	}
	go func() {
		defer close(done)
		if reconnect(ctx, err, attempt, t.UserLogin.BridgeState.Send, after) {
			start(ctx)
		}
	}()
}

func (t *TeamsClient) stopLoops() {
	t.loopsLock.Lock()
	stop, connecting := t.stopPump, t.connecting
	t.stopPump, t.connecting = nil, nil
	t.loopsLock.Unlock()
	if stop != nil {
		stop()
	}
	if connecting != nil {
		<-connecting
	}
}

func (t *TeamsClient) start(ctx context.Context) {
	t.persistTokens(ctx)
	go t.eventLoop(ctx)
	go resyncLoop(ctx, t.Client.ResyncNeeded(), time.Now, time.After, t.resyncChats)
	go t.reactionLoop(ctx, t.queueReactionSync)
	t.UserLogin.BridgeState.Send(status.BridgeState{StateEvent: status.StateConnected})
	// Watched only once connected, so no connected state follows a refusal.
	go t.reportRefusal(ctx, t.Client.CredentialsRefused(), t.UserLogin.BridgeState.Send)
	go t.syncChats(ctx)
	go t.upcomingMeetingsLoop(ctx)
}

func (t *TeamsClient) reportRefusal(ctx context.Context, refused <-chan error, report func(status.BridgeState)) {
	select {
	case <-ctx.Done():
	case err := <-refused:
		zerolog.Ctx(ctx).Warn().Err(err).Msg("Teams refused the login's credentials")
		report(status.BridgeState{StateEvent: status.StateBadCredentials, Error: "msteams-invalid-auth", Message: err.Error()})
		t.stopLoops()
	}
}

const (
	reconnectFirstWait = 5 * time.Second
	reconnectMaxWait   = 5 * time.Minute
)

func reconnect(ctx context.Context, err error, connect func(context.Context) error,
	report func(status.BridgeState), after func(time.Duration) <-chan time.Time) bool {
	for wait := reconnectFirstWait; ctx.Err() == nil; wait = min(2*wait, reconnectMaxWait) {
		switch {
		case msteams.IsCredentialError(err):
			report(status.BridgeState{StateEvent: status.StateBadCredentials, Error: "msteams-invalid-auth", Message: err.Error()})
			return false
		case !transientConnectError(err):
			report(status.BridgeState{StateEvent: status.StateUnknownError, Error: "msteams-connect-error", Message: err.Error()})
			return false
		}
		zerolog.Ctx(ctx).Warn().Err(err).Dur("retry_in", wait).Msg("Failed to connect to Teams; trying again")
		report(status.BridgeState{StateEvent: status.StateTransientDisconnect, Error: "msteams-connect-retry", Message: err.Error()})
		select {
		case <-ctx.Done():
			return false
		case <-after(wait):
		}
		if err = connect(ctx); err == nil {
			return ctx.Err() == nil
		}
	}
	return false
}

func transientConnectError(err error) bool {
	var netErr net.Error
	return errors.Is(err, msteams.ErrTrouterStart) || errors.As(err, &netErr)
}

func (t *TeamsClient) persistTokens(ctx context.Context) {
	auth, skype := t.Client.SnapshotTokens()
	refresh := t.Client.SnapshotRefresh()
	meta, _ := t.UserLogin.Metadata.(*UserLoginMetadata)
	if meta == nil {
		return
	}
	dirty := false
	if auth != nil && auth.Value != "" && meta.AuthToken != auth.Value {
		meta.AuthToken = auth.Value
		dirty = true
	}
	if skype != nil && skype.Value != "" && meta.SkypeToken != skype.Value {
		meta.SkypeToken = skype.Value
		dirty = true
	}
	if refresh != "" && meta.RefreshToken != refresh {
		meta.RefreshToken = refresh
		dirty = true
	}
	if chatSvc := t.Client.ChatSvcBase(); chatSvc != "" && meta.ChatSvcBase != chatSvc {
		meta.ChatSvcBase = chatSvc
		dirty = true
	}
	if epid := t.Client.TrouterEndpointID(); meta.TrouterEndpointID != epid {
		meta.TrouterEndpointID = epid
		dirty = true
	}
	// Pull the organisation name once per session so the personal space can
	// label itself with the tenant the user is actually logged into.
	if meta.TenantName == "" && t.Client.IsLoggedIn() {
		if name := t.Client.CurrentTenantName(ctx); name != "" {
			meta.TenantName = name
			dirty = true
		}
	}
	if dirty {
		if err := t.UserLogin.Save(ctx); err != nil {
			zerolog.Ctx(ctx).Warn().Err(err).Msg("Failed to persist refreshed Teams tokens")
		}
	}
}

func (t *TeamsClient) Disconnect() {
	t.leaveLiveCalls(t.UserLogin.Log.WithContext(context.Background()))
	t.loopsLock.Lock()
	t.disconnected = true
	t.loopsLock.Unlock()
	t.stopLoops()
	if t.Client != nil {
		_ = t.Client.Close()
	}
}

func (t *TeamsClient) IsLoggedIn() bool {
	return t.Client != nil && t.Client.IsLoggedIn()
}

func (t *TeamsClient) LogoutRemote(ctx context.Context) {
	t.Disconnect()
	meta := t.UserLogin.Metadata.(*UserLoginMetadata)
	meta.SkypeToken = ""
	meta.AuthToken = ""
	meta.RefreshToken = ""
}

func (t *TeamsClient) IsThisUser(ctx context.Context, userID networkid.UserID) bool {
	return teamsid.ParseUserID(userID) == t.UserMRI
}

func (t *TeamsClient) CustomizePersonalFilteringSpace(req *mautrix.ReqCreateRoom) {
	name := "Microsoft Teams"
	topic := "Your Microsoft Teams bridged chats"
	if meta, ok := t.UserLogin.Metadata.(*UserLoginMetadata); ok && meta.TenantName != "" {
		name = meta.TenantName
		topic = fmt.Sprintf("%s (Microsoft Teams)", meta.TenantName)
	}
	req.Name = name
	req.Topic = topic
	// Force the teams logo onto the space avatar. The framework only pulls
	// NetworkIcon at room-create time; if the icon upload hadn't finished by
	// then we'd have no avatar at all. Refresh it here just in case.
	if icon := t.Main.currentNetworkIcon(); icon != "" {
		for _, ev := range req.InitialState {
			if ev.Type == event.StateRoomAvatar {
				if c, ok := ev.Content.Parsed.(*event.RoomAvatarEventContent); ok {
					c.URL = icon
					return
				}
			}
		}
		req.InitialState = append(req.InitialState, &event.Event{
			Type:    event.StateRoomAvatar,
			Content: event.Content{Parsed: &event.RoomAvatarEventContent{URL: icon}},
		})
	}
}

func (t *TeamsClient) FillBridgeState(state status.BridgeState) status.BridgeState {
	if state.Info == nil {
		state.Info = make(map[string]any)
	}
	state.Info["teams_user_mri"] = t.UserMRI
	state.Info["real_login_id"] = t.UserLogin.ID
	return state
}

const (
	// message_loss arrives in bursts around a reconnect; one catch-up covers them.
	resyncDelay = 10 * time.Second
	// A flapping socket asks again after each reconnect; each resync reads the chat list.
	minResyncGap = 5 * time.Minute
)

// resyncLoop runs one chat resync for a burst of signals, resyncDelay after its first, and at most one per
// minResyncGap: a signal inside the gap waits for its end. A signal while it waits is covered by that resync.
func resyncLoop(ctx context.Context, signals <-chan struct{}, now func() time.Time,
	after func(time.Duration) <-chan time.Time, resync func(context.Context)) {
	var last time.Time
	for {
		select {
		case <-ctx.Done():
			return
		case <-signals:
		}
		select {
		case <-ctx.Done():
			return
		case <-after(max(resyncDelay, last.Add(minResyncGap).Sub(now()))):
		}
		select {
		case <-signals:
		default:
		}
		last = now()
		resync(ctx)
	}
}

func (t *TeamsClient) eventLoop(ctx context.Context) {
	log := zerolog.Ctx(ctx)
	log.Debug().Msg("Teams event loop started")
	for {
		select {
		case <-ctx.Done():
			log.Debug().Msg("Teams event loop stopped")
			return
		case ev, ok := <-t.Client.Events():
			if !ok {
				log.Debug().Msg("Teams event channel closed")
				return
			}
			t.HandleTeamsEvent(ctx, ev)
		case inc := <-t.Client.IncomingCalls():
			if t.Main.Config.Calls.ElementCall {
				go t.ringIncomingCall(ctx, inc)
			}
		}
	}
}

func (t *TeamsClient) displayName() string {
	return t.UserLogin.Metadata.(*UserLoginMetadata).DisplayName
}

func (t *TeamsClient) splitPortals() bool {
	return t.Main.br.Config.SplitPortals
}
