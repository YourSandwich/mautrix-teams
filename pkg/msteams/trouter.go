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
	"compress/gzip"
	"context"
	"crypto/rand"
	"encoding/base64"
	"encoding/hex"
	"encoding/json"
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"strings"
	"sync/atomic"
	"time"

	"github.com/coder/websocket"
)

// Trouter is Microsoft's push-notification service. Lifecycle: POST /v4/a ->
// GET socket.io/1/ -> WS socket.io/1/websocket; then authenticate, register
// transports, ping every 30s, reconnect on close.

const (
	trouterRegistrarURL    = "https://teams.microsoft.com/registrar/prod/V2/registrations"
	trouterRegistrationTTL = 86400
	trouterPingInterval    = 30 * time.Second
	trouterClientVersion   = "27/24070119616"
	trouterTCCV            = "2024.23.01.2"
	// Teams' 1,000-person meetings at the roster's 4.5 KB per person come to about 4.5 MB.
	trouterBodyLimit = 8 << 20
	// Base64 of gzip's magic and its one method, 1f 8b 08; no JSON starts with H.
	gzipBase64Magic = "H4sI"
)

var errBodyTooLarge = fmt.Errorf("unpacks to more than %d bytes", trouterBodyLimit)

// Personal accounts get chat events through the Skype Trouter and registrar.
const (
	consumerTrouterHost  = "https://go.trouter.skype.com/"
	consumerRegistrarURL = "https://edge.skype.com/registrar/prod/v2/registrations"
)

type trouterInfo struct {
	SocketIO      string            `json:"socketio"`
	SURL          string            `json:"surl"`
	ConnectParams map[string]string `json:"connectparams"`
	CCID          string            `json:"ccid,omitempty"`
}

func (c *Client) startTrouter(ctx context.Context) error {
	endpoint := c.trouterEndpointID()
	c.log.Debug().Str("epid", endpoint).Msg("Starting Trouter")

	conn, info, err := c.trouterConnect(ctx, endpoint)
	if err != nil {
		return err
	}
	c.trouterEndpoint.Store(&endpoint)

	c.wg.Add(1)
	go c.runTrouter(conn, info, endpoint)
	return nil
}

func (c *Client) trouterConnect(ctx context.Context, endpoint string) (*websocket.Conn, *trouterInfo, error) {
	info, err := c.trouterRegister(ctx, endpoint)
	if err != nil {
		return nil, nil, fmt.Errorf("register: %w", err)
	}
	sessionID, err := c.trouterSession(ctx, info, endpoint)
	if err != nil {
		return nil, nil, fmt.Errorf("session: %w", err)
	}
	conn, err := c.trouterDial(ctx, info, sessionID, endpoint)
	if err != nil {
		return nil, nil, fmt.Errorf("dial: %w", err)
	}
	c.trouterSURL.Store(&info.SURL)
	return conn, info, nil
}

func (c *Client) TrouterEndpointID() string {
	return c.trouterEndpointID()
}

// trouterEndpointID returns a stable per-Client endpoint UUID, reused across reconnects.
func (c *Client) trouterEndpointID() string {
	if v := c.trouterEndpoint.Load(); v != nil {
		return *v
	}
	id := newUUIDv4()
	c.trouterEndpoint.Store(&id)
	return id
}

func (c *Client) trouterRegister(ctx context.Context, endpoint string) (*trouterInfo, error) {
	info, err := c.trouterRegisterOnce(ctx, endpoint)
	if errors.Is(err, ErrTokenExpired) {
		if rerr := c.RefreshSkypeToken(ctx); rerr != nil {
			return nil, fmt.Errorf("refresh skype for trouter: %w", rerr)
		}
		info, err = c.trouterRegisterOnce(ctx, endpoint)
	}
	return info, err
}

func (c *Client) trouterRegisterOnce(ctx context.Context, endpoint string) (*trouterInfo, error) {
	skype := c.skypeTokenValue()
	if skype == "" {
		return nil, ErrUnauthorized
	}

	u := c.trouterHost() + "v4/a?epid=" + url.QueryEscape(endpoint)
	req, err := http.NewRequestWithContext(ctx, "POST", u, nil)
	if err != nil {
		return nil, err
	}
	req.Header.Set("X-Skypetoken", skype)
	req.Header.Set("Content-Length", "0")
	req.Header.Set("User-Agent", c.cfg.UserAgent)

	resp, err := c.http.Do(req)
	if err != nil {
		return nil, fmt.Errorf("trouter /v4/a: %w", withoutURL(&c.log, err))
	}
	defer resp.Body.Close()
	body, _ := io.ReadAll(io.LimitReader(resp.Body, 65536))
	if resp.StatusCode == http.StatusUnauthorized {
		return nil, ErrTokenExpired
	}
	if resp.StatusCode >= 400 {
		return nil, c.statusRefusal("trouter /v4/a", resp.StatusCode, body)
	}
	var info trouterInfo
	if err := json.Unmarshal(body, &info); err != nil {
		return nil, fmt.Errorf("decode trouter info: %w", err)
	}
	if info.SocketIO == "" {
		info.SocketIO = c.trouterHost()
	}
	if info.SURL == "" {
		return nil, fmt.Errorf("trouter info missing surl")
	}
	return &info, nil
}

func (c *Client) trouterHost() string {
	if c.trouterHostForTest != "" {
		return c.trouterHostForTest
	}
	if c.cfg.Personal {
		return consumerTrouterHost
	}
	return "https://go.trouter.teams.microsoft.com/"
}

func (c *Client) trouterSession(ctx context.Context, info *trouterInfo, endpoint string) (string, error) {
	skype := c.skypeTokenValue()
	q := trouterCommonQuery(info, endpoint, c.trouterCount.Add(1))
	u := strings.TrimRight(info.SocketIO, "/") + "/socket.io/1/?" + q.Encode()

	req, err := http.NewRequestWithContext(ctx, "GET", u, nil)
	if err != nil {
		return "", err
	}
	req.Header.Set("X-Skypetoken", skype)
	req.Header.Set("User-Agent", c.cfg.UserAgent)

	resp, err := c.http.Do(req)
	if err != nil {
		return "", fmt.Errorf("socket.io session: %w", withoutURL(&c.log, err))
	}
	defer resp.Body.Close()
	body, _ := io.ReadAll(io.LimitReader(resp.Body, 4096))
	if resp.StatusCode >= 400 {
		return "", c.statusRefusal("socket.io session", resp.StatusCode, body)
	}
	// Body shape: "<sid>:<heartbeat>:<close>:websocket,xhr-polling"
	parts := strings.SplitN(string(body), ":", 2)
	if parts[0] == "" {
		c.log.Debug().Str("body", loggableBody(body)).Msg("socket.io session answer without a sid")
		return "", errors.New("socket.io session: empty sid in the answer")
	}
	return parts[0], nil
}

func (c *Client) trouterDial(ctx context.Context, info *trouterInfo, sessionID, endpoint string) (*websocket.Conn, error) {
	skype := c.skypeTokenValue()
	q := trouterCommonQuery(info, endpoint, c.trouterCount.Add(1))
	u := strings.TrimRight(info.SocketIO, "/") + "/socket.io/1/websocket/" + sessionID + "?" + q.Encode()
	// socket.io uses http(s):// in the connect URL; coder/websocket accepts it.

	hdr := http.Header{}
	hdr.Set("X-Skypetoken", skype)
	hdr.Set("User-Agent", c.cfg.UserAgent)

	conn, _, err := websocket.Dial(ctx, u, &websocket.DialOptions{
		HTTPClient: c.http,
		HTTPHeader: hdr,
	})
	if err != nil {
		return nil, fmt.Errorf("websocket dial: %w", err)
	}
	conn.SetReadLimit(trouterBodyLimit)
	return conn, nil
}

func trouterCommonQuery(info *trouterInfo, endpoint string, conNum uint64) url.Values {
	q := url.Values{}
	q.Set("v", "v4")
	for k, v := range info.ConnectParams {
		q.Set(k, v)
	}
	q.Set("tc", fmt.Sprintf(`{"cv":"%s","ua":"TeamsCDL","hr":"","v":"%s"}`, trouterTCCV, trouterClientVersion))
	q.Set("con_num", fmt.Sprintf("%d_%d", time.Now().UnixMilli(), conNum))
	q.Set("epid", endpoint)
	if info.CCID != "" {
		q.Set("ccid", info.CCID)
	}
	q.Set("auth", "true")
	q.Set("timeout", "40")
	return q
}

const (
	trouterFirstWait = 5 * time.Second
	trouterMaxWait   = 5 * time.Minute
	// Three answered pings missed: a socket this quiet is dead or deaf, though TCP has not said so.
	trouterSilenceLimit = 100 * time.Second
)

// trouterSilentError ends a session that sent no frame for longer than trouterSilenceLimit.
type trouterSilentError struct{ silent time.Duration }

func (e *trouterSilentError) Error() string {
	return fmt.Sprintf("no frame for %s", e.silent)
}

// trouterRegistrationError ends a session whose registration failed at step (connect or renewal): unregistered,
// its socket stays up but receives no pushes.
type trouterRegistrationError struct {
	step string
	err  error
}

func (e *trouterRegistrationError) Error() string {
	return "registration at " + e.step + ": " + e.err.Error()
}

func (e *trouterRegistrationError) Unwrap() error { return e.err }

// registrarStatusError is a registrar's answer other than 2xx to one app's registration.
type registrarStatusError struct {
	app    string
	status int
}

func (e *registrarStatusError) Error() string {
	return fmt.Sprintf("registrar %s: %d", e.app, e.status)
}

// trouterTick is one ping tick of a session: the reason to end it, or nil once the ping went out.
func trouterTick(now, lastFrame time.Time, ping func() error) error {
	if silent := now.Sub(lastFrame); silent > trouterSilenceLimit {
		return &trouterSilentError{silent: silent}
	}
	if err := ping(); err != nil {
		return fmt.Errorf("ping write: %w", err)
	}
	return nil
}

// runTrouter is the long-running goroutine that drains the WS, sends pings,
// and reconnects on failure. Returns when the Client is torn down or gives up on its credentials.
func (c *Client) runTrouter(conn *websocket.Conn, info *trouterInfo, endpoint string) {
	defer c.wg.Done()
	wait := trouterFirstWait
	for reconnected := false; ; reconnected = true {
		up, err := c.trouterSession1(conn, info, endpoint, reconnected)
		conn.Close(websocket.StatusNormalClosure, "")
		if c.stopCtx.Err() != nil {
			return
		}
		c.logTrouterSessionEnd(err)
		// A session that came up registered, so a failure after it (a renewal refused included) retries on the short
		// wait; a registration refused at connect ends the session before it is up, so a failing registrar keeps it.
		if up {
			wait = trouterFirstWait
		}
		if conn, info, wait, err = c.trouterReconnect(endpoint, wait); err != nil {
			if IsCredentialError(err) {
				c.log.Warn().Err(err).Msg("Trouter reconnect met a credential error; giving up")
				c.refuseCredentials(err)
			}
			return
		}
	}
}

func (c *Client) logTrouterSessionEnd(err error) {
	var silent *trouterSilentError
	var unregistered *trouterRegistrationError
	var refused *registrarStatusError
	switch {
	case errors.As(err, &silent):
		c.log.Warn().Int64("silent_s", int64(silent.silent/time.Second)).Msg("Trouter silent too long; reconnecting")
	case errors.As(err, &unregistered) && errors.As(err, &refused):
		c.log.Warn().Str("step", unregistered.step).Str("app", refused.app).Int("status", refused.status).
			Msg("Trouter registration failed; reconnecting")
	case errors.As(err, &unregistered):
		c.log.Warn().Str("step", unregistered.step).Msg("Trouter registration failed; reconnecting")
	case err != nil:
		c.log.Warn().Err(err).Msg("Trouter session ended; reconnecting")
	}
}

func (c *Client) trouterReconnect(endpoint string, wait time.Duration) (*websocket.Conn, *trouterInfo, time.Duration, error) {
	for {
		select {
		case <-c.stopCtx.Done():
			return nil, nil, wait, c.stopCtx.Err()
		case <-c.trouterWait(wait):
		}
		wait = min(2*wait, trouterMaxWait)
		err := c.ensureFreshTokens(c.stopCtx, true, true)
		if err == nil {
			var conn *websocket.Conn
			var info *trouterInfo
			if conn, info, err = c.trouterConnect(c.stopCtx, endpoint); err == nil {
				return conn, info, wait, nil
			}
		}
		if IsCredentialError(err) || c.stopCtx.Err() != nil {
			return nil, nil, wait, err
		}
		c.log.Warn().Err(err).Dur("retry_in", wait).Msg("Trouter reconnect failed")
	}
}

// trouterSession1 drains one socket until it fails, falls silent or the client stops; after a reconnect, the session
// coming up asks for a chat resync, for what the gap between the sockets missed.
func (c *Client) trouterSession1(conn *websocket.Conn, info *trouterInfo, endpoint string, reconnected bool) (up bool, err error) {
	ctx, cancel := context.WithCancelCause(c.stopCtx)
	defer cancel(nil)
	var lastFrame atomic.Int64
	lastFrame.Store(c.trouterNow().UnixNano())

	// Ping ticker, sent on socket.io message channel #5; a silent socket or a failed ping ends the session.
	c.wg.Add(1)
	go func() {
		defer c.wg.Done()
		ticks, stop := c.trouterTicks(trouterPingInterval)
		defer stop()
		ping := func() error { return c.trouterSendSequential(ctx, conn, `{"name":"ping"}`) }
		for {
			select {
			case <-ctx.Done():
				return
			case <-ticks:
				if cause := trouterTick(c.trouterNow(), time.Unix(0, lastFrame.Load()), ping); cause != nil {
					cancel(cause)
					return
				}
			}
		}
	}()

	// Re-registration ticker. Reuses the open socket; only the registrar
	// POST refreshes (it doesn't drop the WS). A failed renewal ends the session.
	c.wg.Add(1)
	go func() {
		defer c.wg.Done()
		ticks, stop := c.trouterTicks(time.Duration(trouterRegistrationTTL-60) * time.Second)
		defer stop()
		for {
			select {
			case <-ctx.Done():
				return
			case <-ticks:
				if err := c.trouterRegisterTransports(ctx, info.SURL, endpoint); err != nil {
					cancel(&trouterRegistrationError{step: "renewal", err: err})
					return
				}
			}
		}
	}()

	for {
		typ, data, err := conn.Read(ctx)
		if err != nil {
			if cause := context.Cause(ctx); ctx.Err() != nil && c.stopCtx.Err() == nil {
				return up, cause
			}
			return up, err
		}
		lastFrame.Store(c.trouterNow().UnixNano())
		if typ != websocket.MessageText {
			continue
		}
		by, err := c.handleTrouterFrame(ctx, conn, info, endpoint, data)
		if err != nil {
			return up, err
		}
		if by != "" && !up {
			up = true
			c.log.Debug().Str("by", by).Msg("Trouter session confirmed up")
			if reconnected {
				c.requestResync()
			}
		}
	}
}

// handleTrouterFrame decodes one socket.io v0.9 frame. Format
// "{type}:{id?}{+?}:{endpoint?}:{payload?}" - 1=connect, 2=heartbeat,
// 3=ephemeral, 5=sequential, 6=ack. A failed registration at connect is the session's end.
func (c *Client) handleTrouterFrame(ctx context.Context, conn *websocket.Conn, info *trouterInfo, endpoint string, frame []byte) (upBy string, err error) {
	if len(frame) == 0 {
		return "", nil
	}
	c.log.Trace().Str("kind", string(frame[:1])).Int("len", len(frame)).Msg("Trouter frame")
	switch frame[0] {
	case '1':
		c.log.Debug().Msg("Trouter session up; authenticating and registering transports")
		if err := c.trouterSendAuth(ctx, conn, info); err != nil {
			c.log.Warn().Err(err).Msg("Trouter authenticate write failed")
			return "", nil
		}
		if err := c.trouterSendActive(ctx, conn, true); err != nil {
			c.log.Debug().Err(err).Msg("Trouter user.activity failed")
		}
		if err := c.trouterRegisterTransports(ctx, info.SURL, endpoint); err != nil {
			return "", &trouterRegistrationError{step: "connect", err: err}
		}
		// Presence subscriptions name the socket address, which changes here.
		go c.renewPresence(ctx)
	case '2':
		_ = conn.Write(ctx, websocket.MessageText, []byte("2::"))
	case '3':
		if payload := payloadAfter3Colons(frame); payload != nil {
			c.handleTrouterRequest(ctx, conn, payload)
		}
		return "request", nil
	case '5':
		// Trouter redelivers event frames that aren't acked.
		if id := socketIOAckID(frame); id != "" {
			_ = conn.Write(ctx, websocket.MessageText, []byte("6:"+id+"::"))
		}
		if payload := payloadAfter3Colons(frame); payload != nil {
			c.handleTrouterEvent(payload)
		}
	case '6':
		if _, args, _ := bytes.Cut(payloadAfter3Colons(frame), []byte("+")); bytes.Equal(args, []byte(`["pong"]`)) {
			return "pong", nil
		}
	default:
		c.log.Debug().Str("frame_prefix", string(frame[:1])).Int("len", len(frame)).Msg("Trouter: unknown frame")
	}
	return "", nil
}

func socketIOAckID(frame []byte) string {
	rest, ok := bytes.CutPrefix(frame, []byte("5:"))
	if !ok {
		return ""
	}
	id, _, ok := bytes.Cut(rest, []byte(":"))
	if !ok || len(id) == 0 {
		return ""
	}
	for _, b := range id {
		if b < '0' || b > '9' {
			return ""
		}
	}
	return string(id)
}

// payloadAfter3Colons returns the bytes after the third ':' in a socket.io
// frame, or nil if the frame is malformed.
func payloadAfter3Colons(frame []byte) []byte {
	colons := 0
	for i, b := range frame {
		if b == ':' {
			colons++
			if colons == 3 {
				return frame[i+1:]
			}
		}
	}
	return nil
}

// trouterRequest is the JSON body inside a "3:::" frame (incoming HTTP-like
// request from the chat service).
type trouterRequest struct {
	ID      json.Number       `json:"id"`
	Method  string            `json:"method"`
	URL     string            `json:"url"`
	Headers map[string]string `json:"headers"`
	Body    string            `json:"body"`
}

func (c *Client) handleTrouterRequest(ctx context.Context, conn *websocket.Conn, payload []byte) {
	var req trouterRequest
	if err := json.Unmarshal(payload, &req); err != nil {
		c.log.Debug().Err(err).Msg("Trouter: bad request JSON")
		return
	}
	reply, _ := json.Marshal(c.trouterReply(&req))
	_ = conn.Write(ctx, websocket.MessageText, append([]byte("3:::"), reply...))

	// Roster updates came gzipped without X-Microsoft-Skype-Content-Encoding.
	if !strings.HasPrefix(req.Body, gzipBase64Magic) {
		c.dispatchTrouterRequest(req.URL, []byte(req.Body))
		return
	}
	body, err := gunzipBase64(req.Body)
	if err != nil {
		c.log.Warn().Err(err).Msg("Trouter: dropped a gzipped body that didn't unpack")
		c.log.Debug().Str("url", req.URL).Msg("Trouter: the request whose body didn't unpack")
		return
	}
	c.dispatchTrouterRequest(req.URL, body)
}

func (c *Client) trouterReply(req *trouterRequest) map[string]any {
	reply := map[string]any{"id": req.ID, "status": 200, "body": ""}
	if !strings.Contains(req.URL, "/callAgent/") {
		return reply
	}
	if call := c.callForCallback(req.URL); call != nil && strings.HasSuffix(req.URL, "/call/acceptance/") {
		reply["headers"], reply["body"] = call.acceptanceReply(req.Headers)
	} else if headers := callAgentEcho(req.Headers); len(headers) > 0 {
		reply["headers"] = headers
	}
	return reply
}

// callAgentEcho is the header echo of every callAgent callback reply, the
// acceptance's included: the ids the request carried, its MS-CV one level deeper.
func callAgentEcho(requestHeaders map[string]string) map[string]string {
	headers := map[string]string{}
	for _, name := range []string{"X-Microsoft-Skype-Chain-ID", "X-Microsoft-Skype-Message-ID", "trouter-request"} {
		if v := requestHeaders[name]; v != "" {
			headers[name] = v
		}
	}
	if cv := requestHeaders["MS-CV"]; cv != "" {
		headers["MS-CV"] = cv + ".0"
	}
	return headers
}

func gunzipBase64(s string) ([]byte, error) {
	decoded, err := base64.StdEncoding.DecodeString(s)
	if err != nil {
		return nil, fmt.Errorf("base64: %w", err)
	}
	gz, err := gzip.NewReader(bytes.NewReader(decoded))
	if err != nil {
		return nil, fmt.Errorf("gzip: %w", err)
	}
	defer gz.Close()
	body, err := io.ReadAll(io.LimitReader(gz, trouterBodyLimit+1))
	switch {
	case err != nil:
		return nil, fmt.Errorf("gzip: %w", err)
	case len(body) > trouterBodyLimit:
		return nil, fmt.Errorf("gzip: %w", errBodyTooLarge)
	}
	return body, nil
}

// trouterEvent is the JSON body inside a "5:N+::" frame (out-of-band signal
// from Trouter itself, e.g. message_loss).
type trouterEvent struct {
	Name string            `json:"name"`
	Args []json.RawMessage `json:"args"`
}

func (c *Client) handleTrouterEvent(payload []byte) {
	var ev trouterEvent
	if err := json.Unmarshal(payload, &ev); err != nil {
		return
	}
	if ev.Name == "trouter.message_loss" {
		c.log.Warn().Msg("Trouter signalled message_loss; requesting chat resync")
		c.requestResync()
	}
}

func (c *Client) dispatchTrouterRequest(reqURL string, body []byte) {
	switch {
	case strings.HasSuffix(reqURL, "/messaging"):
		var env struct {
			Type         string          `json:"type"`
			ResourceType string          `json:"resourceType"`
			Resource     json.RawMessage `json:"resource"`
			Time         time.Time       `json:"time"`
		}
		if err := json.Unmarshal(body, &env); err != nil {
			c.log.Debug().Err(err).Msg("Trouter: bad EventMessage body")
			return
		}
		if env.Type != "EventMessage" {
			return
		}
		c.handleEventMessage(env.ResourceType, env.Resource)
	case strings.HasSuffix(reqURL, "/TeamsUnifiedPresenceService"), strings.HasSuffix(reqURL, "/unifiedPresenceService"):
		c.handlePresencePush(body)
	case strings.Contains(reqURL, "/NGCallManagerWin"),
		strings.Contains(reqURL, "/SkypeSpacesWeb"):
		c.handleRingFrame(body)
	case strings.Contains(reqURL, "/callAgent/"):
		if call := c.callForCallback(reqURL); call != nil {
			call.handleCallback(reqURL, body)
			return
		}
		c.handleCallAgentFrame(reqURL, body)
	case strings.HasSuffix(reqURL, "/tpsUpdate/calendar"):
		select {
		case c.calendarChanged <- struct{}{}:
		default:
		}
	default:
		c.log.Debug().Str("url", reqURL).Int("len", len(body)).Msg("Trouter: unhandled endpoint")
	}
}

// handleRingFrame decodes a live ring payload. NGCallManagerWin gzips+base64s
// the JSON in "cp"; SkypeSpacesWeb base64s the same JSON in "gp".
func (c *Client) handleRingFrame(body []byte) {
	var outer struct {
		GP string `json:"gp"`
		CP string `json:"cp"`
	}
	if err := json.Unmarshal(body, &outer); err != nil {
		return
	}
	var decoded []byte
	var err error
	switch {
	case outer.GP != "":
		decoded, err = base64.StdEncoding.DecodeString(outer.GP)
	case outer.CP != "":
		decoded, err = gunzipBase64(outer.CP)
	default:
		return
	}
	if err != nil {
		return
	}
	var inv struct {
		CallNotification struct {
			From struct {
				ID          string `json:"id"`
				DisplayName string `json:"displayName"`
			} `json:"from"`
			To struct {
				ID            string `json:"id"`
				DisplayName   string `json:"displayName"`
				ParticipantID string `json:"participantId"`
			} `json:"to"`
			Links struct {
				Attach string `json:"attach"`
			} `json:"links"`
			MediaContent struct {
				ContentType string `json:"contentType"`
				Blob        string `json:"blob"`
				MediaLegID  string `json:"mediaLegId"`
			} `json:"mediaContent"`
		} `json:"callNotification"`
		ConversationInvitation struct {
			ConversationController string `json:"conversationController"`
			IsMultiParty           bool   `json:"isMultiParty"`
			IsBroadcast            bool   `json:"isBroadcast"`
		} `json:"conversationInvitation"`
		DebugContent struct {
			CallID string `json:"callId"`
		} `json:"debugContent"`
	}
	if err := json.Unmarshal(decoded, &inv); err != nil {
		return
	}
	self := c.UserMRI()
	from := inv.CallNotification.From.ID
	if from == "" || from == self {
		return
	}
	if inv.ConversationInvitation.IsMultiParty || inv.ConversationInvitation.IsBroadcast {
		return
	}
	threadID := DM1on1ThreadID(self, from)
	if threadID == "" {
		return
	}
	if !c.shouldEmitRing(inv.DebugContent.CallID) {
		return
	}
	now := time.Now()
	cl := &CallLog{
		CallID:         inv.DebugContent.CallID,
		Direction:      "incoming",
		State:          "ringing",
		Type:           "twoParty",
		OriginatorMRI:  from,
		OriginatorName: inv.CallNotification.From.DisplayName,
		TargetMRI:      inv.CallNotification.To.ID,
		TargetName:     inv.CallNotification.To.DisplayName,
		StartTime:      now,
	}
	id := cl.CallID
	if id == "" {
		id = FormatTeamsTime(now)
	}
	c.emit(Event{
		Type:      EventTypeCall,
		ThreadID:  threadID,
		Timestamp: now,
		Message: &Message{
			ID:          id,
			ThreadID:    threadID,
			From:        from,
			MessageType: "ring",
			Created:     now,
			CallLog:     cl,
		},
	}, inv.CallNotification.From.DisplayName)
	n := inv.CallNotification
	if n.Links.Attach == "" || n.MediaContent.Blob == "" || inv.ConversationInvitation.ConversationController == "" {
		c.log.Debug().Str("call_id", cl.CallID).Msg("Incoming call push has nothing to answer it with")
		return
	}
	select {
	case c.incoming <- &IncomingCall{
		CallID: cl.CallID, From: from, FromName: n.From.DisplayName, ThreadID: threadID, Offer: n.MediaContent.Blob,
		participant: n.To.ParticipantID, attachURL: n.Links.Attach, controller: inv.ConversationInvitation.ConversationController,
		offerType: n.MediaContent.ContentType, mediaLegID: n.MediaContent.MediaLegID,
	}:
	default:
		c.log.Warn().Str("call_id", cl.CallID).Msg("Incoming call queue full; not ringing in Matrix")
	}
}

func (c *Client) shouldEmitRing(callID string) bool {
	if callID == "" {
		return true
	}
	c.recentRingMu.Lock()
	defer c.recentRingMu.Unlock()
	if c.recentRing == nil {
		c.recentRing = make(map[string]time.Time)
	}
	now := time.Now()
	for k, t := range c.recentRing {
		if now.Sub(t) > 5*time.Minute {
			delete(c.recentRing, k)
		}
	}
	if last, ok := c.recentRing[callID]; ok && now.Sub(last) < 5*time.Minute {
		return false
	}
	c.recentRing[callID] = now
	return true
}

// handleCallAgentFrame turns a Trouter callAgent frame (".../callAgent/<callId>/<userMri>/conversation/<event>")
// into an EventTypeCall for its portal. It logs only the ids, at debug: the body carries the subject, the join link
// and names.
func (c *Client) handleCallAgentFrame(reqURL string, body []byte) {
	var env struct {
		ConversationID  string `json:"conversationId"`
		ConversationURL string `json:"conversationUrl"`
		CallID          string `json:"callId"`
		State           string `json:"state"`
		Initiator       struct {
			MRI string `json:"id"`
		} `json:"initiator"`
		Caller struct {
			MRI string `json:"id"`
		} `json:"caller"`
		Subject string `json:"subject"`
		JoinURL string `json:"joinUrl"`
	}
	_ = json.Unmarshal(body, &env)
	c.log.Debug().Str("url", reqURL).Str("call_id", env.CallID).Str("state", env.State).
		Str("conversation", env.ConversationID).Str("initiator", env.Initiator.MRI).Str("caller", env.Caller.MRI).
		Msg("Trouter callAgent frame")
	threadID := env.ConversationID
	if threadID == "" {
		threadID = teamsThreadFromURL(env.ConversationURL)
	}
	if threadID == "" {
		// Path: ".../callAgent/<callId>/<userMri>/conversation/<thread>/..."
		if i := strings.Index(reqURL, "/conversation/"); i >= 0 {
			tail := reqURL[i+len("/conversation/"):]
			if j := strings.Index(tail, "/"); j >= 0 {
				threadID = tail[:j]
			} else {
				threadID = tail
			}
		}
	}
	// Late frames for the bridge's own calls end in an event name, such as
	// conversationUpdate; thread IDs look like 19:... or 8:....
	if !strings.Contains(threadID, ":") {
		return
	}
	from := env.Initiator.MRI
	if from == "" {
		from = env.Caller.MRI
	}
	verb := "RichText/Media_Call"
	if strings.Contains(strings.ToLower(env.State), "end") {
		verb = "ThreadActivity/CallEnded"
	}
	id := env.CallID
	if id == "" {
		id = FormatTeamsTime(time.Now())
	}
	c.emit(Event{
		Type:      EventTypeCall,
		ThreadID:  threadID,
		Timestamp: time.Now(),
		Message: &Message{
			ID:          id,
			ThreadID:    threadID,
			From:        from,
			MessageType: verb,
			Content:     env.JoinURL + " " + env.Subject,
			Created:     time.Now(),
		},
	}, "")
}

// trouterMessageResource is the JSON shape of the chat-service message embedded
// in NewMessage / MessageUpdate Trouter envelopes.
type trouterMessageResource struct {
	ID               string         `json:"id"`
	From             string         `json:"from"`
	ConversationLink string         `json:"conversationLink"`
	MessageType      string         `json:"messagetype"`
	ContentType      string         `json:"contenttype"`
	Content          string         `json:"content"`
	ComposeTime      string         `json:"composetime"`
	OriginalArrival  string         `json:"originalarrivaltime"`
	ClientMessageID  string         `json:"clientmessageid"`
	IMDisplayName    string         `json:"imdisplayname"`
	SkypeEditedID    string         `json:"skypeeditedid"`
	DeleteTime       string         `json:"deletetime"`
	Properties       map[string]any `json:"properties"`
}

func (c *Client) handleEventMessage(resourceType string, raw json.RawMessage) {
	if resourceType != "NewMessage" && resourceType != "MessageUpdate" {
		c.log.Trace().Str("resource_type", resourceType).Msg("Trouter EventMessage (unhandled)")
		return
	}
	var r trouterMessageResource
	if err := json.Unmarshal(raw, &r); err != nil {
		c.log.Debug().Err(err).Msg("Trouter: bad message resource")
		return
	}
	threadID := teamsThreadFromURL(r.ConversationLink)
	parentID := parentMessageIDFromURL(r.ConversationLink)
	// Roster and topic activity is sent by the thread itself, not by a user.
	if upd := c.parseThreadActivity(r.MessageType, r.Content); upd != nil && threadID != "" {
		c.emit(Event{Type: EventTypeChatUpdate, ThreadID: threadID, Timestamp: ParseTeamsTime(r.ComposeTime), ChatUpdate: upd}, "")
		return
	}
	fromMRI := teamsMRIFromURL(r.From)
	if threadID == "" || fromMRI == "" {
		c.log.Debug().Str("conv", r.ConversationLink).Str("from", r.From).Msg("Trouter: unparseable thread/from")
		return
	}
	if isCallLogThread(threadID) {
		c.handleCallLogMessage(r)
		return
	}
	switch r.MessageType {
	case "Control/Typing":
		c.emit(Event{Type: EventTypeTyping, ThreadID: threadID, TypingFrom: fromMRI, Timestamp: time.Now()}, r.IMDisplayName)
		return
	case "Control/ClearTyping":
		c.emit(Event{Type: EventTypeTyping, ThreadID: threadID, TypingFrom: fromMRI, TypingStop: true, Timestamp: time.Now()}, r.IMDisplayName)
		return
	case "Event/Call", "RichText/Media_Call",
		"ThreadActivity/CallStarted", "ThreadActivity/CallEnded",
		"ThreadActivity/CallRecordingFinished":
		c.emit(Event{
			Type:      EventTypeCall,
			ThreadID:  threadID,
			Timestamp: ParseTeamsTime(r.ComposeTime),
			Message: &Message{
				ID:          r.ID,
				ThreadID:    threadID,
				From:        fromMRI,
				MessageType: r.MessageType,
				Content:     r.Content,
				ContentType: r.ContentType,
				Created:     ParseTeamsTime(r.ComposeTime),
				Properties:  r.Properties,
			},
		}, r.IMDisplayName)
		return
	case "RichText/Media_CallTranscript":
		if callID := transcriptCallID(r.Content); callID != "" {
			c.emit(Event{Type: EventTypeCallTranscript, ThreadID: threadID, CallID: callID, Timestamp: ParseTeamsTime(r.ComposeTime)}, r.IMDisplayName)
		}
		return
	}
	// Live takes what history takes, so no message exists in backfill alone.
	if !isChatMessage(r.MessageType) {
		c.log.Debug().Str("message_type", r.MessageType).Msg("Trouter: ignoring unsupported message type")
		return
	}
	// A content edit is marked by properties.edittime (skypeeditedid is unset on
	// this service, and emotions rides along on both edits and reactions so can't
	// gate); observeEditTime ignores the stale edittime on reaction republishes.
	isDelete := r.DeleteTime != "" || deletetimeFromProps(r.Properties)
	editTime := editTimeFromProps(r.Properties)
	isEdit := r.SkypeEditedID != "" || (editTime != "" && c.observeEditTime(r.ID, editTime))

	// A non-delete, non-edit MessageUpdate is a reaction republish.
	if resourceType == "MessageUpdate" && !isDelete && !isEdit {
		if hasEmotionsProp(r.Properties) {
			c.emit(Event{
				Type:      EventTypeReaction,
				ThreadID:  threadID,
				Timestamp: ParseTeamsTime(r.ComposeTime),
				Message: &Message{
					ID:        r.ID,
					ThreadID:  threadID,
					Reactions: parseEmotionsFromProps(r.Properties),
				},
			}, r.IMDisplayName)
		}
		return
	}
	if c.claimSent(r.ClientMessageID) {
		return
	}
	evType := EventTypeNewMessage
	if resourceType == "MessageUpdate" || r.SkypeEditedID != "" {
		evType = EventTypeEditMessage
	}
	if isDelete {
		evType = EventTypeDeleteMessage
	}
	c.emit(Event{
		Type:      evType,
		ThreadID:  threadID,
		Timestamp: ParseTeamsTime(r.ComposeTime),
		Message: &Message{
			ID:          r.ID,
			ThreadID:    threadID,
			From:        fromMRI,
			Content:     r.Content,
			ContentType: r.ContentType,
			Created:     ParseTeamsTime(r.ComposeTime),
			Mentions:    parsePropertiesMentions(r.Properties),
			SharedFiles: parsePropertiesFiles(r.Properties),
			ParentID:    parentID,
			Properties:  r.Properties,
		},
	}, r.IMDisplayName)
}

func (c *Client) parseThreadActivity(messageType, content string) *ChatUpdate {
	switch messageType {
	case "ThreadActivity/AddMember", "ThreadActivity/DeleteMember", "ThreadActivity/TopicUpdate":
		var blob struct {
			Initiator string   `xml:"initiator"`
			Targets   []string `xml:"target"`
			Value     string   `xml:"value"`
		}
		if err := xml.Unmarshal([]byte(content), &blob); err != nil {
			c.log.Debug().Err(err).Str("message_type", messageType).Msg("Trouter: bad ThreadActivity XML")
			return nil
		}
		upd := &ChatUpdate{Initiator: blob.Initiator}
		switch messageType {
		case "ThreadActivity/AddMember":
			upd.Joined = blob.Targets
		case "ThreadActivity/DeleteMember":
			upd.Left = blob.Targets
		default:
			upd.Topic = &blob.Value
		}
		return upd
	case "ThreadActivity/MemberJoined", "ThreadActivity/MemberLeft":
		var info struct {
			Members []struct {
				ID           string `json:"id"`
				FriendlyName string `json:"friendlyname"`
			} `json:"members"`
		}
		if err := json.Unmarshal([]byte(content), &info); err != nil {
			c.log.Debug().Err(err).Str("message_type", messageType).Msg("Trouter: bad ThreadActivity JSON")
			return nil
		}
		ids := make([]string, 0, len(info.Members))
		for _, m := range info.Members {
			if m.ID == "" {
				continue
			}
			ids = append(ids, m.ID)
			if !strings.HasPrefix(m.FriendlyName, "orgid:") {
				c.CacheDisplayName(m.ID, m.FriendlyName)
			}
		}
		if messageType == "ThreadActivity/MemberJoined" {
			return &ChatUpdate{Joined: ids}
		}
		return &ChatUpdate{Left: ids}
	case "ThreadActivity/PictureUpdate":
		return &ChatUpdate{Picture: true}
	case "ThreadActivity/PinnedItemsUpdate":
		return &ChatUpdate{Pins: true}
	}
	return nil
}

// 48:calllogs / 48:notifications are virtual threads (/v1/threads returns 400);
// their payloads are re-routed to the real conversation portal.
func isCallLogThread(threadID string) bool {
	return threadID == "48:calllogs" || threadID == "48:notifications"
}

func (c *Client) handleCallLogMessage(r trouterMessageResource) {
	cl := ParseCallLog(r.Properties)
	if cl == nil {
		return
	}
	self := c.UserMRI()
	threadID := cl.PortalThreadID(self)
	if threadID == "" {
		return
	}
	if cl.OriginatorName == "" {
		cl.OriginatorName = c.CachedDisplayName(cl.OriginatorMRI)
	}
	if cl.TargetName == "" {
		cl.TargetName = c.CachedDisplayName(cl.TargetMRI)
	}
	from := cl.OriginatorMRI
	if from == "" {
		from = self
	}
	ts := cl.EndTime
	if ts.IsZero() {
		ts = ParseTeamsTime(r.ComposeTime)
	}
	c.emit(Event{
		Type:      EventTypeCall,
		ThreadID:  threadID,
		Timestamp: ts,
		Message: &Message{
			ID:          r.ID,
			ThreadID:    threadID,
			From:        from,
			MessageType: "call-log",
			Created:     ts,
			CallLog:     cl,
		},
	}, "")
}

func (c *Client) emit(ev Event, imDisplayName string) {
	if imDisplayName != "" && ev.Message != nil && ev.Message.From != "" {
		c.CacheDisplayName(ev.Message.From, imDisplayName)
	}
	select {
	case c.events <- ev:
	default:
		c.log.Warn().Str("type", string(ev.Type)).Msg("Trouter event channel full; dropping")
	}
}

// hasEmotionsProp reports whether the properties blob carries an emotions key at
// all; an empty one (last reaction removed) must still propagate to clear bubbles.
func hasEmotionsProp(props map[string]any) bool {
	_, ok := props["emotions"]
	return ok
}

// editTimeFromProps returns properties.edittime as a string ("" if absent); the
// value only needs to compare equal across republishes.
func editTimeFromProps(props map[string]any) string {
	v, ok := props["edittime"]
	if !ok || v == nil {
		return ""
	}
	if s, ok := v.(string); ok {
		return s
	}
	return fmt.Sprintf("%v", v)
}

// observeEditTime reports whether editTime is newly-seen for msgID (and records
// it), telling a fresh edit from the stale edittime that rides along on reaction
// republishes. A cache miss counts as new so a real edit is never dropped.
func (c *Client) observeEditTime(msgID, editTime string) bool {
	c.editTimesLock.Lock()
	defer c.editTimesLock.Unlock()
	if c.editTimes == nil {
		c.editTimes = make(map[string]string)
	}
	if c.editTimes[msgID] == editTime {
		return false
	}
	// Evict before recording so the entry we're about to add always survives.
	if len(c.editTimes) >= 8192 {
		for k := range c.editTimes {
			delete(c.editTimes, k)
			if len(c.editTimes) <= 4096 {
				break
			}
		}
	}
	c.editTimes[msgID] = editTime
	return true
}

func parseEmotionsFromProps(props map[string]any) []Reaction {
	raw, ok := props["emotions"]
	if !ok || raw == nil {
		return nil
	}
	data, err := json.Marshal(raw)
	if err != nil {
		return nil
	}
	var entries []struct {
		Key   string `json:"key"`
		Users []struct {
			MRI   string `json:"mri"`
			Time  int64  `json:"time"`
			Value any    `json:"value"`
		} `json:"users"`
	}
	if err := json.Unmarshal(data, &entries); err != nil {
		return nil
	}
	// Teams stores reaction history (multiple add/remove cycles) inside the
	// per-emoji users array. Collapse to one current entry per (key, mri) so
	// we don't replay every historical add as a fresh reaction event.
	type rkey struct{ key, mri string }
	latest := map[rkey]Reaction{}
	for _, e := range entries {
		for _, u := range e.Users {
			k := rkey{e.Key, u.MRI}
			t := time.UnixMilli(u.Time)
			if existing, ok := latest[k]; ok && !t.After(existing.Time) {
				continue
			}
			latest[k] = Reaction{Type: e.Key, UserID: u.MRI, Time: t}
		}
	}
	if len(latest) == 0 {
		return nil
	}
	out := make([]Reaction, 0, len(latest))
	for _, r := range latest {
		out = append(out, r)
	}
	return out
}

// deletetimeFromProps returns true when Teams' properties blob flags the
// message as deleted (key can be "deletetime" or "deletionTime" depending
// on message schema vintage).
func deletetimeFromProps(props map[string]any) bool {
	if len(props) == 0 {
		return false
	}
	for _, k := range []string{"deletetime", "deletionTime", "deletiontime"} {
		if v, ok := props[k]; ok {
			switch t := v.(type) {
			case string:
				if t != "" && t != "null" {
					return true
				}
			case float64:
				if t > 0 {
					return true
				}
			}
		}
	}
	return false
}

func teamsThreadFromURL(u string) string {
	const marker = "/conversations/"
	i := strings.Index(u, marker)
	if i < 0 {
		return ""
	}
	tail := u[i+len(marker):]
	if j := strings.Index(tail, "/"); j >= 0 {
		tail = tail[:j]
	}
	// Strip the ";messageid=<parent>" thread-reply suffix so the canonical
	// thread id (which identifies the portal) doesn't vary per reply.
	if j := strings.Index(tail, ";"); j >= 0 {
		tail = tail[:j]
	}
	return tail
}

// parentMessageIDFromURL returns the parent-message id encoded in a channel
// thread reply's conversationLink (".../conversations/<thread>;messageid=<id>/..."),
// or "" when the link is a plain top-level post.
func parentMessageIDFromURL(u string) string {
	const marker = "/conversations/"
	i := strings.Index(u, marker)
	if i < 0 {
		return ""
	}
	tail := u[i+len(marker):]
	if j := strings.Index(tail, "/"); j >= 0 {
		tail = tail[:j]
	}
	const key = ";messageid="
	k := strings.Index(tail, key)
	if k < 0 {
		return ""
	}
	return tail[k+len(key):]
}

// teamsMRIFromURL extracts an MRI ("8:orgid:<guid>", "1:...", "4:...", "28:...")
// from a chat-service URL or returns the input if it's already a bare MRI.
// Returns "" when no recognisable MRI segment is found.
func teamsMRIFromURL(u string) string {
	if u == "" {
		return ""
	}
	for _, p := range []string{"/8:", "/1:", "/4:", "/28:"} {
		if i := strings.LastIndex(u, p); i >= 0 {
			return u[i+1:]
		}
	}
	for _, p := range []string{"8:", "1:", "4:", "28:"} {
		if strings.HasPrefix(u, p) {
			return u
		}
	}
	return ""
}

// trouterSendSequential queues a "5:N+::{payload}" frame on the socket. N is a
// per-connection monotonic counter the chat service uses to ack replies.
func (c *Client) trouterSendSequential(ctx context.Context, conn *websocket.Conn, payload string) error {
	id := c.trouterCmdSeq.Add(1)
	frame := fmt.Sprintf("5:%d+::%s", id, payload)
	return conn.Write(ctx, websocket.MessageText, []byte(frame))
}

func (c *Client) trouterSendEphemeral(ctx context.Context, conn *websocket.Conn, payload string) error {
	return conn.Write(ctx, websocket.MessageText, []byte("5:::"+payload))
}

func (c *Client) trouterSendAuth(ctx context.Context, conn *websocket.Conn, info *trouterInfo) error {
	credential := fmt.Sprintf(`"Authorization":"Bearer %s"`, c.authTokenValue())
	if c.cfg.Personal {
		credential = fmt.Sprintf(`"X-Skypetoken":"%s"`, c.skypeTokenValue())
	}
	cp, _ := json.Marshal(info.ConnectParams)
	payload := fmt.Sprintf(
		`{"name":"user.authenticate","args":[{"headers":{"X-Ms-Test-User":"False",%s,"X-MS-Migration":"True"},"connectparams":%s}]}`,
		credential, string(cp),
	)
	return c.trouterSendEphemeral(ctx, conn, payload)
}

func (c *Client) trouterSendActive(ctx context.Context, conn *websocket.Conn, active bool) error {
	state := "active"
	if !active {
		state = "inactive"
	}
	cv := generateCorrelationVector()
	payload := fmt.Sprintf(`{"name":"user.activity","args":[{"state":"%s","cv":"%s.0.1"}]}`, state, cv)
	return c.trouterSendSequential(ctx, conn, payload)
}

// trouterRegisterTransports POSTs the three app registrations the chat service
// needs in order to deliver chat events to our Trouter endpoint. Order
// matters: TeamsCDLWebWorker (the messaging app) must be the last call so the
// chatsvc reuses our endpoint id rather than minting a new one.
func (c *Client) trouterRegisterTransports(ctx context.Context, surl, endpoint string) error {
	if err := c.ensureFreshTokens(ctx, true, true); err != nil {
		if ctx.Err() == nil {
			ev := c.log.Warn().Str("step", "token refresh").Str("error_class", tokenErrorClass(err))
			var status *StatusError
			if errors.As(err, &status) {
				ev = ev.Int("status", status.Status)
			}
			ev.Msg("Trouter registration could not refresh its tokens")
		}
		return fmt.Errorf("refresh tokens for registrar: %w", err)
	}
	type registration struct {
		appID, templateKey, path, regID, productContext string
	}
	apps := []registration{
		{"NextGenCalling", "DesktopNgc_2.3:SkypeNgc", surl + "NGCallManagerWin", newUUIDv4(), ""},
		{"SkypeSpacesWeb", "SkypeSpacesWeb_2.3", surl + "SkypeSpacesWeb", newUUIDv4(), ""},
		// SkypeSpacesCallAgent surfaces incoming-call notifications via Trouter
		// for ad-hoc DM/group calls that never post into the chat-service.
		{"SkypeSpacesCallAgent", "SkypeSpacesCallAgent_2.3", surl + "callAgent", newUUIDv4(), ""},
		{"TeamsCDLWebWorker", "TeamsCDLWebWorker_2.1", surl, endpoint, ""},
	}
	registrar := trouterRegistrarURL
	if c.cfg.Personal {
		// As the teams.live.com web client registers for chat events.
		registrar = consumerRegistrarURL
		apps = []registration{
			{"TeamsCDLWebWorker", "TeamsCDLWebWorker_2.6", surl, endpoint, "TFL"},
			{"TeamsCDLWebWorker", "TeamsCDLWebWorker_2.3", surl, endpoint + "_GG", ""},
		}
	}
	registrar = firstNonEmpty(c.registrarURLForTest, registrar)
	var firstErr error
	fail := func(app registration, err error) {
		if firstErr == nil && app.appID == messagingAppID {
			firstErr = err
		}
	}
	for _, app := range apps {
		description := map[string]any{
			"appId":             app.appID,
			"aesKey":            "",
			"languageId":        "en-US",
			"platform":          "edge",
			"templateKey":       app.templateKey,
			"platformUIVersion": trouterClientVersion,
		}
		if c.cfg.Personal {
			description["productContext"] = app.productContext
		}
		body := map[string]any{
			"clientDescription": description,
			"registrationId":    app.regID,
			"nodeId":            "",
			"transports": map[string]any{
				"TROUTER": []any{map[string]any{
					"context": "",
					"path":    app.path,
					"ttl":     trouterRegistrationTTL,
				}},
			},
		}
		raw, _ := json.Marshal(body)
		req, err := http.NewRequestWithContext(ctx, "POST", registrar, bytes.NewReader(raw))
		if err != nil {
			fail(app, err)
			continue
		}
		req.Header.Set("Content-Type", "application/json")
		req.Header.Set("X-Skypetoken", c.skypeTokenValue())
		if c.cfg.Personal {
			req.Header.Set("X-MS-Migration", "True")
		} else {
			req.Header.Set("Authorization", "Bearer "+c.authTokenValue())
		}
		req.Header.Set("User-Agent", c.cfg.UserAgent)
		resp, err := c.http.Do(req)
		if err != nil {
			err = withoutURL(&c.log, err)
			c.log.Warn().Err(err).Str("app", app.appID).Msg("Trouter registrar request failed")
			fail(app, err)
			continue
		}
		drained, _ := io.ReadAll(io.LimitReader(resp.Body, maxLoggedBodyBytes))
		resp.Body.Close()
		if resp.StatusCode < 200 || resp.StatusCode >= 300 {
			c.log.Warn().Int("status", resp.StatusCode).Str("app", app.appID).Msg("Trouter registrar non-2xx")
			c.log.Debug().Str("app", app.appID).Str("body", loggableBody(drained)).Msg("Trouter registrar non-2xx body")
			fail(app, &registrarStatusError{app: app.appID, status: resp.StatusCode})
		}
	}
	return firstErr
}

// messagingAppID is the registrar app that carries chat events. Only its failure fails a registration: a calling
// app's refusal is logged and tried again at the next one.
const messagingAppID = "TeamsCDLWebWorker"

// maxLoggedBodyBytes caps the part of an error answer's body a debug line shows.
const maxLoggedBodyBytes = 512

// loggableBody is an answer's body for a debug line: a run of invalid bytes and each control or bidi character
// become "?", so it is never longer than the body (strings.Map alone would write 3 bytes per invalid byte).
func loggableBody(body []byte) string {
	return strings.Map(func(r rune) rune {
		if ControlOrBidi(r) {
			return '?'
		}
		return r
	}, strings.ToValidUTF8(string(body), "?"))
}

// tokenErrorClass names a token failure for a log line that must hold no part of a token or of an answer.
func tokenErrorClass(err error) string {
	if IsCredentialError(err) {
		return "credential refused"
	}
	return "refresh failed"
}

// generateCorrelationVector returns a correlation-vector base for the "cv"
// tracing field: standard base64 of 16 random bytes, which is the 22-char
// form the Teams web client uses. It authenticates nothing.
func generateCorrelationVector() string {
	var b [16]byte
	_, _ = rand.Read(b[:])
	return base64.RawStdEncoding.EncodeToString(b[:])
}

func newUUIDv4() string {
	var b [16]byte
	_, _ = rand.Read(b[:])
	b[6] = (b[6] & 0x0f) | 0x40
	b[8] = (b[8] & 0x3f) | 0x80
	return fmt.Sprintf("%s-%s-%s-%s-%s",
		hex.EncodeToString(b[0:4]),
		hex.EncodeToString(b[4:6]),
		hex.EncodeToString(b[6:8]),
		hex.EncodeToString(b[8:10]),
		hex.EncodeToString(b[10:16]),
	)
}

func (c *Client) skypeTokenValue() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	if c.skype == nil {
		return ""
	}
	return c.skype.Value
}

func (c *Client) authTokenValue() string {
	c.tokenLock.RLock()
	defer c.tokenLock.RUnlock()
	if c.auth == nil {
		return ""
	}
	return c.auth.Value
}
