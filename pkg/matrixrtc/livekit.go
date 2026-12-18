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
	"bytes"
	"context"
	"encoding/json"
	"errors"
	"fmt"
	"io"
	"net/http"
	"net/url"
	"strings"

	"maunium.net/go/mautrix"
	"maunium.net/go/mautrix/id"
)

// ErrInsecureServiceURL refuses to send the login's OpenID token to a service URL that is not an absolute https URL
// with a host. It never carries the URL.
var ErrInsecureServiceURL = errors.New("the LiveKit service URL is not an absolute https URL with a host")

// isHTTPSURL reports whether raw is an absolute https URL with a host; url.Parse lowercases the scheme.
func isHTTPSURL(raw string) bool {
	u, err := url.Parse(raw)
	return err == nil && u.Scheme == "https" && u.Hostname() != ""
}

// httpsRedirectsOnly follows a redirect of the token post only to an https URL with a host. It replaces Go's own
// policy, so it keeps that policy's limit of ten redirects.
func httpsRedirectsOnly(req *http.Request, via []*http.Request) error {
	if !isHTTPSURL(req.URL.String()) {
		return fmt.Errorf("redirect: %w", ErrInsecureServiceURL)
	}
	if len(via) >= 10 {
		return errors.New("stopped after 10 redirects")
	}
	return nil
}

// withoutURL drops the URL a *url.Error names, since the callers log it above debug, and keeps its cause.
func withoutURL(err error) error {
	var urlErr *url.Error
	if errors.As(err, &urlErr) {
		return fmt.Errorf("post sfu/get: %w", urlErr.Err)
	}
	return err
}

// LiveKitToken gets a LiveKit URL and token from the transport's
// lk-jwt-service through the legacy /sfu/get route, whose participant
// identity "<user>:<device>" is what Element Call matches legacy memberships
// against.
func LiveKitToken(ctx context.Context, client *http.Client, transport Transport, roomID id.RoomID, deviceID string, openID *mautrix.RespOpenIDToken) (url, token string, err error) {
	if !isHTTPSURL(transport.ServiceURL) {
		return "", "", ErrInsecureServiceURL
	}
	body, err := json.Marshal(map[string]any{"room": roomID, "openid_token": openID, "device_id": deviceID})
	if err != nil {
		return "", "", err
	}
	endpoint := strings.TrimSuffix(transport.ServiceURL, "/") + "/sfu/get"
	req, err := http.NewRequestWithContext(ctx, http.MethodPost, endpoint, bytes.NewReader(body))
	if err != nil {
		return "", "", err
	}
	req.Header.Set("Content-Type", "application/json")
	tokenClient := *client
	tokenClient.CheckRedirect = httpsRedirectsOnly
	resp, err := tokenClient.Do(req)
	if err != nil {
		return "", "", withoutURL(err)
	}
	defer resp.Body.Close()
	if resp.StatusCode >= 400 {
		data, _ := io.ReadAll(io.LimitReader(resp.Body, 1024))
		return "", "", fmt.Errorf("sfu/get: %d %s", resp.StatusCode, data)
	}
	var out struct {
		URL string `json:"url"`
		JWT string `json:"jwt"`
	}
	if err := json.NewDecoder(resp.Body).Decode(&out); err != nil {
		return "", "", fmt.Errorf("decode sfu/get: %w", err)
	}
	if out.URL == "" || out.JWT == "" {
		return "", "", fmt.Errorf("sfu/get returned no url or token")
	}
	return out.URL, out.JWT, nil
}
