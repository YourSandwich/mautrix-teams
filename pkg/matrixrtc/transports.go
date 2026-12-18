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
	"net/http"

	"maunium.net/go/mautrix"
)

// ErrNoLiveKitTransport is a homeserver answer that lists no LiveKit transport with a service URL.
var ErrNoLiveKitTransport = errors.New("the homeserver lists no LiveKit transport")

// Where FindTransport found the transport, for the log.
const (
	SourceRTCTransports = "rtc/transports"
	SourceWellKnown     = ".well-known"
)

// transportsAnswer is spec v1.20's answer; mautrix v0.34.0 reads "rtc_transports" there, so cli.RTCTransports waits.
type transportsAnswer struct {
	Transports []*mautrix.RTCTransport `json:"transports"`
}

// ListedTransport returns the first LiveKit transport the homeserver lists at the spec's stable endpoint.
func ListedTransport(ctx context.Context, cli *mautrix.Client) (Transport, error) {
	var answer transportsAnswer
	if _, err := cli.MakeRequest(ctx, http.MethodGet, cli.BuildClientURL("v1", "rtc", "transports"), nil, &answer); err != nil {
		return Transport{}, err
	}
	for _, t := range answer.Transports {
		if t != nil && t.Type == mautrix.RTCTransportTypeLivekit && t.LivekitServiceURL != "" {
			return Transport{Type: string(t.Type), ServiceURL: t.LivekitServiceURL}, nil
		}
	}
	return Transport{}, ErrNoLiveKitTransport
}

// FindTransport asks the stable endpoint first and reads .well-known only when that fails or lists no LiveKit
// transport. It returns where it found the transport; the endpoint's error is joined to a failed .well-known read.
func FindTransport(ctx context.Context, cli *mautrix.Client, client *http.Client, serverName string) (Transport, string, error) {
	listed, err := ListedTransport(ctx, cli)
	if err == nil {
		return listed, SourceRTCTransports, nil
	}
	transport, wellKnownErr := DiscoverTransport(ctx, client, serverName)
	if wellKnownErr != nil {
		return transport, SourceWellKnown, errors.Join(err, wellKnownErr)
	}
	return transport, SourceWellKnown, nil
}
