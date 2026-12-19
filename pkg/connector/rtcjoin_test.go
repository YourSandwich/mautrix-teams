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
	"bytes"
	"context"
	"go/ast"
	"go/parser"
	"go/token"
	"slices"
	"strconv"
	"strings"
	"testing"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/id"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsmedia"
)

func TestBridgedCallTeardown(t *testing.T) {
	bc := newBridgedCall(context.Background())
	var order []string
	bc.onClose(func() { order = append(order, "leg") })
	bc.onClose(func() { order = append(order, "teams") })
	bc.close()
	bc.close()
	if !slices.Equal(order, []string{"teams", "leg"}) {
		t.Errorf("teardown order = %v", order)
	}
	if bc.ctx.Err() == nil {
		t.Error("close must cancel the connect context")
	}
	bc.onClose(func() { order = append(order, "late") })
	if order[len(order)-1] != "late" {
		t.Error("a resource registered after close must be torn down at once")
	}
}

func TestCallParticipants(t *testing.T) {
	tc := &TeamsClient{liveCalls: map[id.RoomID]*liveCall{
		"!meeting":  {threadID: "19:meeting_a@thread.v2", holder: "8:orgid:organizer", shown: []string{"8:live:guest"}},
		"!other":    {threadID: "19:meeting_b@thread.v2", holder: "8:orgid:x"},
		"!bot-held": {threadID: "19:meeting_c@thread.v2"},
	}}
	if got := tc.callParticipants("19:meeting_a@thread.v2"); !slices.Equal(got, []string{"8:orgid:organizer", "8:live:guest"}) {
		t.Errorf("meeting a: %v", got)
	}
	if got := tc.callParticipants("19:meeting_c@thread.v2"); len(got) != 0 {
		t.Errorf("a call held by the bot adds nobody: %v", got)
	}
}

func TestAssignVideo(t *testing.T) {
	slots := []teamsmedia.VideoSlot{{Mid: "5"}, {Mid: "6"}, {Mid: "3", ScreenShare: true}}
	roster := []msteams.Participant{
		{MRI: "8:live:a", AudioSource: 201, CameraSource: 202, ScreenSource: 212},
		{MRI: "8:live:b", AudioSource: 301},
		{MRI: "8:live:c", AudioSource: 401, CameraSource: 402},
		{MRI: "8:orgid:me", AudioSource: 501, CameraSource: 502},
	}
	a, c := videoBinding{202, "8:live:a"}, videoBinding{402, "8:live:c"}
	none := make([]videoBinding, 3)
	if got := assignVideo(slots, none, roster, 401, "8:orgid:me"); !slices.Equal(got, []videoBinding{c, a, {212, "8:live:a"}}) {
		t.Errorf("fresh: %v, want the dominant speaker's camera first and the screen share", got)
	}
	// A camera keeps its slot when someone else starts speaking.
	if got := assignVideo(slots, []videoBinding{a, c, {}}, roster, 401, "8:orgid:me"); !slices.Equal(got[:2], []videoBinding{a, c}) {
		t.Errorf("kept: %v", got)
	}
	// Cameras that went off free their slots.
	if got := assignVideo(slots, []videoBinding{a, c, {}}, roster[1:2], 0, "8:orgid:me"); !slices.Equal(got, none) {
		t.Errorf("all off: %v", got)
	}
}

func TestVideoSubscription(t *testing.T) {
	camera, screen := teamsmedia.VideoSlot{Mid: "5", StreamID: 416}, teamsmedia.VideoSlot{Mid: "3", StreamID: 425, ScreenShare: true}
	for _, c := range []struct {
		slot teamsmedia.VideoSlot
		show videoBinding
		want msteams.VideoSubscription
	}{
		{camera, videoBinding{202, "8:live:a"}, msteams.VideoSubscription{Mid: "5", StreamID: 416, Source: 202}},
		{camera, videoBinding{}, msteams.VideoSubscription{Mid: "5", StreamID: 416, Source: -1}},
		{screen, videoBinding{212, "8:live:a"}, msteams.VideoSubscription{Mid: "3", StreamID: 425, Source: 212, Screen: true}},
		{screen, videoBinding{}, msteams.VideoSubscription{Mid: "3", StreamID: 425, Source: -1, Screen: true}},
	} {
		if got := videoSubscription(c.slot, c.show); got != c.want {
			t.Errorf("%s showing %+v: %+v, want %+v", c.slot.Mid, c.show, got, c.want)
		}
	}
}

func TestLiveMeetingRoom(t *testing.T) {
	tc := &TeamsClient{liveCalls: map[id.RoomID]*liveCall{
		"!chat":  {meeting: &msteams.LiveMeeting{MeetingCode: "267396016381573"}},
		"!coded": {code: &msteams.MeetingCode{Code: "267396016381573"}},
	}}
	if got := tc.liveMeetingRoom("267396016381573"); got != "!chat" {
		t.Errorf("room = %q, want the meeting chat's", got)
	}
	if got := tc.liveMeetingRoom("1"); got != "" {
		t.Errorf("unknown meeting: %q", got)
	}
}

func TestLiveMeetingInitiatorIsLoggedAtDebugOnly(t *testing.T) {
	const alice = "8:orgid:00000000-0000-0000-0000-00000000000a"
	for _, tc := range []struct {
		level  zerolog.Level
		wantID bool
	}{{zerolog.InfoLevel, false}, {zerolog.DebugLevel, true}} {
		var out bytes.Buffer
		log := zerolog.New(&out).Level(tc.level)
		client := &TeamsClient{}
		call := &liveCall{meeting: &msteams.LiveMeeting{Initiator: alice}}
		client.keepLiveMeeting(&log, "!chat", call)
		if client.liveCalls["!chat"] != call {
			t.Errorf("%s: the call is not kept for its room", tc.level)
		}
		if !strings.Contains(out.String(), "Teams meeting is live") {
			t.Errorf("%s: no line says the meeting is live: %s", tc.level, out.String())
		}
		if strings.Contains(out.String(), "00000000000a") != tc.wantID {
			t.Errorf("%s: the initiator's id in the log is %v, want %v: %s", tc.level, !tc.wantID, tc.wantID, out.String())
		}
	}
}

// callLogFieldsAtDebug names, by file, the log fields of the call code that carry a person's id or a media address,
// each allowed on debug lines only. Its test reads the source, since these lines sit in call paths that only a live
// Teams, Matrix and LiveKit drive.
var callLogFieldsAtDebug = []struct{ file, key string }{
	{"rtcroster.go", "participant"},
	{"rtchand.go", "participant"},
	{"rtcvideo.go", "participant"},
	{"rtcdirect.go", "caller"},
	{"rtcdirect.go", "member"},
	{"rtcjoin.go", "candidates"},
	{"rtcjoin.go", "route"},
}

func TestCallLogFieldsStayAtDebug(t *testing.T) {
	for _, f := range callLogFieldsAtDebug {
		for _, pos := range fieldsAboveDebug(t, f.file, f.key) {
			t.Errorf("%s: field %q is logged above debug", pos, f.key)
		}
	}
}

// fieldsAboveDebug finds key as the first argument of a call whose chain holds no Debug or Trace event, a With
// context included, since a logger's fields reach every level.
func fieldsAboveDebug(t *testing.T, file, key string) []token.Position {
	t.Helper()
	fset := token.NewFileSet()
	parsed, err := parser.ParseFile(fset, file, nil, 0)
	if err != nil {
		t.Fatal(err)
	}
	var found []token.Position
	ast.Inspect(parsed, func(n ast.Node) bool {
		if call, ok := n.(*ast.CallExpr); ok && len(call.Args) > 0 && isStringLit(call.Args[0], key) && !atDebug(call) {
			found = append(found, fset.Position(call.Pos()))
		}
		return true
	})
	return found
}

func isStringLit(expr ast.Expr, s string) bool {
	lit, ok := expr.(*ast.BasicLit)
	if !ok || lit.Kind != token.STRING {
		return false
	}
	v, err := strconv.Unquote(lit.Value)
	return err == nil && v == s
}

// atDebug reports whether a Debug or Trace event starts the method chain that call is a link of.
func atDebug(call *ast.CallExpr) bool {
	for {
		sel, ok := call.Fun.(*ast.SelectorExpr)
		if !ok {
			return false
		}
		if sel.Sel.Name == "Debug" || sel.Sel.Name == "Trace" {
			return true
		}
		if call, ok = sel.X.(*ast.CallExpr); !ok {
			return false
		}
	}
}

func TestReencode(t *testing.T) {
	now := teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 30, MaxBitrate: 1344}
	for _, c := range []struct {
		next teamsmedia.VideoLimits
		want int
	}{
		{teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 30, MaxBitrate: 1500}, reencodeNever},
		{teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 30, MaxBitrate: 1986}, reencodeSettled},
		{teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 30}, reencodeSettled},
		{teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 30, MaxBitrate: 800}, reencodeNow},
		{teamsmedia.VideoLimits{MaxFrameSize: 2040, MaxFPS: 30, MaxBitrate: 1344}, reencodeNow},
		{teamsmedia.VideoLimits{MaxFrameSize: 3600, MaxFPS: 15, MaxBitrate: 1344}, reencodeNow},
	} {
		if got := reencode(now, c.next); got != c.want {
			t.Errorf("%+v: %v, want %v", c.next, got, c.want)
		}
	}
}
