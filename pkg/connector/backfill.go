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
	"slices"
	"strconv"

	"github.com/rs/zerolog"
	"maunium.net/go/mautrix/bridgev2"
	"maunium.net/go/mautrix/bridgev2/networkid"

	"go.mau.fi/mautrix-teams/pkg/msteams"
	"go.mau.fi/mautrix-teams/pkg/teamsid"
)

var _ bridgev2.BackfillingNetworkAPI = (*TeamsClient)(nil)

// maxIdlePages bounds a run of history pages that add nothing (empty, filtered
// or repeated) in a fetch that found messages. The cursor is kept, so a backward backfill resumes there.
const maxIdlePages = 3

// maxEmptyPages ends the backfill after that many pages in a row that add nothing to a fetch that found none: a
// chain of empty pages with ever new links is never followed without end.
const maxEmptyPages = 10

func (t *TeamsClient) FetchMessages(ctx context.Context, params bridgev2.FetchMessagesParams) (*bridgev2.FetchMessagesResponse, error) {
	if !t.IsLoggedIn() {
		return nil, bridgev2.ErrNotLoggedIn
	}
	return t.pageHistory(ctx, params)
}

// pageHistory reads the chat's history back from params.Cursor, page by page.
func (t *TeamsClient) pageHistory(ctx context.Context, params bridgev2.FetchMessagesParams) (*bridgev2.FetchMessagesResponse, error) {
	threadID := teamsid.ParsePortalID(params.Portal.ID)
	target := params.Count
	if target <= 0 {
		target = 200
	}

	// Synapse ignores bridgev2's backwards-backfill queue (no batch_send), so
	// we loop Teams's 200-per-page limit ourselves. Convert inline so skipped
	// messages don't count against target.
	cursor := string(params.Cursor)
	newestBridged := newestBridgedSeq(params)
	hasMore := false
	var newestFirst []*bridgev2.BackfillMessage
	seen := map[string]struct{}{}
	idlePages := 0
	for len(newestFirst) < target {
		pageSize := target - len(newestFirst)
		if pageSize > 200 {
			pageSize = 200
		}
		result, err := t.Client.FetchHistory(ctx, threadID, msteams.HistoryOptions{Limit: pageSize, Cursor: cursor})
		if err != nil {
			if errors.Is(err, msteams.ErrNotFound) || errors.Is(err, msteams.ErrForbidden) {
				break
			}
			return nil, err
		}
		added := 0
		for i := range result.Messages {
			m := &result.Messages[i]
			if alreadyBridged(m.ID, newestBridged) {
				continue
			}
			// The history lists newest change first, so a message's first sighting is its newest version.
			if _, dup := seen[m.ID]; dup {
				continue
			}
			seen[m.ID] = struct{}{}
			if bm := t.wrapBackfillMessage(ctx, params.Portal, m); bm != nil {
				newestFirst = append(newestFirst, bm)
				added++
			}
		}
		// Once a page's changes reach back to the newest bridged message, every older page is bridged; an old
		// message edited since sorts to the top and must not end a catch-up early.
		reachedBridged := newestBridged > 0 && result.OldestChange > 0 && result.OldestChange <= newestBridged
		hasMore = result.HasMore && !reachedBridged
		if !hasMore {
			break
		}
		// Stop if the cursor stops advancing: a page of only filtered
		// (call/system) messages can still report hasMore with the same
		// cursor, which would otherwise re-fetch the same page forever.
		if result.Next == cursor {
			hasMore = false
			break
		}
		cursor = result.Next
		if added == 0 {
			idlePages++
		} else {
			idlePages = 0
		}
		if idlePages == maxIdlePages && len(newestFirst) > 0 {
			break
		}
		if idlePages == maxEmptyPages {
			zerolog.Ctx(ctx).Debug().Int("pages", idlePages).Msg("Ending the backfill after a run of history pages that hold nothing")
			hasMore = false
			break
		}
	}

	// An edited old message comes early in a history listed by last change;
	// bridgev2 cuts off and sends the batch in time order.
	out := newestFirst
	slices.Reverse(out)
	slices.SortStableFunc(out, func(a, b *bridgev2.BackfillMessage) int { return a.Timestamp.Compare(b.Timestamp) })
	return &bridgev2.FetchMessagesResponse{
		Messages: out,
		Cursor:   networkid.PaginationCursor(cursor),
		HasMore:  hasMore,
		Forward:  params.Forward,
		// Matrix-sent messages are stored with Teams' arrival time but history
		// carries compose time, so the timestamp cutoff alone can re-bridge them.
		AggressiveDeduplication: params.Forward,
	}, nil
}

// Teams message ids are arrival times in milliseconds, so they order history.
func newestBridgedSeq(params bridgev2.FetchMessagesParams) int64 {
	if !params.Forward || params.AnchorMessage == nil {
		return 0
	}
	_, id, _ := teamsid.ParseMessageID(params.AnchorMessage.ID)
	seq, _ := strconv.ParseInt(id, 10, 64)
	return seq
}

func alreadyBridged(messageID string, newestBridged int64) bool {
	seq, err := strconv.ParseInt(messageID, 10, 64)
	return err == nil && seq <= newestBridged
}

func (t *TeamsClient) wrapBackfillMessage(ctx context.Context, portal *bridgev2.Portal, m *msteams.Message) *bridgev2.BackfillMessage {
	if m.From == "" {
		return nil
	}
	converted, err := t.convertIncomingMessage(ctx, portal, t.Main.br.Bot, m)
	if err != nil {
		if !errors.Is(err, bridgev2.ErrIgnoringRemoteEvent) {
			zerolog.Ctx(ctx).Warn().Err(err).Str("teams_message", m.ID).Msg("Backfill message conversion failed")
		}
		return nil
	}
	return &bridgev2.BackfillMessage{
		ConvertedMessage: converted,
		Sender: bridgev2.EventSender{
			IsFromMe:    m.From == t.UserMRI,
			SenderLogin: teamsid.MakeUserLoginID(m.From),
			Sender:      teamsid.MakeUserID(m.From),
		},
		ID:        teamsid.MakeMessageID(m.ThreadID, m.ID),
		Timestamp: m.Created,
		Reactions: backfillReactionsFor(m),
	}
}

func backfillReactionsFor(m *msteams.Message) []*bridgev2.BackfillReaction {
	if len(m.Reactions) == 0 {
		return nil
	}
	out := make([]*bridgev2.BackfillReaction, 0, len(m.Reactions))
	for _, r := range m.Reactions {
		if r.UserID == "" || r.Type == "" {
			continue
		}
		out = append(out, &bridgev2.BackfillReaction{
			Timestamp: r.Time,
			Sender: bridgev2.EventSender{
				Sender:      teamsid.MakeUserID(r.UserID),
				SenderLogin: teamsid.MakeUserLoginID(r.UserID),
			},
			EmojiID: networkid.EmojiID(r.Type),
			Emoji:   msteams.DecodeReactionKey(r.Type),
		})
	}
	return out
}
