# Changelog

All notable changes to mautrix-teams are documented here. The project follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and [Semantic
Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [34.2] - 2026-12-19

### Added

- An organisation's own emoji in a Teams message shows in Matrix as its
  picture, in clients that show inline custom emoji. In other clients, a
  message holding nothing but such emoji shows each emoji's name, and other
  messages show as before. The picture is fetched only from that emoji's own
  address on a Teams media host, or from your region's media service when that
  fails; a picture that could not be fetched shows as the emoji's name and is
  tried again after ten minutes.
- A call notice in a group or meeting chat names who started the call when the
  bridge knows it: the bridge learns it from the meeting's live state, which it
  reads with `calls.element_call` on. Otherwise the notice reads as before.
  The name stays on every end notice and edit of that call until the next
  call starts; a name holding a control or bidirectional control character
  (such as U+202E) is not shown.
- A pinned agenda of what is still ahead today and tomorrow in your Teams
  calendar, in your room with the bridge bot, edited in place as the calendar
  changes. It is off by default (`calls.meeting_agenda`), and each login can
  turn it on or off for itself with `meeting-notices agenda on|off`. A Teams
  meeting shows its title and organiser; any other event shows its time and
  "Busy". Times are in your calendar's offset from UTC. The agenda turns to the
  new day at your calendar's midnight, from the last calendar read. A meeting
  moved without Teams telling the bridge shows at the next hourly read. In the
  agenda and in reminders, a control or bidirectional control character in a
  meeting's title shows as a space, and an organiser whose name holds one is
  not named.
- A reminder a few minutes before each Teams meeting in your calendar: in the
  meeting chat's room when that room is yours alone, otherwise in your room
  with the bridge bot. It names the meeting, its time, its organiser and the
  join link `create-meeting` shows. Off by default
  (`calls.meeting_reminder_minutes: 0`); each login sets its own lead of 1 to
  60 minutes with `meeting-notices reminder <minutes>` or turns it off with
  `meeting-notices reminder off`. A reminder whose meeting has started is not
  posted. A restart neither loses nor repeats one, unless the homeserver forgot
  the send in between: Synapse remembers it for 30 to 60 minutes and not across
  its own restart, and then a second reminder is posted rather than none. A
  reminder that could not be posted is tried again each minute until its
  meeting starts. A reminder can be missed while the Teams calendar cannot be
  read. A meeting moved without Teams telling the bridge is seen at the next
  hourly read.

### Changed

- The bridge reads the Teams calendar when any calendar notice is on for a
  login (the pinned next meeting, the agenda or the reminders), not only with
  `calls.upcoming_meetings`, and reads nothing while all of them are off.
- The bridge keeps what an edit needs for your own messages from this version
  on. An edit from Matrix of a message sent before the update is refused with a
  notice saying the message was not changed in Teams and why, a plain-text one
  too, since the bridge cannot tell whether it carried a quote; this fades as
  older messages are no longer edited.
- An edit from Matrix of a message that carries a card, a sticker, a GIF, a
  video message or a bare link to a file is refused with that notice too: the
  bridge cannot send such a part again, and a Teams edit without it would
  delete it.
- A Teams card nested more than eight levels deep now shows as its card line
  ("Card:" with its text and link) instead of its full text: each level costs
  the bridge another read of the card, and real cards nest a few.
- The network config no longer offers `backfill.conversation_count`,
  `backfill.enabled` or the `endpoints` host overrides: the bridge never read
  them. History backfill is switched by mautrix-go's own `backfill.enabled` in
  the main config's `backfill` section, beside `max_initial_messages`, and is
  off by default there. A config that still has the old keys loads as before;
  the bridge leaves them out when it next writes the config.
- The plain text of a message from Teams, which Matrix clients show in
  notifications and where they don't render formatting, is now written by
  mautrix's own HTML parser: bold, italic, code, quotes, lists and headings
  show in Markdown, a code block keeps its indentation, and a web link keeps
  its address. A table's cells run together there; the formatted message
  keeps the table.
- Mentions from Matrix are read by mautrix's own link parser, so `matrix:`
  links and percent-encoded `matrix.to` links to Teams users mention them too.
- The bridge no longer replaces bridgev2's own `set-relay`, `unset-relay`,
  `debug-account-data`, `debug-register-push` and `debug-reset-network`
  commands with a "not supported" reply. bridgev2 answers them itself:
  `set-relay` refuses while relay mode is off in the bridge config, and the
  three debug commands stay limited to bridge administrators. `set-relay` and
  `unset-relay` show in `help` again.
- The bot's avatar follows bridgev2's own `appservice.bot.avatar`. The bridge
  sets the Teams logo as the bot avatar only while that key is empty, when it
  uploads the logo (the first start, or when its cached copy
  `mautrix-teams.icon.<hash>` in the working directory is gone). A set key, or
  `remove`, is never overridden. With the key empty, a bot avatar set by hand is
  replaced when the logo is uploaded; set the key, or `remove`, to keep your
  own.
- Links in adaptive cards follow the same rule as links in messages: ftp and
  magnet addresses become links too, as the Matrix spec allows; javascript:,
  data:, file: and other addresses stay text.
- The bridge finds the homeserver's LiveKit service for Element Call through
  the Matrix spec's stable `GET /_matrix/client/v1/rtc/transports` first, and
  reads `.well-known` only when the homeserver doesn't list one there. Call
  membership, the delayed leave and the LiveKit token stay as Element Call's
  default mode reads them. It reads the spec's `transports` key itself, as
  mautrix-go v0.34.0's `RTCTransports` decodes `rtc_transports`.

### Removed

- The `mute_chats_by_default` network option, which no code ever read. Configs
  that still carry it load as before, and the config upgrade drops it.

### Fixed

- A Teams message holding nothing but an organisation's own emoji is no longer
  left out of Matrix.
- The log line for a Teams meeting going live no longer holds the starter's
  Teams id at the info level; the id is logged at the debug level only.
- Editing a message from Matrix no longer deletes what it carried in Teams: the
  edit sends the message's quote, pictures and file cards again with the new
  text and its mentions, since a Teams edit replaces the whole message. When
  the bridge cannot send them again, it refuses the edit with a notice in the
  room saying the message was not changed in Teams and why, and asks you to
  edit it in Teams instead.
- A Teams card the bridge cannot draw, such as one made of pictures, tables,
  rich text or a hero card, no longer arrives in Matrix as an empty message. It
  shows as a short line, "Card:" with the text it holds, then its link, or
  "Card: open it in Teams to see it" when it holds neither. A card the bridge
  cannot read at all shows that last line too, instead of the whole message
  being left out.
- Cards a message carries in its properties now show after the message's text
  instead of being left out.
- When the push connection to Teams stops delivering without closing, the
  bridge now notices within about two minutes and reconnects, instead of
  waiting until the system gives up on the connection. Before, Teams messages
  could stop reaching Matrix with no error shown.
- After every reconnect, the bridge catches up on the chats that changed while
  it was away, as it already did when Teams reported lost messages. It does so
  at most once every five minutes.
- When Teams refused the bridge's push registration for messages, at its
  renewal or when the connection was made, Teams messages stopped arriving in
  Matrix until the bridge was restarted or the connection dropped, with nothing
  shown. The bridge now treats such a refusal like a dead connection: it
  reconnects, registers again and catches up on the chats that changed. While
  the registration keeps failing, it waits longer between tries, up to five
  minutes. A refused registration for calls is logged and tried again at the
  next registration, and messages keep flowing.
- Every failed registration is now logged with the step that failed and the
  status Teams answered; the answer's text is kept to the debug log.
- Mute, raise hand, lobby admit and deny, screen sharing and hang-up in a Teams
  call no longer fail once the call has run past the sign-in token it started
  with. Each request to the call now takes a current token, and when Teams
  refuses one, the bridge refreshes it once and sends the request again.
- Messages Teams sends as rich-text objects, such as some pictures, now reach
  Matrix as they arrive; before, only a history backfill brought them in. The
  live path takes every message kind the backfill takes.
- The bridge answers every call update Teams pushes with the request's ids, as
  it already did for the call acceptance. Another Teams client reported that
  without them Teams sends the same updates again and stops sending meeting
  roster updates.
- A call update from Teams is no longer written to the log at info level with
  its subject, its join link and the names it carries; at debug the bridge
  logs the call's ids only.
- Backfill no longer stops early in a long chat when the history holds an
  empty stretch (it ends after ten empty history pages in a row), and a message
  edited in Teams comes in once, in its place, with its newest text.
- After the bridge was away, catching up on a chat no longer stops early when
  an old message was edited in the meantime; the messages sent around that
  edit come in too.
- A reply from Matrix shows the quoted message's text in the Teams quote box
  instead of "…", also after the reply is edited, and carries the reference to
  the quoted message that Teams' own replies carry. When the quoted message
  was edited, the quote shows its newest text, as the homeserver reports the
  edit.
- A mention sent from Matrix carries the person's name and the mention id in
  the form Teams' own clients send, and mentions coming from Teams are matched
  to the right person even when Teams lists them out of order, so an @everyone
  or channel mention no longer shows as a mention of someone else.
- When a Matrix user stops typing, the typing indicator in Teams clears at once
  instead of lingering.
- With `sync_teams_presence` on, a Teams contact's presence shows in Matrix
  from the start instead of only after their next change, and the bridge
  renews its presence subscriptions every 30 minutes, so presence no longer
  goes stale while the connection stays up.
- A picture in a Teams message that does not come from the homeserver (Matrix
  shows pictures only from mxc:) is no longer lost: it becomes a link to its
  address, named by its alt text or "image", or only its alt text when the
  address is not one Matrix allows. Inside a link it shows as its alt text.
  Organisation emoji are unchanged.
- Signing in through the browser accepts the pasted address of the blank page
  inside other text (after a space or an opening bracket or quote), without
  its `https://`, and followed by the sentence's comma, semicolon or full stop;
  a full stop right after the code is kept. The log names why a paste was
  refused, never the paste.
- A mention in a plain-text Matrix message (no formatting) highlights the
  person in Teams the way a mention pill does: their name becomes the mention,
  matched only as a whole word, and the mention carries their name.
- The ids in a reply's quote are escaped as HTML attributes.
- Pictures, videos and voice messages sent from Matrix write the address and
  id Teams' media service answers into Teams' HTML escaped, and an answer whose
  object id is not shaped like one is refused before anything is uploaded.
- A picture or file from Matrix that Teams' media service refuses no longer
  shows the service's answer in the room: the notice names the status, and the
  answer's first 512 bytes go to the debug log only.
- A message or edit sent from Matrix is now recognised as the bridge's own even
  when Teams echoes it back before answering the send; such an early echo used
  to be taken as a new message or edit from Teams.
- The bridge no longer uploads its network icon again at every start when its
  working folder cannot be written, such as for a service started in `/`: the
  icon's cache now falls back to the user cache folder and then the temp
  folder, and a write that no folder takes is logged with the paths it tried
  (#10, thanks to @jostreff).
- A plain reply, an edit of a reply or a picture's caption sent from Matrix
  keeps its line breaks in Teams; before, its lines arrived run together.
- A Teams message sent as plain text keeps its line breaks in Matrix, and text
  in it that looks like markup, such as `<b>` or a link, shows as written
  instead of as formatting.

### Security

- A link in a Teams message whose address the Matrix spec does not allow (any
  scheme besides https, http, ftp, mailto and magnet, such as javascript:,
  file:, data: or vbscript:, or a relative address) reaches Matrix as its text
  alone, without the address.
- A shared file's link and a call notice's join link are escaped in the
  formatted message, and a shared file's link becomes a link only when it is a
  web address; other addresses show as text.
- pion/dtls `v3.1.14` fixes six published advisories in the DTLS handshake of
  direct one-to-one calls and of the Element Call media connection, code the
  bridge does reach: a peer could impersonate another through signature scheme
  confusion, grow the handshake cache without bound, or cost CPU with an
  oversized RSA key or a repeated client certificate check. Two more concern
  session resumption, which the bridge doesn't turn on.
- The bridge sends a login's OpenID token to the homeserver's LiveKit service
  only over https: the service's address, from `rtc/transports` and from
  `.well-known` alike, must be an absolute https address with a host, and a
  redirect is followed only to such an address (at most ten, as before). Any
  other address, such as http:// or one without a host, is refused and the
  bridge does not connect to the LiveKit room. Errors from that request name
  only the kind of failure, never the service's URL, host or address.
- The bridge's log lines above the debug level no longer hold the web
  addresses it requests, the network addresses of a call's media connection,
  the names of shared files, people's Teams or Matrix ids, or the text of a
  service's error answer. A failed request names what was asked and its status
  or the kind of failure, such as "dial tcp: connection refused" or "lookup: no
  such host", and the details are logged at the debug level only. Before, a
  failed download of a shared file could log the file's download link, which
  opens the file without signing in.

### Known limits

- The delayed leave of a call uses Synapse's unstable delay parameter
  (`org.matrix.msc4140.delay`), which Synapse marks for removal at the end of
  2026. On a Synapse without it, the delayed leave is refused: the bridge logs
  a warning and joins anyway, and a crash then leaves its call membership until
  the membership expires.

## [34.1] - 2026-12-18

### Added

- A sign-in through the browser (authorization code) beside the device-code
  sign-in, for tenants that block the device code: run `login auth_code`, sign
  in at the link the bot gives, then paste back the address of the blank page
  the browser lands on. Verified with a work or school account (thanks to
  @coffee-the-dev).
- Adaptive cards that bots, workflows and apps post in Teams show in Matrix as
  text with their facts and links, in their thread, instead of Teams' "card
  unsupported" line (thanks to @coffee-the-dev).

## [34.0] - 2026-12-18

Tracks mautrix-go `v0.34.0`.

### Added

- Files sent from Matrix to a Teams channel go to the channel's files folder
  and show there as file cards, as Teams posts them; before, the bridge
  refused them (#8, thanks to @BierDav).

### Changed

- Building the bridge needs Go 1.27 and no longer needs libolm: encryption
  now runs on mautrix-go's own Go implementation of olm.
- On its first start the bridge upgrades its database for mautrix-go
  `v0.34.0`. 33.0 still starts on the upgraded database.
- With `backfill.queue.enabled` or `backfill.queue.manual` on, the bridge no
  longer starts on a standard Matrix homeserver such as Synapse, which can't
  insert messages into history; 33.0 only warned. Turn both off there.

### Fixed

- Personal Microsoft accounts whose Teams ID doesn't start with `8:live:` no
  longer fail to refresh their login with `AADSTS70002`, and commands that
  take `work` or `personal` pick them as personal (#6, thanks to @jostreff).
- Images pasted into a Teams message reach Matrix at their full size and in
  their original format instead of as a smaller JPEG (#7, thanks to
  @aincube).
- Files sent from Matrix to a Teams chat are shared with its members again;
  SharePoint had started refusing the share, so the message failed (#8,
  thanks to @BierDav).

## [33.0] - 2026-11-17

Tracks mautrix-go `v0.33.0` (#4, thanks to @davidj4tech).

### Added

- The bridge runs under a bridgev2 Matrix connector other than mautrix-go's
  appservice one, as on-device bridges do. Element Call and Teams presence
  need the appservice connector, so there they turn off with one log line
  instead of failing at every call or presence update (#5, thanks to
  @davidj4tech).

### Changed

- On its first start the bridge upgrades its database for mautrix-go
  `v0.33.0`. With encryption on, 32.0 refuses to start on the upgraded
  database, so going back needs a backup from before the upgrade.

### Fixed

- When Teams fails to send the calendar's next two weeks at once, the bridge
  asks for them day by day, so the pinned notices of
  `calls.upcoming_meetings` stay current for the days Teams answers. Notices
  of meetings after the first day Teams didn't answer stay as they were. A
  pass Teams answers nothing of is tried again after 2 and then 10 minutes
  instead of an hour.

### Security

- Dependencies with published advisories are updated: grpc `v1.83.2`,
  klauspost/compress `v1.20.2` and cel-go `v0.30.0`. The bridge doesn't call
  the affected code.
- golang.org/x/net `v0.62.0`, which comes with the mautrix-go update, fixes
  slow parsing of crafted HTML (GO-2026-6860), code the bridge does reach.

## [32.0] - 2026-11-13

Tracks mautrix-go `v0.32.0`.

### Added

- In meetings, each Teams person's voice plays on their own tile in Element
  Call while they speak, and is experimental: per-person volume and "mute
  for me" work, and people talking at once share one tile.

### Fixed

- Screen shares from Matrix larger than 1080p (1440p, ultrawide, 4K) reach
  Teams; before, such a share could stay black there.
- A still screen shared from Matrix to Teams stays sharp instead of blurring
  every few seconds, and sharpens sooner after the share starts, after
  someone joins in Teams or after Teams changes its bit rate.
- A shared screen that fits the size Teams takes is sent without rescaling,
  and video sent from Matrix to Teams has less delay.
- A Teams screen share is requested at the size and rate Teams names for
  shares, up to 3840x2160 at 30 frames a second.
- Teams participants joining, leaving, muting and unmuting show in bridged
  calls again; since early November they no longer did.
- Turning a Matrix camera off and on again in a bridged call brings the live
  picture back in Teams within seconds, without replaying the old picture
  first.
- A screen share or camera sent from Matrix no longer freezes for good when
  its RTP clock wraps, about every 13 hours of sending.
- A broken picture sent to a meeting recovers as soon as Teams asks for a
  fresh one.
- If the video encoder stops during a share or call, the bridge starts a new
  one; if that keeps failing, the video ends in Teams after a few restarts
  instead of freezing or flickering for the rest of the call.
- Reactions with an organisation's own emoji show as `:name:` in Matrix
  instead of a raw key. Adding from Matrix a reaction that is already on a
  message adds that same reaction in Teams, an organisation's own emoji
  included.
- Files sent from Matrix without a caption are posted the way the Teams web
  client posts them, with an empty message body (found in
  `yawks/mautrix-teams`).
- A shared file that SharePoint answers with a sign-in or viewer page is
  posted as a link instead of as that page under the file's name (found in
  `yawks/mautrix-teams`).
- Attachments over 64 MiB and shared files over 256 MiB are reported as not
  downloadable instead of arriving cut short.
- If Teams can't be reached when the bridge starts, the login keeps trying on
  its own instead of staying offline until a restart (found in
  `yawks/mautrix-teams`). A sign-in service that answers with a server error
  or "too many requests" at start still leaves the login offline until a
  restart.
- A sign-in Microsoft refuses asks you to log in again, instead of being
  tried again every few seconds while the login still shows as connected.

### Security

- The Teams media token is no longer sent to the media host over plain http
  when a message links an http address there.

## [31.4] - 2026-09-30

### Added

- One-to-one calls with Teams users work, and are experimental: voice, and
  with `calls.video` cameras and screen sharing both ways. See the README for
  what they need beyond Element Call.

### Fixed

- One-to-one calls reach the other side from behind any NAT: the bridge also
  offers a relayed address on the homeserver's TURN server, and only offers
  Opus, which it bridges.
- A one-to-one call no longer ends as soon as it connects when the other
  side's Teams lists comfort noise first among its codecs.
- Mute shows on both sides of a one-to-one call.
- A call you placed that nobody answered no longer shows as a missed call:
  it says "No answer from" the person you called, or "Call declined by".
- Messages, edits and reactions Teams refuses with "too many requests" are
  sent again after the wait Teams asks for, instead of failing.

## [31.3] - 2026-09-28

### Added

- `matrix_to_teams` and `teams_to_matrix` switch invites, kicks, renames and
  pins on or off per direction, and `teams_to_matrix.picture` group
  pictures. Everything stays on by default; a new room always gets the
  chat's name, picture and members.
- Lobby notices come with 👍 and 👎 already on them to click: 👍 lets the
  person in, 👎 turns them away.

## [31.2] - 2026-09-28

### Added

- Pinned messages bridge both ways between Teams and the room's pins.
- A group chat's picture becomes its room's avatar.
- Reactions with a skin tone bridge both ways, and Teams acknowledgements
  show as ✅.
- Text colour, highlight and strikethrough carry over both ways, and code
  blocks from Teams keep their language.
- Messages marked important or urgent in Teams say so in Matrix, and a
  Matrix message starting with `!important` or `!urgent` is sent marked.
- The transcript of a meeting Teams transcribed goes to its room once the
  meeting ends, quoted and as a WebVTT file, in a thread under the notice
  of the call's end (`calls.meeting_transcripts`, on by default).

### Fixed

- Starting a chat with someone you have never chatted with creates the
  Teams chat first, as the web client does.
- A meeting you started in Teams no longer shows your own account in its
  Element Call, and Teams' recording and transcription bots no longer show
  up as call members.
- Speaking indicators in Element Call light up as soon as someone speaks,
  and for everyone speaking at once.
- Blank lines in messages from Teams are kept.
- A message Teams refuses now gets a notice in its room with Teams' reason,
  instead of failing silently.
- A mention of a Teams channel links to the channel's room instead of a user
  that doesn't exist, and tag mentions show as text.

## [31.1] - 2026-09-27

### Added

- Opt-in `calls.upcoming_meetings`: each meeting chat's room keeps a pinned
  notice with its next occurrence from the Teams calendar.
- Opt-in `calls.element_call`: a Teams meeting that is running shows in its
  room as an Element Call. Joining it joins the Teams meeting as you, with
  audio both ways, and the Teams participants appear as call members. Starting the call in a meeting chat's
  room before the meeting runs starts it in Teams. Needs a LiveKit focus in
  the homeserver's `.well-known`.
- `join-meeting` joins any Teams meeting by its join link, `<id>?p=<pass>`
  or ID and passcode, including meetings of other organisations and
  personal accounts. Sent in the management room it creates a room for the
  meeting.
- `status`, `status-message` and `out-of-office` set your Teams status, the
  note shown with it, and your Outlook automatic replies. The bridge never
  changes them on its own.
- Experimental: a login flow for personal Microsoft accounts (Teams free),
  next to work and school accounts; commands take `work` or `personal` to
  pick a login.
- `create-meeting` creates a Teams meeting like "Meet now" and shows it as a
  call.
- In bridged meetings: raised hands and mute go both ways, the lobby shows as
  notices to admit people with a 👍 reaction, and inviting a Teams user's
  ghost rings them into the meeting.
- `calls.video`: cameras and screen sharing both ways in meetings and group
  calls, re-encoded to H.264 with ffmpeg where Element Call sends VP8 or VP9;
  `calls.mirror_camera` flips cameras sent to Teams.
- Work in progress: one-to-one voice calls with Element Call both ways, a
  call started in a one-to-one chat ringing the other side in Teams and a
  colleague's call ringing in Matrix. Video in one-to-one calls is not
  bridged yet.

### Fixed

- Ghosts of users outside the tenant directory (personal Microsoft accounts,
  Skype, phone numbers) that were created before their name was known kept
  their id as display name. The next message they send now renames them.

## [31.0] - 2026-09-26

Tracks mautrix-go `v0.31.0`.

### Added

- Teams membership changes (members added, removed, joining or leaving a
  meeting chat) and chat renames now reach Matrix as they happen instead of
  at the next restart. Display names announced when a visitor joins a meeting
  name their ghost.
- Renaming a group or meeting portal on Matrix renames the Teams chat, and
  inviting or kicking a Teams user in one adds or removes them on Teams.
  Leaving a portal on Matrix does not leave the Teams chat. Direct chats and
  channels no longer advertise renames, and no portal advertises topic
  changes.
- Group chat creation from Matrix now works. It was listed as supported but
  always failed; the created chat is named after the Matrix room name.
- After Trouter reports lost pushes (it does after every reconnect), the
  bridge catches up the affected chats through forward backfill instead of
  losing the messages sent during the gap.
- `call-test` management command: places a short Teams audio call to the
  Teams Echo bot (or a named user), plays a test tone and reports whether the
  call connected, packets each way, and whether the tone came back. It is
  the first piece of call bridging; see `calls.stun_server` in the example
  config.
- Opt-in `presence.sync_teams_presence`: direct-chat partners' Teams
  availability (available, busy, in a call, away, out of office, personal
  note) shows as Matrix presence on their ghosts.
- OpenAPI 3.0 documentation under `docs/openapi/`: the Teams web-client API
  the bridge uses, and a reproducible Teams subset of Microsoft Graph v1.0.

### Fixed

- Images and files from Teams failing with
  `[attachment ... could not be downloaded]`. The skype token is only
  refreshed lazily by chat-service calls, so on a quiet login it sat expired
  while Trouter kept delivering messages whose attachments were then fetched
  with it (`401` from AMS). AMS downloads and uploads now refresh an expired
  token and retry once on `401`.
- Files sent from Matrix (for example `.zip` archives) arrived in Teams as a
  link only the sender could open. Like Teams itself, the bridge now stores
  them in the sender's OneDrive `Microsoft Teams Chat Files` folder, shares
  them with the chat's members and posts a file card, with the caption in
  the same message. Files sent to channel portals are refused with a notice,
  since channel files live in the team's SharePoint site. Images, video and
  voice messages uploaded to Teams are readable by the whole conversation
  instead of only the sender.
- SharePoint/OneDrive files another user shared in a chat failed with
  `403 accessDenied`; they are now fetched through Microsoft Graph's shares
  API when SharePoint refuses them. Skype-style `File.1` attachments are
  downloaded from their `original` view instead of the bare object URL.
- Captions on images and files sent from Matrix were used as the file name
  and never reached Teams. The real file name is uploaded and the caption is
  sent as the message text.
- Ghosts of consumer (`8:live:`), Skype and phone users stayed nameless: the
  tenant directory rejects their ids with `400 InvalidUserId`, which failed
  the whole profile update. They are now named from the display name Teams
  sends with their messages.
- Typing notifications from Teams members the bridge hadn't seen post yet
  failed with `M_FORBIDDEN`; their ghost now joins the portal first.
- The Trouter endpoint id is kept across restarts, so repeated restarts no
  longer accumulate endpoints on the account, and reconnects refresh expired
  tokens before re-registering.
- Trouter event frames are acknowledged; ost reports that Trouter keeps
  retrying unacknowledged ones.
- Catching up a chat after a restart re-downloaded the media of its recent
  messages and uploaded it to the homeserver again, only to drop the messages
  as already bridged. Forward backfill now stops at the newest bridged
  message before converting anything.
- The chat with the Teams Echo bot, which Teams test calls and `call-test`
  create, showed up as an unnamed room: the bridge took the bot for a
  person. Bots are now looked up the way the Teams web client does, so they
  get their names.

### Security

- Downloading images from Teams messages no longer sends the user's skype
  token to whatever host the image URL names. Sticker and Giphy images can
  point at third-party hosts; the token now only goes to Teams media hosts.

### Changed

- Bumped mautrix-go from `v0.28.1` to `v0.31.0` and refreshed dependencies
  (`go.mau.fi/util` `v0.10.1`, `golang.org/x/net` `v0.59.0`,
  `mattn/go-sqlite3` `v1.14.52`, the `golang.org/x/*` line). No bridge code
  changes were needed for the bump itself; new bridgev2 options (login
  connect wait, transient-disconnect debounce) arrive through the regular
  config upgrade. Built with Go 1.27, the first start marks the bridge's
  Olm one-time keys for a one-off repair (mautrix-go's fix for a jsonv2
  encoding bug).
- New dependencies for call media: `pion/ice`, `pion/srtp`, `pion/rtp`,
  `pion/rtcp` and `pion/stun` (pure Go).

## [28.1] - 2026-06-17

Tracks mautrix-go `v0.28.1`.

### Changed

- Bumped mautrix-go from `v0.28.0` to `v0.28.1` and refreshed dependencies
  (`go.mau.fi/util` `v0.9.10`, `coder/websocket` `v1.8.15`, `golang.org/x/net`
  `v0.56.0`). The bump pulls in the bridgev2 fix for child-portal `m.bridge`
  events not updating when a parent space's name or avatar changes, plus
  provisioning retry handling. No bridge code changes were needed.
- Corrected the README feature matrix: Teams-to-Matrix read receipts and
  presence were listed as supported but are not implemented, and Matrix-to-Teams
  group creation was understated as partial. Documented that editing your own
  Matrix-origin messages from Teams requires double-puppeting.
- Rewrote the roadmap to match what actually ships - realtime events,
  reactions, mentions, attachments and group creation were all marked
  unstarted or pending despite being live.

## [28.0] - 2026-06-09

Versioning continues to track the underlying mautrix-go release; `28.0` rides
on mautrix-go `v0.28.0`.

### Changed

- Bumped mautrix-go from `v0.27.0` to `v0.28.0` and refreshed the remaining
  dependencies to their latest releases (`go.mau.fi/util` `v0.9.9`,
  `golang.org/x/net` `v0.55.0`, `rs/zerolog` `v1.35.1`, `mattn/go-sqlite3`
  `v1.14.45`, the `tidwall/*` and `golang.org/x/*` lines). The mautrix-go
  bump needed no bridge code changes.

### Fixed

- A reaction added from Matrix to a Teams message no longer shows up twice.
  The Matrix-origin reaction row was stored under the raw emoji glyph while
  the Teams echo that comes back over Trouter is keyed on the Teams reaction
  key, so the framework could not match them and added a second copy. Both
  sides now key on the Teams reaction key.
- Multi-paragraph messages sent from Matrix no longer collapse into one block
  on Teams. The Teams compose path renders consecutive `<p>` tags as a single
  paragraph, so the bridge now flattens Matrix paragraph breaks into the `<br>`
  separators Teams honours before sending. Code blocks are unaffected.
- Fixed a data race on the per-region service endpoint URLs (`chatSvcBase`,
  `mtBase`, `csaBase`, `amsBase`, `delveBase`). A token refresh could rewrite
  them from one goroutine while a request builder read them from another,
  risking a torn read and a request to a stale or corrupted endpoint. Writes
  and reads now go through `tokenLock`.
- Inbound mentions no longer ping the wrong person when a message also
  mentions a non-person target (a bot, `@channel` or `@team`). Those entries
  carry no MRI and were dropped, which shifted every later mention's index so
  the inline span resolved to the wrong user. Non-person entries are now kept
  as placeholders to preserve the index alignment.
- Edits made on the Teams side now propagate to Matrix. Teams marks a content
  edit with a `properties.edittime` and never sets `skypeeditedid`, while the
  `emotions` property rides along on both edits and reaction republishes. The
  bridge now classifies an update as an edit by a newly-seen `edittime` rather
  than by the presence of `emotions`, which had swallowed every edit as a
  reaction sync. Our own Matrix-side edits are claimed by client message id so
  their echo doesn't bounce back.
- Editing a multi-part Teams message (for example an attachment with a
  caption) now updates every bridged part. The edit handler previously only
  rewrote the first part, leaving the others stale and occasionally writing
  text onto an attachment part. Parts are now matched by their part id.
- Backfill no longer risks spinning on a thread whose history page contains
  only filtered call/system messages. If the server returns the same
  pagination cursor twice the loop now stops instead of re-fetching the same
  page.
- An inbound mention span with an unresolvable index and no visible label is
  no longer dropped silently; it now renders as a bold `@` marker so the
  mention is still visible.
- The outbound own-message dedup cache now evicts entries by age instead of
  map order, so a freshly sent message id can no longer be dropped before its
  Trouter echo arrives and bounce back to Matrix as a duplicate.

## [27.0] - 2026-04-27

Versioning now tracks the underlying mautrix-go release; `27.0` rides on
mautrix-go `v0.27.0`.

### Fixed

- Group, channel and meeting portals now pick up their Teams topic. The
  per-thread `/v1/threads/<id>` API returns thread metadata under the
  top-level `properties` key, while `/conversations` (used at startup) uses
  `threadProperties`; we now read either, and fall back to the calendar
  subject parsed from `properties.meeting` JSON for meeting threads where
  neither topic is set. Existing nameless portals get backfilled on the
  next chat-info refresh.
- Trouter `/v4/a` registration refreshes the skype token on a 401 and
  retries once. Without this the bridge would enter a 5-second reconnect
  loop after Microsoft rotated the websocket and the cached skype token
  expired during the gap, hammering the auth endpoint until manual restart.
- Startup chat sync no longer re-invites you to portals you have manually
  left in Matrix. The bridge now checks the room's member state via the
  homeserver and skips the resync when your membership is `leave` or `ban`.
  Live messages still trigger re-invite, as before.
- Unknown Teams contacts (no profile available, no cached display name) now
  show as the bare AAD GUID instead of the full `8:orgid:<guid>` MRI string,
  and DM rooms with such contacts get the same fallback so Element no longer
  renders the room with the raw MRI as title.

## [26.04.2] - 2026-04-25

### Added

- Incoming Teams calls now post a live `📲 Incoming call from <name>` notice
  in the caller's DM portal within ~1s of the ring, with a self-mention so
  Element fires a Matrix push notification.
- Post-call summaries from the `48:calllogs` system thread are parsed and
  re-routed to the real conversation portal (DM partner for 1:1, thread for
  group calls) instead of opening a virtual `48:calllogs` portal that the
  Teams API rejects with HTTP 400.
- Call notices include direction, caller display name (with cache fallback
  for outgoing calls where Teams omits `targetParticipant.displayName`), and
  call duration when available. Self-calls and voicemail legs are skipped.

### Fixed

- Bot avatar is no longer re-uploaded on every restart. The mxc cache file
  now lives in the bridge working directory (writable under the systemd
  unit's `ReadWritePaths`) so `PrivateTmp=yes` no longer wipes it on boot.
- `RefreshSkypeToken` now refreshes the OAuth bearer first when the cached
  one has expired, and retries once on a 401 from the authz endpoint. This
  was masking expired-bearer cases as `msteams: token expired` and stalling
  read receipts and outbound Matrix events between full reconnect cycles.

## [26.04.1] - 2026-04-24

### Fixed

- Backfill on Synapse now respects `max_initial_messages` instead of stopping
  at one Teams page. The internal pagination loop also counts only
  bridgeable messages toward the target so non-chat events don't shrink it.
- Multi-part messages (text + attachment, etc.) get distinct part IDs so
  they no longer collide on bridgev2's `(message_id, part_id)` UNIQUE
  constraint, which was aborting forward backfill mid-stream.
- Inline Teams emoticons (`:wink:` etc.) render as Unicode in the message
  body instead of being split out as standalone `m.image` parts.
- Messages that convert to nothing (empty HTML shells, system events) are
  skipped via `bridgev2.ErrIgnoringRemoteEvent` instead of being posted as
  blank `m.text` placeholders.
- History messages now populate `parent_id` (thread reply target) and
  `reactions` from `properties.emotions` and `conversationLink`.
- Reactions are deduped by (key, MRI) when parsing emotions so Teams's
  per-emoji history (multiple add/remove cycles) doesn't replay as
  duplicate Matrix reaction events.
- `RichText/UriObject` (inline images and screenshots) is now treated as
  a chat message type and bridged.
- DM portal invites carry `is_direct: true` so Element auto-marks them as
  direct chats without requiring double-puppeting.

## [26.04] - 2026-04-22

### Added

- Initial project scaffold on the mautrix-go `bridgev2` framework.
- `pkg/teamsid` helpers for Teams <-> Matrix identifier conversion.
- `pkg/msteams` protocol client:
  - OAuth2 refresh token flow against `login.microsoftonline.com`.
  - Skype token minting via `teams.microsoft.com/api/authsvc/v1.0/authz`.
  - Automatic region-specific chat service host from the authz response.
  - Authenticated HTTP helper with Bearer / skype / registration auth kinds
    and one-shot 401 retry after token refresh.
  - Conversation list and thread lookup (`/v1/users/ME/conversations`,
    `/v1/threads/{id}`).
  - User profile lookup via the middle-tier `beta/users/{mri}/profile`.
  - Message send, edit, soft-delete, typing, read-marker endpoints.
  - Message history fetch with pageSize / cursor pagination.
  - Teams HTML to Matrix plaintext + HTML conversion, with mention rewrite
    and `<mx-reply>` stripping on the outbound path.
- `pkg/connector` bridgev2 wiring: `NetworkConnector`, `NetworkAPI`,
  cookie-based `LoginProcess`, capabilities, chat info, Matrix->Teams and
  Teams->Matrix event handlers, backfill, start-chat / user search / group
  creation. Chat list is synced on `Connect`.
- Unit tests for `teamsid`, `msteams/util`, `msteams/http`, token refresh
  flow, 401 retry, conversation list, chat type classification, message send,
  delete, history, and HTML conversion.
- Podman `compose.yaml` dev stack with Synapse + Postgres.
- Systemd service unit, tmpfiles / sysusers stanzas.
- AUR `PKGBUILD` with install hooks and dedicated service user.
- Docker build files matching upstream mautrix conventions.
- Pre-commit configuration.

### Stubbed

- Trouter long-poll registration and event pump (`pkg/msteams/trouter.go`).
  The framework is there; the Socket.IO-style protocol decoding still has to
  be ported from `teams_trouter.c`. Until this lands no realtime events
  reach the bridge from Teams.
- Reaction add / remove (`pkg/msteams/messages.go`).
- User search and group chat / 1:1 chat creation
  (`pkg/msteams/contacts.go`).
- AMS attachment upload (`pkg/msteams/messages.go#UploadAttachment`).
- Adaptive card rendering (`pkg/msteams/cards.go`).
