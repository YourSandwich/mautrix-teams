# Commands

Send these to the bot, or in a room of the bridge with `!msteams` in front. `help` lists everything, also what all mautrix bridges have in common.

| Command | What it does |
|---|---|
| `login`, `logout`, `list-logins` | add an account, remove it, or see which you have |
| `search <name>` | find somebody in Teams |
| `start-chat <person>` | open a chat with somebody |
| `status <available, busy, dnd, brb, away, offline, auto>` | set your status in Teams. `auto` gives it back to Teams |
| `status-message <text>` | set the text beside your status. Without a text it is cleared |
| `out-of-office on <text>`, `out-of-office off` | switch your out of office reply on or off |
| `out-of-office 2026-12-20 2027-01-06 <text>` | set it for some days, also with a time as in `2026-12-20T09:00` |
| `meeting-notices agenda on`, `reminder <minutes>` | turn on the pinned agenda or the reminders for yourself |
| `join-meeting <link>` | show any Teams meeting as a call. Without a link: `join-meeting <meeting ID> <passcode>` |
| `create-meeting <title>` | create a meeting and get its link |
| `call-test` | call the echo service of Teams, to see whether calls can work |

`out-of-office` and `status auto` need two permissions in Microsoft Graph, `MailboxSettings.ReadWrite` and `Presence.ReadWrite`. If your organisation refuses them, the bot says so.
