# mautrix-teams

mautrix-teams is a bridge between Matrix and Microsoft Teams, built like the mautrix bridges for WhatsApp and Slack. Your Teams chats, channels and meetings become rooms in Element or any other Matrix client, and what you write there arrives in Teams under your own name.

It signs in with your account, the same way the Teams client does. You don't need an app registration in Azure, an admin who agrees to it, or a paid Microsoft service. Work, school and personal accounts all work, and you can use several at once.

Calls are bridged too. You join a Teams meeting from Element Call with your microphone, camera and screen, and the people in the meeting have a tile each, so you can mute one of them or turn them down. One-to-one calls ring on both sides.

![Drawing of the same meeting in Element Call and in Teams: the shared screen goes to Teams, the camera comes back](docs/images/video-call.png)

**[Install it](#install-it)** · [Everything it bridges](docs/features.md) · [Set up calls](docs/guides/calls.md)

## Highlights

- Files you send go to your OneDrive or to the channel's folder in SharePoint, and show up as file cards like any other file in Teams
- An edit in Teams replaces the whole message. The bridge sends the quote, the pictures and the files again, so an edit from Matrix doesn't delete them
- Your calendar can be a pinned message with what is still ahead today and tomorrow, and a reminder with the join link comes before each meeting
- If a meeting was transcribed, the transcript is posted in its room after the end
- When people wait in the lobby, you let them in with a 👍 and turn them away with a 👎
- `!important` or `!urgent` at the start of a message marks it that way in Teams
- `join-meeting <link>` works with any Teams meeting, also with one of another company

## How it looks in Matrix

Your organisation is a space, and its teams are spaces inside it:

```
 Acme Corp                     your organisation
  ├── Marketing                a team
  │    ├── General             a channel, its threads are Matrix threads
  │    └── Campaigns
  ├── Meetings                 the chats of your meetings
  │    └── Weekly planning
  ├── Alice                    a chat
  └── Project group            a group chat
```

New messages arrive as they are written. When the connection was gone for a while, the bridge catches up on the chats that changed.

## Install it

You need your own Matrix homeserver, such as Synapse, and the right to change its configuration. The bridge needs PostgreSQL or SQLite, and `ffmpeg` for videos and voice messages.

1. Get the program. For Linux there are [archives for x86-64 and ARM64](https://github.com/YourSandwich/mautrix-teams/releases/latest), and on Arch the package [`mautrix-teams`](https://aur.archlinux.org/packages/mautrix-teams) from the AUR.

2. Write a configuration file:

   ```sh
   ./mautrix-teams -e
   ```

3. Open `config.yaml` and set four things: `address` and `domain` under `homeserver`, who may use the bridge under `permissions`, and the `database`. To get older messages as well, set `enabled` under `backfill` to `true`.

4. Create the registration, add `registration.yaml` to `app_service_config_files` in the configuration of Synapse, and restart Synapse:

   ```sh
   ./mautrix-teams -g
   ```

5. Start the bridge:

   ```sh
   ./mautrix-teams
   ```

6. In Matrix, open a chat with `@msteamsbot:your-server` and send `login`. Pick the kind of account, open the link the bot sends you and sign in. Your chats show up after that.

[Setting up the bridge](docs/guides/setup.md) has the steps for the Arch package, for companies that block this sign-in, and what to do before the first login if you have many chats.

## Limits

- Calls need rooms without encryption, and LiveKit beside your homeserver
- One-to-one calls are younger than the meetings and still have rough edges. They ring in Matrix for work accounts, not for personal ones
- You see up to 9 cameras from Teams at the same time
- You can't see in Matrix who has read your message in Teams
- Roles from Teams don't become power levels in Matrix

## Documentation

| You want to | Go to |
|---|---|
| see what is bridged in which direction | [docs/features.md](docs/features.md) |
| install it properly, or use two accounts | [docs/guides/setup.md](docs/guides/setup.md) |
| join meetings from Element Call | [docs/guides/calls.md](docs/guides/calls.md) |
| know what you can tell the bot | [docs/guides/commands.md](docs/guides/commands.md) |
| understand how a meeting gets into Matrix | [docs/how-it-works/calls.md](docs/how-it-works/calls.md) |
| work with the Teams protocol yourself | [docs/openapi/](docs/openapi), the endpoints of the web client as OpenAPI files |

## Build it

You need Go 1.27 and a C compiler.

```sh
./build.sh
```

## Thanks

[purple-teams](https://github.com/EionRobb/purple-teams) by Eion Robb mapped out the Teams protocol, which would have taken months to do again. The outgoing calls follow [ost](https://github.com/eisbaw/ost) by Mark Ruvald Pedersen. The structure comes from [mautrix-slack](https://github.com/mautrix/slack), and everything on the Matrix side is done by [mautrix-go](https://github.com/mautrix/go), both by Tulir Asokan. [mautrix-discord](https://github.com/mautrix/discord), [Squads](https://github.com/IanTerzo/Squads), [teams-cli](https://github.com/fossteams/teams-cli) and [matrix-teams](https://github.com/gekiclaws/matrix-teams) helped with many details.

## License

AGPL-3.0-or-later, with the [exceptions](LICENSE.exceptions) of the mautrix bridges.
