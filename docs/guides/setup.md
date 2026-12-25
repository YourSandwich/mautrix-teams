# Setting up the bridge

The [front page](../../README.md#install-it) has the short way. This page has what comes before and after it.

## As a service on Arch Linux

The AUR package [`mautrix-teams`](https://aur.archlinux.org/packages/mautrix-teams) brings a systemd service and a user of its own. The service reads its files from `/etc/mautrix-teams` and does not change them, so you create them as root:

```sh
sudo mautrix-teams -e -c /etc/mautrix-teams/mautrix-teams.yaml
sudoedit /etc/mautrix-teams/mautrix-teams.yaml
sudo mautrix-teams -g -c /etc/mautrix-teams/mautrix-teams.yaml -r /etc/mautrix-teams/registration.yaml
```

Then let the service read them, and nobody else:

```sh
sudo chown -R root:mautrix-teams /etc/mautrix-teams
sudo chmod -R u=rwX,g=rX,o= /etc/mautrix-teams
```

Copy `registration.yaml` to a place where Synapse can read it, add it to `app_service_config_files`, restart Synapse, and start the bridge:

```sh
sudo systemctl enable --now mautrix-teams
```

## Before the first login, if you have many chats

The bridge creates a room for each of your chats and invites you to it. With more than about 30 chats this reaches the limit Synapse has for invitations, and the first start takes very long. An admin of the homeserver can lift the limit for your account:

```sh
curl -X POST -H "Authorization: Bearer <admin token>" \
  -H "Content-Type: application/json" \
  "https://<your homeserver>/_synapse/admin/v1/users/@you:example.org/override_ratelimit" \
  -d '{"messages_per_second": 0, "burst_count": 0}'
```

## Signing in

Send `login` to the bot and pick the kind of account:

| You have | Pick |
|---|---|
| an account from work or school | Work or school account |
| accounts in several organisations | Work or school account (specific organisation) |
| an account from Outlook.com or Hotmail | Personal Microsoft account |

The bot sends you a link and a code. Some organisations block this kind of sign-in. Use `login auth_code` then: you sign in with the browser, which ends on a blank page, and send the address of that page to the bot.

## Several accounts

Run `login` again to add another account, for example a personal one beside the one from work. `list-logins` shows them.

A command belongs to the account of the room you send it in. In your room with the bot it belongs to the one from work, unless you begin with `work`, `personal` or an ID from `list-logins`:

```
status personal away
```

If two of your accounts are in the same chat, they share one room. With `split_portals` each gets its own.

## Writing as yourself

What you write in the Teams app comes from a stand-in in Matrix, not from your own Matrix account. Send the bot `login-matrix <access token>` to change that. The mautrix documentation has [the ways to get a token](https://docs.mau.fi/bridges/general/double-puppeting.html).

It also makes edits complete. Without it, the bridge can't change a message you sent from Matrix when you edit it in Teams, because Matrix lets nobody but the sender do that.

## Options worth knowing

| Option | What it does |
|---|---|
| `backfill.enabled` | brings in older messages. It stands in the section `backfill`, not under `network`, and is off at first |
| `sync_channels`, `sync_meeting_chats` | leave out the channels of your teams, or the chats of meetings |
| `mark_deleted_as_edit` | shows `(deleted)` in place of a deleted message instead of removing it |
| `presence.send_matrix_typing`, `presence.send_matrix_read_receipts` | whether people in Teams see that you are typing and what you have read |
| `presence.sync_teams_presence` | shows in Matrix whether the people you chat with are available |

[example-config.yaml](../../pkg/connector/example-config.yaml) explains every option for Teams.

## Updating

Read the [changelog](../../CHANGELOG.md) before you update, and make a copy of the database. Some versions change it on their first start, and then the version before may refuse to run with it.
