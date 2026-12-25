# Features

*Opt-in* means that it is off until you switch it on in the configuration.

## Messages

| | Matrix to Teams | Teams to Matrix |
|---|:---:|:---:|
| Text with formatting, colours, code blocks | yes | yes |
| Mentions, replies, edits, reactions | yes | yes |
| Threads in channels | yes | yes |
| Threads in chats, as quoted replies | yes | yes |
| Deleted messages | yes | yes |
| Important and urgent messages | yes | yes |
| Pinned messages | yes | yes |
| Typing | yes | yes |
| Read receipts | yes | no |
| Older messages from before the login (opt-in) | - | yes |

Begin a message with `!important` or `!urgent` to mark it in Teams. Teams refuses urgent messages in chats with external people or more than 20 members, so there they go out as important.

An edit in Teams replaces the whole message, so the bridge sends the quote, the pictures and the files again. It can do that for messages you sent since version 34.2. For older ones, and for messages with a card, you get a notice that asks you to edit them in Teams.

## Files and pictures

| | Matrix to Teams | Teams to Matrix |
|---|:---:|:---:|
| Pictures, animated GIFs, captions | yes | yes |
| Videos, converted if needed | yes | yes |
| Voice messages | as a file | yes |
| Files in chats, through OneDrive | yes | yes |
| Files in channels, through SharePoint | yes | yes |
| Stickers and Giphy | - | yes |
| Emoji of your organisation | - | yes |
| Cards | - | text and links |

Teams has no voice messages on the desktop and in the browser, so yours arrive as audio files to download.

## Chats and people

| | Matrix to Teams | Teams to Matrix |
|---|:---:|:---:|
| Adding and removing people | yes | yes |
| Names of group and meeting chats | yes | yes |
| Pictures of group chats | no | yes |
| Names and profile pictures of people | - | yes |
| Job title, department and phone number | - | yes |
| Finding people and starting a chat | yes | - |
| Creating a group chat | yes | - |
| Status of the people you chat with (opt-in) | - | yes |
| Your own status, status message, out of office | yes | no |
| Roles in a chat | no | no |

Adding, removing, renaming and pinning can be switched off for each direction, under `matrix_to_teams` and `teams_to_matrix`.

You can start a chat with people of your own organisation and of those it is connected with. Teams refuses everybody else.

## Calendar and meetings

| | |
|---|---|
| The next date of each meeting, pinned in its room (opt-in) | `calls.upcoming_meetings` |
| What is still ahead today and tomorrow, as a pinned message (opt-in) | `calls.meeting_agenda` |
| A reminder 1 to 60 minutes before a meeting, with the join link (opt-in) | `calls.meeting_reminder_minutes` |
| A notice when a call starts, ends or is recorded | always on |
| The transcript after a meeting that was transcribed | `calls.meeting_transcripts`, on |

The transcript comes for meetings that the bridge saw from the moment the transcription started.

## Calls

All of it is opt-in, and [Calls and meetings](guides/calls.md) explains how to set it up.

| | Matrix to Teams | Teams to Matrix |
|---|:---:|:---:|
| Meetings and group calls | yes | yes |
| Camera and shared screen | yes | up to 9 cameras |
| Muting and raising a hand | yes | yes |
| Letting people in from the lobby | yes | - |
| Joining a meeting by link or code | yes | - |
| Creating a meeting | yes | - |
| Ringing somebody into a meeting | yes | - |
| One-to-one calls | experimental | experimental, work accounts |
| Live captions | - | no |

## Encryption

The bridge can take part in encrypted Matrix rooms. Messages are then encrypted up to the bridge, which has to read them to pass them on. Calls need a room without encryption.

## Small differences

- Teams shows a reaction as a picture only if the emoji is in its own collection. Others appear there as a code
- Font sizes from Teams are dropped, and a Matrix spoiler arrives in Teams as `[spoiler]`
- Only messages the bridge has seen can appear as pinned
