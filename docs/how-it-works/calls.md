# How a Teams meeting gets into Element Call

You sit in Element Call, ten people sit in Teams, and each of them has a tile that lights up when they speak. This page explains how the bridge does that, although Teams sends it one sound for all ten.

## The problem

Both sides have a server in the middle, but they work differently.

| | Teams | Element Call |
|---|---|---|
| Server | Microsoft's own | LiveKit, on your homeserver |
| Sound you get | one stream with everybody mixed together | one stream for each person |
| Video | H.264 | VP8 or VP9 |
| Who is in the call | a list from Teams | a state event in the Matrix room for each person |

If the bridge passed on what it gets, you would see a single participant called "Teams" that speaks with ten voices. You couldn't tell who is talking, and you couldn't turn down the one with the loud keyboard.

## The idea

The bridge joins the meeting once, as you. On the other side it joins LiveKit many times: once for every person in Teams, each with their own name and picture. Then it decides 50 times a second whose tile the sound belongs to.

```
                     ┌──────────── bridge ────────────┐
                     │                    ┌─ Alice ───┼──>
 Teams ── one mix ───┼──> who is it? ─────┼─ Bob ─────┼──>  LiveKit ──> Element Call
                     │                    └─ Carol ───┼──>
                     │                                │
 Teams <── H.264 ────┼─────────── ffmpeg <────────────┼───  your camera, VP8 or VP9
                     └────────────────────────────────┘
```

## Step by step

1. **You join the call in Element.** The bridge sees that you are in the call of that room and joins the meeting in Teams with your account.
2. **Everybody gets a place.** For each person on the list of Teams, up to 24, the bridge puts a member into the Matrix call and opens a connection to LiveKit.
3. **Sound from Teams.** It arrives as Opus, in packets of 20 milliseconds. Each packet names who can be heard in it. The bridge plays the packet on the tile of that person and gives the others silence. The sound itself is not changed.
4. **Two people at once.** They are in the same mix, so nobody can take them apart. The one who began keeps the sound, and both tiles light up.
5. **Your voice.** Element Call sends Opus and Teams takes Opus, so it goes through as it is.
6. **Video from Teams.** The bridge asks for up to 9 cameras and the shared screen, and passes them on to the tiles as H.264.
7. **Your video.** H.264 would go through, but Element Call normally sends VP8 or VP9. `ffmpeg` turns it into H.264, in the size and speed that Teams says it can take at that moment.

## A still picture that stays sharp

A shared screen is often a document that nobody moves for minutes. Video is sent as one full picture and then changes to it. Many programs send a full picture every few seconds, to be safe. It has to be small enough for the line, so it is a bit blurred, and the text gets sharp again only after some seconds.

So the bridge sends a new full picture when somebody needs one, for example because they just joined, and otherwise once a minute. Compared with one every 10 seconds, still screens were closer to the original in 25 of 28 cases, and never worse.

## When the bridge crashes

People who are in a Matrix call are events in the room, and an event stays when a program dies. So the bridge asks the homeserver for something unusual: "remove this member in 10 seconds". Every 5 seconds it asks to start counting again. If the bridge dies, nobody asks any more, and the homeserver cleans up.

## Limits

- People who talk at the same time can't be turned down one by one
- Calls in encrypted rooms don't work, as the bridge has no keys for the sound there
- One-to-one calls take another way. They go straight to the other person, without a server and without a mix

## In the code

| File | What it does |
|---|---|
| [`pkg/msteams/calls.go`](../../pkg/msteams/calls.go) | joins, rings and hangs up in Teams, and reads who is there |
| [`pkg/teamsmedia/leg.go`](../../pkg/teamsmedia/leg.go) | the connection to Teams for sound |
| [`pkg/teamsmedia/video.go`](../../pkg/teamsmedia/video.go) | the lines for cameras and the shared screen |
| [`pkg/teamsmedia/transcode.go`](../../pkg/teamsmedia/transcode.go) | VP8 and VP9 to H.264 |
| [`pkg/connector/rtcroster.go`](../../pkg/connector/rtcroster.go) | the tiles, and which one gets the sound |
| [`pkg/matrixrtc/member.go`](../../pkg/matrixrtc/member.go) | the members in the Matrix call, and the 10 seconds |

## Read more

- [RFC 3550](https://www.rfc-editor.org/rfc/rfc3550#section-7.1), section 7.1. How a mixer names the people in a packet of sound
- [RFC 6464](https://www.rfc-editor.org/rfc/rfc6464). The loudness that is sent beside the sound and lights up a tile
- [MSC4143](https://github.com/matrix-org/matrix-spec-proposals/pull/4143). How calls work in Matrix
- [MSC4140](https://github.com/matrix-org/matrix-spec-proposals/pull/4140). Events that are sent later, for the 10 seconds
