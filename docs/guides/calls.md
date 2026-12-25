# Calls and meetings

With this set up, a Teams meeting shows up as a call in its Matrix room, and you join it from Element Web or Element X. [How a Teams meeting gets into Element Call](../how-it-works/calls.md) explains what happens in between.

## What you need

Element Call has to work on your homeserver first, without the bridge. That means a LiveKit server and [lk-jwt-service](https://github.com/element-hq/lk-jwt-service) beside it. Element's [guide for self-hosting](https://github.com/element-hq/element-call/blob/livekit/docs/self_hosting.md) explains both.

On top of that the bridge needs:

| | |
|---|---|
| **LiveKit announced by the homeserver** | The bridge asks Synapse for it (`/_matrix/client/v1/rtc/transports`) and looks into `.well-known/matrix/client` if Synapse doesn't list one |
| **Rooms made by the bridge** | `LIVEKIT_FULL_ACCESS_HOMESERVERS` of lk-jwt-service has to include your homeserver. Its default `*` does |
| **An `openid` or `federation` listener in Synapse** | lk-jwt-service checks with it who the bridge is |
| **`max_event_delay_duration` in Synapse**, for example `24h` | Without it, people stay in the call for up to 4 hours after the bridge has crashed |
| **UDP to the outside** | to the media servers of Microsoft, and to LiveKit |

The entry in `.well-known` looks like this:

```json
"org.matrix.msc4143.rtc_foci": [
  {"type": "livekit", "livekit_service_url": "https://matrix-rtc.example.com/livekit/jwt"}
]
```

## Switch it on

```yaml
network:
    calls:
        element_call: true
        video: true
```

`element_call` alone gives you sound. `video` adds cameras and shared screens. It needs `ffmpeg` with `libx264`, because Element Call sends VP8 or VP9 and Teams takes H.264, and each video costs processor time. LiveKit has to allow H.264 as well: put `video/h264` beside `video/vp8` in its `room.enabled_codecs`.

Restart the bridge and send `call-test` to the bot. It calls the echo service of Teams and tells you whether sound goes both ways.

## In a meeting

- A meeting that is running shows as a call in the room of its chat. `join-meeting <link>` does the same for any other meeting, also of another company
- `create-meeting <title>` makes a new meeting and gives you the link for others
- When somebody waits in the lobby, the bridge posts a notice with 👍 and 👎. Click 👍 to let them in
- To ring somebody in Teams, invite them to the room
- Raised hands and muting go both ways

Up to 24 people from Teams get a tile, and up to 9 of their cameras are shown at a time.

## One-to-one calls

Start a call in a chat with one person, and it rings in Teams. If they call you, it rings in Matrix. Element offers these calls as video calls, so turn the camera off before you join if you want to talk only.

These calls don't go through the servers of Microsoft but straight from one end to the other. If the bridge stands behind a router, set `calls.stun_server`. Some routers use another port for every connection, and then you also need a TURN server in Synapse (`turn_uris` and `turn_shared_secret`). The bridge takes it from there.

One-to-one calls are still experimental, and for personal accounts they don't ring in Matrix.

## If something doesn't work

| You see | Look at |
|---|---|
| no call in the room | `element_call`, and whether the bridge finds LiveKit |
| a call without sound | whether UDP gets out, then `call-test` |
| sound but no video | `video`, `ffmpeg -encoders` for `libx264`, and `video/h264` in LiveKit |
| your picture is mirrored for the others | `calls.mirror_camera` |
| people stay in the call after it ended | `max_event_delay_duration` in Synapse |
| nothing in an encrypted room | calls work in rooms without encryption |
