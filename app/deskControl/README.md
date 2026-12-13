# Desk control

A local channel that lets a presenting desk run a meeting without the Teams window, and a
"Teams video strip" window that shows the remote participants' video. Off by default:
`deskControl.enabled` in config.json, restart to apply.

## Channel

Unix socket `$XDG_RUNTIME_DIR/teams-for-linux/desk-control.sock` (`deskControl.socketPath` overrides it),
mode 0600 in a 0700 folder, so only the user who runs Teams can connect. A unix socket was chosen over
loopback HTTP because any web page in a browser can reach a loopback port. A socket file left by a crashed
instance is removed at start, a live one is left alone and the service does not start.

One request per line, one JSON reply per line. A request is JSON, `{"cmd": "mute", "arg": "on"}`, or
plain text, `mute on`. Commands run one at a time.

| Command | Reply on success |
|---|---|
| `state` | `{ok, in_call, muted, camera, sharing, participants: [{name, video, speaking, hand}]}` |
| `join <meeting url or calendar event id>` | `{ok, changed, in_call: true}` after Join now is pressed and the call connects |
| `share on\|off` | `{ok, changed, sharing}` |
| `mute on\|off` | `{ok, changed, muted}` |
| `camera on\|off` | `{ok, changed, camera}` |
| `leave` | `{ok, changed, in_call: false}` |

A failure is `{"ok": false, "error": "..."}`. `muted` is null when the microphone state is not known.
`participants` lists the remote tiles Teams draws on its stage, not the whole roster. A command that asks
for the current state replies `changed: false` without clicking.

By hand: `echo state | socat - UNIX-CONNECT:$XDG_RUNTIME_DIR/teams-for-linux/desk-control.sock`.
The work-assistant client is `scripts/teams_desk.py`.

## How it works

- `index.js` (main process) holds the socket service. Mute, camera and sharing come from
  `TeamsStateService` (app/control), which reads the WebRTC senders through the speakingIndicator tool.
  The tiles and whether the toolbar shows a leave button come from the browser tool on the
  `desk-control-snapshot` IPC channel.
- Actions click the toolbar with `executeJavaScript(code, true)`, which carries a user gesture, so share
  start reaches `getDisplayMedia` and, with WebRTCPipeWireCapturer, the xdg portal picker. The Teams
  keyboard shortcuts were checked and not used: input events go to the focused page and the desk keeps the
  Teams window hidden or on another screen.
- `join` takes a meetup-join URL that matches `meetupJoinRegEx`, or a calendar event id that it looks up
  with Graph (`/me/events/{id}?$select=onlineMeeting`). It navigates inside the Teams page without showing
  the window, waits for the pre-join screen and presses Join now.
- `app/browser/tools/deskControl.js` opens the strip as a same-origin popup, because a MediaStream cannot
  be handed to a window the main process creates. `videoStripWindow.js` lets that popup through
  `onNewWindow` (frame name random per launch) and makes it frameless with the fixed title.
- Every Teams selector is in `SELECTORS` in `app/browser/tools/deskControlCore.js`. Fix a changed
  attribute there.

## Not verified against a live meeting

Selectors come from the Teams web bundle in the service worker cache on 2026-12-11. The toolbar buttons
(`calling-mic-button`, `calling-video-button`, `calling-share-button`, `calling-hangup-main-button`) are in
the calling test id enum, the share tray item inside `share-tray-v3-screens` and `stop-sharing` are guesses,
and whether remote video plays in a `<video>` with a MediaStream or in a `<canvas>` is not known. Speaking
is read from the speaker ring's computed style. Teams may stop drawing remote video while its own window
is hidden or minimised, which would freeze the strip. Only the root window is handled, not multi-account
profile views.
