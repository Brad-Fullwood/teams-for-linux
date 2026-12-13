# Desk control

A local channel that lets a presenting desk run a meeting without the Teams window, and a
"Teams video strip" window that shows the remote participants' video and a "Teams guest screen" window that
shows a screen another participant shares. Off by default:
`deskControl.enabled` in config.json, restart to apply.

## Channel

Unix socket `$XDG_RUNTIME_DIR/teams-for-linux/desk-control.sock` (`deskControl.socketPath` overrides it),
mode 0600 in a 0700 folder, so only the user who runs Teams can connect. A unix socket was chosen over
loopback HTTP because any web page in a browser can reach a loopback port. A socket file left by a crashed
instance is removed at start, a live one is left alone and the service does not start.

One request per line, one JSON reply per line. A request is JSON, `{"cmd": "mute", "arg": "on"}`, or
plain text, `mute on`. Actions run one at a time, and `state` answers at once.

| Command | Reply on success |
|---|---|
| `state` | `{ok, in_call, muted, camera, sharing, guest_screen: {name} or null, participants: [{name, video, speaking, hand}], lobby: [name], lobby_count, people}` |
| `join <meeting url or calendar event id>` | `{ok, changed, in_call: true}` after Join now is pressed and the call connects |
| `share on\|off` | `{ok, changed, sharing}` |
| `mute on\|off` | `{ok, changed, muted}` |
| `camera on\|off` | `{ok, changed, camera}` |
| `leave` | `{ok, changed, in_call: false}` |
| `admit` | `{ok, changed, admitted: n}` after everyone in the lobby is admitted |

A failure is `{"ok": false, "error": "..."}`. `muted` is null when the microphone state is not known.
`participants` lists the remote tiles Teams draws on its stage, not the whole roster. A command that asks
for the current state replies `changed: false` without clicking.

`lobby_count` is how many people wait in the lobby. `lobby` names them as far as Teams shows names without
the People pane: the newest arrival from the lobby popup, or every row while the pane is open. `people` is
the number on the People button (everyone in the call, the user included). Teams puts the lobby badge in
its place while someone waits, so `people` is null then. A failed `admit` also returns `admitted`.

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
- `admit` opens the People pane if it is closed, presses each lobby row's Admit button, confirms the
  "Admit this unverified" dialog Teams shows for anonymous guests, and closes the pane again. A hidden
  window draws no frames, so the pane mounts but stays blank: `webContents.capturePage()` before each check
  draws one frame without showing the window.
- `join` first waits up to 75 seconds for the signed-in app to load. A link opened before that lands on the
  anonymous join page.
- `join` takes a meetup-join URL that matches `meetupJoinRegEx`, or a calendar event id that it looks up
  with Graph (`/me/events/{id}?$select=onlineMeeting`). It navigates inside the Teams page without showing
  the window, waits for the pre-join screen and presses Join now.
- `app/browser/tools/deskControl.js` opens both windows as same-origin popups, because a MediaStream cannot
  be handed to a window the main process creates. `videoStripWindow.js` lets those popups
  through `onNewWindow` (frame names random per launch) and makes them frameless with fixed titles. The guest
  screen opens when a share starts and closes when it ends.
- Every Teams selector is in `SELECTORS` in `app/browser/tools/deskControlCore.js`. Fix a changed
  attribute there.

## Checked in a live meeting

The selectors were checked on 2026-12-13 in a Meet now meeting with two anonymous guests, with Teams served
through Defender for Cloud Apps (`*.mcas.ms`). The toolbar buttons are `#microphone-button`, `#video-button`,
`#share-button` and `hangup-main-btn`, and their `data-state` gives mute, camera and sharing. The state service
is only the fallback, because it reports the microphone as unmuted while Teams shows it muted and reports
sharing while the screen picker is open. The share tray item is `share-screen-window-or-tab`, and the share
button stops a running share. Remote video plays in a `<video>` with a MediaStream and keeps playing while the
Teams window is hidden. Speaking is the `data-is-speaking` attribute of `voice-level-stream-outline`. Only the
root window is handled, not multi-account profile views.
