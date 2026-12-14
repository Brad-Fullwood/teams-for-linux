/**
 * Desk control: a local channel that lets the presenting desk run a meeting
 * without the Teams window (deskControl.enabled, off by default).
 *
 * Commands (socketServer.js has the wire format):
 *   state                      {in_call, muted, camera, sharing, guest_screen, participants,
 *                              lobby, lobby_count, people}
 *   join <meeting url|event id> opens the meeting and presses Join now
 *   share on|off               starts the screen share through getDisplayMedia,
 *                              so the xdg portal picker answers, or stops it
 *   mute on|off, camera on|off
 *   leave
 *   admit                      admits everyone waiting in the lobby
 *   hold on|off                freezes the outgoing share on its last frame, or releases it
 * It sends no chat or mail and is separate from the read-only MCP.
 *
 * State comes from two places. TeamsStateService (app/control) gives mute,
 * camera and sharing from the WebRTC senders and the share IPC. The browser
 * tool (app/browser/tools/deskControl.js) sends the stage tiles and whether
 * the toolbar shows a leave button.
 *
 * Actions click the toolbar buttons with executeJavaScript(code, true). The
 * standard route, TeamsControlService's keyboard shortcuts
 * (Ctrl+Shift+M, O, H through webContents.sendInputEvent), was checked and not
 * used: input events go to the focused page and the desk keeps the Teams
 * window hidden or on another screen, and Teams has no shortcut that starts a
 * screen share without its tray. The true flag gives each click a user
 * gesture, which getDisplayMedia needs. Selectors live in
 * app/browser/tools/deskControlCore.js.
 */

const fs = require('node:fs');
const os = require('node:os');
const { isTeamsHost } = require('../helpers/teamsHosts');
const path = require('node:path');
const { clickScript, presentScript, countScript } = require('../browser/tools/deskControlCore');
const { startDeskSocketServer } = require('./socketServer');

const LOG_PREFIX = '[DESK_CONTROL]';
const ON_OFF = new Set(['on', 'off']);
const MAX_NAME = 200;
const MAX_PARTICIPANTS = 100;
const TIMEOUTS = {
  toggle: 4000,
  tray: 5000,
  shareStart: 20000,
  shareStop: 5000,
  leave: 10000,
  signedIn: 75000,
  prejoin: 60000,
  joined: 30000,
  roster: 10000,
  admitOne: 10000,
  admit: 50000,
};
const POLL_MS = 250;

const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));

function resolveSocketPath(config, env = process.env) {
  const configured = config.deskControl?.socketPath;
  if (configured) return configured;
  return path.join(env.XDG_RUNTIME_DIR || os.tmpdir(), 'teams-for-linux', 'desk-control.sock');
}

function sanitiseSnapshot(snapshot) {
  if (!snapshot || typeof snapshot !== 'object' || typeof snapshot.in_call !== 'boolean') return null;
  const list = Array.isArray(snapshot.participants) ? snapshot.participants.slice(0, MAX_PARTICIPANTS) : [];
  const participants = list
    .filter((p) => p && typeof p.name === 'string' && p.name.trim())
    .map((p) => ({ name: p.name.slice(0, MAX_NAME), video: p.video === true, speaking: p.speaking === true, hand: p.hand === true }));
  const flag = (value) => (typeof value === 'boolean' ? value : null);
  return {
    in_call: snapshot.in_call,
    muted: flag(snapshot.muted),
    camera: flag(snapshot.camera),
    sharing: flag(snapshot.sharing),
    guest_screen: typeof snapshot.guest_screen?.name === 'string' ? { name: snapshot.guest_screen.name.slice(0, MAX_NAME) } : null,
    participants,
    lobby: (Array.isArray(snapshot.lobby) ? snapshot.lobby.slice(0, MAX_PARTICIPANTS) : [])
      .filter((name) => typeof name === 'string' && name.trim())
      .map((name) => name.slice(0, MAX_NAME)),
    lobby_count: Number.isInteger(snapshot.lobby_count) && snapshot.lobby_count > 0 ? snapshot.lobby_count : 0,
    people: Number.isInteger(snapshot.people) && snapshot.people >= 0 ? snapshot.people : null,
  };
}

class DeskControlService {
  #config;
  #getWebContents;
  #stateService;
  #graphApiClient;
  #ipcMain;
  #snapshot = { in_call: false, participants: [], lobby: [], lobby_count: 0, people: null };
  #socket = null;
  #queue = Promise.resolve();
  #onSnapshot = null;
  #held = false;
  #holdLoaded = false;
  #gated = false;
  #stageHoldSource = null;
  #timeouts;
  #pollMs;

  /**
   * @param {object} config - app configuration
   * @param {object} deps
   * @param {() => Electron.WebContents|null} deps.getWebContents - the Teams page that holds the call
   * @param {{ getState: () => object }} deps.stateService - TeamsStateService
   * @param {{ makeRequest: Function }|null} deps.graphApiClient - for calendar event ids
   * @param {Electron.IpcMain} deps.ipcMain
   */
  constructor(config, { getWebContents, stateService, graphApiClient = null, ipcMain, timeouts = TIMEOUTS, pollMs = POLL_MS }) {
    this.#config = config;
    this.#getWebContents = getWebContents;
    this.#stateService = stateService;
    this.#graphApiClient = graphApiClient;
    this.#ipcMain = ipcMain;
    this.#timeouts = { ...TIMEOUTS, ...timeouts };
    this.#pollMs = pollMs;
  }

  get socketPath() {
    return resolveSocketPath(this.#config);
  }

  async start() {
    this.#onSnapshot = (event, snapshot) => {
      const active = this.#getWebContents();
      if (active && event?.sender && event.sender !== active) return;
      const clean = sanitiseSnapshot(snapshot);
      if (clean) this.#snapshot = clean;
    };
    this.#ipcMain.on('desk-control-snapshot', this.#onSnapshot);
    this.#socket = await startDeskSocketServer({
      socketPath: this.socketPath,
      handle: (cmd, arg) => this.handle(cmd, arg),
    });
    console.info(`${LOG_PREFIX} Listening`, { socket: path.basename(this.socketPath) });
  }

  async stop() {
    if (this.#onSnapshot) this.#ipcMain.removeListener('desk-control-snapshot', this.#onSnapshot);
    this.#onSnapshot = null;
    await this.#socket?.close();
    this.#socket = null;
  }

  /**
   * One action at a time, so two desk keys cannot interleave clicks. state only
   * reads, so it answers at once while a join or the share picker is waiting.
   */
  handle(cmd, arg = '') {
    if (cmd === 'state') return this.#dispatch(cmd, '');
    // A hold has to beat the frames of a workspace change, so it does not wait
    // behind a join or an admit.
    if (cmd === 'hold') return this.#dispatch(cmd, String(arg).trim());
    const run = this.#queue.then(() => this.#dispatch(cmd, String(arg).trim()));
    this.#queue = run.catch(() => {});
    return run;
  }

  async #dispatch(cmd, arg) {
    switch (cmd) {
      case 'state': {
        const state = this.state();
        // The desk polls state through a call. Loading the hold here puts every
        // share of the call behind the gate, also one started in the Teams window.
        if (state.in_call && !this.#holdLoaded) {
          this.#holdLoaded = true;
          this.#stageHold().catch(() => {
            this.#holdLoaded = false;
          });
        }
        if (!state.in_call) this.#holdLoaded = false;
        // A share started in the Teams window got no command that asked the gate.
        if (state.sharing && !state.gated) {
          this.#run('globalThis.__tflStageHold?.status()')
            .then((status) => {
              this.#gated = status?.gated === true;
            })
            .catch(() => {});
        }
        return { ok: true, ...state };
      }
      case 'mute':
        return this.#toggle(arg, 'muted', 'micButton');
      case 'camera':
        return this.#toggle(arg, 'camera', 'cameraButton');
      case 'share':
        return this.#share(arg);
      case 'leave':
        return this.#leave();
      case 'join':
        return this.#join(arg);
      case 'admit':
        return this.#admit();
      case 'hold':
        return this.#hold(arg);
      default:
        return { ok: false, error: `unknown command: ${cmd}` };
    }
  }

  state() {
    const observed = this.#stateService?.getState() ?? {};
    const inCall = this.#snapshot.in_call || observed.inCall === true;
    // The call toolbar's data-state is the source of truth. The WebRTC state
    // service reports the microphone as unmuted while Teams shows it muted, and
    // reports sharing while the screen picker is still open, so it is only the
    // fallback for a snapshot without toolbar state.
    const snap = this.#snapshot;
    const mic = observed.microphoneControlState;
    const observedMuted = mic === 'muted' || mic === 'unmuted' ? mic === 'muted' : null;
    return {
      in_call: inCall,
      muted: inCall ? (snap.muted ?? observedMuted) : null,
      camera: inCall ? (snap.camera ?? observed.cameraEnabled === true) : false,
      sharing: inCall ? (snap.sharing ?? observed.screenSharing === true) : false,
      guest_screen: inCall ? (snap.guest_screen ?? null) : null,
      participants: inCall ? snap.participants : [],
      lobby: inCall ? (snap.lobby ?? []) : [],
      lobby_count: inCall ? (snap.lobby_count ?? 0) : 0,
      people: inCall ? (snap.people ?? null) : null,
      held: this.#held,
      gated: inCall && (snap.sharing ?? observed.screenSharing === true) ? this.#gated : false,
    };
  }

  /**
   * Loads the stage hold into the Teams page when it is not there (first use,
   * or after Teams reloaded) and keeps timers running at full rate while the
   * Teams window is hidden, because the gate releases frames on a timer.
   */
  async #stageHold(call) {
    const contents = this.#getWebContents();
    contents?.setBackgroundThrottling?.(false);
    if (!(await this.#run('Boolean(globalThis.__tflStageHold)'))) {
      this.#stageHoldSource ??= fs.readFileSync(path.join(__dirname, '..', 'screenSharing', 'stageHold.js'), 'utf8');
      await this.#run(this.#stageHoldSource);
      if (this.#held) await this.#run('globalThis.__tflStageHold.set(true)');
    }
    return call ? this.#run(`globalThis.__tflStageHold.${call}`) : null;
  }

  /**
   * hold on keeps the call on the last frame of the share, hold off lets the
   * capture through again. gated says whether a running share passes through
   * the gate. The desk covers the stage itself when it does not.
   */
  async #hold(arg) {
    if (!ON_OFF.has(arg)) return { ok: false, error: 'argument must be on or off' };
    this.#held = arg === 'on';
    const status = await this.#stageHold(`set(${this.#held})`);
    this.#gated = status?.gated === true;
    return { ok: true, held: status?.held === true, gated: this.#gated };
  }

  async #run(code) {
    const contents = this.#getWebContents();
    if (!contents || contents.isDestroyed?.()) throw new Error('Teams window is not available');
    return contents.executeJavaScript(code, true);
  }

  async #waitFor(check, timeoutMs) {
    const end = Date.now() + timeoutMs;
    for (;;) {
      if (await check()) return true;
      if (Date.now() >= end) return false;
      await sleep(this.#pollMs);
    }
  }

  async #click(key) {
    return this.#run(clickScript(key));
  }

  async #toggle(arg, field, key) {
    if (!ON_OFF.has(arg)) return { ok: false, error: 'argument must be on or off' };
    const before = this.state();
    if (!before.in_call) return { ok: false, error: 'not in a call' };
    if (before[field] === null) return { ok: false, error: `${field} state is unknown` };
    const wanted = arg === 'on';
    if (before[field] === wanted) return { ok: true, changed: false, [field]: wanted };
    if (!(await this.#click(key))) return { ok: false, error: `${key} not found` };
    const done = await this.#waitFor(() => this.state()[field] === wanted, this.#timeouts.toggle);
    return done ? { ok: true, changed: true, [field]: wanted } : { ok: false, error: `${field} did not change` };
  }

  async #share(arg) {
    if (!ON_OFF.has(arg)) return { ok: false, error: 'argument must be on or off' };
    const before = this.state();
    if (!before.in_call) return { ok: false, error: 'not in a call' };
    const wanted = arg === 'on';
    if (before.sharing === wanted) return { ok: true, changed: false, sharing: wanted };

    if (wanted) {
      await this.#stageHold();
      if (!(await this.#click('shareButton'))) return { ok: false, error: 'shareButton not found' };
      const tray = await this.#waitFor(() => this.#run(presentScript('shareScreenItem')), this.#timeouts.tray);
      if (!tray || !(await this.#click('shareScreenItem'))) return { ok: false, error: 'share tray screen item not found' };
      const started = await this.#waitFor(() => this.state().sharing, this.#timeouts.shareStart);
      if (!started) return { ok: false, error: 'share did not start' };
      const status = await this.#stageHold('status()');
      this.#gated = status?.gated === true;
      return { ok: true, changed: true, sharing: true, gated: this.#gated };
    }

    // Teams has no separate stop control: the share button stops a running share.
    if (!(await this.#click('shareButton'))) return { ok: false, error: 'shareButton not found' };
    const stopped = await this.#waitFor(() => !this.state().sharing, this.#timeouts.shareStop);
    return stopped ? { ok: true, changed: true, sharing: false } : { ok: false, error: 'share did not stop' };
  }

  async #leave() {
    if (!this.state().in_call) return { ok: true, changed: false, in_call: false };
    // With a share running, hang up opens a "You're currently sharing" dialog instead of leaving.
    if (this.state().sharing) {
      const stopped = await this.#share('off');
      if (!stopped.ok) return stopped;
    }
    if (!(await this.#click('leaveButton'))) return { ok: false, error: 'leaveButton not found' };
    const left = await this.#waitFor(() => !this.state().in_call, this.#timeouts.leave);
    return left ? { ok: true, changed: true, in_call: false } : { ok: false, error: 'still in the call' };
  }

  // A hidden window draws no frames, so panes such as the roster mount but do
  // not render until one is drawn. capturePage draws one even while the window
  // is hidden (the default stayHidden false).
  async #frame() {
    const contents = this.#getWebContents();
    await contents?.capturePage?.().catch(() => null);
  }

  async #count(key) {
    return Number(await this.#run(countScript(key))) || 0;
  }

  /**
   * Admits everyone in the lobby through the People pane, one row at a time,
   * confirming the dialog Teams shows for unverified guests. Opens the pane
   * when it is closed and closes it again. Each row's own Admit button is
   * used because that route was tested live with unverified guests.
   */
  async #admit() {
    const before = this.state();
    if (!before.in_call) return { ok: false, error: 'not in a call' };
    if (before.lobby_count === 0) return { ok: true, changed: false, admitted: 0 };
    let admitted = 0;
    let opened = false;
    try {
      if (!(await this.#run(presentScript('rosterOpen')))) {
        if (!(await this.#click('rosterButton'))) return { ok: false, error: 'rosterButton not found', admitted };
        opened = true;
      }
      const rows = await this.#waitFor(async () => {
        await this.#frame();
        return (await this.#count('lobbyRow')) > 0;
      }, this.#timeouts.roster);
      if (!rows) return { ok: false, error: 'nobody waiting in the People pane', admitted };
      const end = Date.now() + this.#timeouts.admit;
      for (let waiting = await this.#count('lobbyRow'); waiting > 0; waiting = await this.#count('lobbyRow')) {
        if (Date.now() >= end) return { ok: false, error: 'admit timed out', admitted };
        if (!(await this.#click('admitButton'))) return { ok: false, error: 'admitButton not found', admitted };
        const gone = await this.#waitFor(async () => {
          await this.#frame();
          if (await this.#run(presentScript('admitUnverified'))) await this.#click('admitUnverified');
          return (await this.#count('lobbyRow')) < waiting;
        }, this.#timeouts.admitOne);
        if (!gone) return { ok: false, error: 'guest still waiting after Admit', admitted };
        admitted += 1;
      }
      return { ok: true, changed: admitted > 0, admitted };
    } finally {
      if (opened && (await this.#run(presentScript('rosterOpen')).catch(() => false))) {
        await this.#click('rosterButton').catch(() => null);
        await this.#frame();
      }
    }
  }

  #isMeetingUrl(url) {
    const pattern = this.#config.meetupJoinRegEx;
    if (!pattern) return false;
    try {
      return new RegExp(pattern).test(url);
    } catch {
      return false;
    }
  }

  async resolveJoinUrl(arg) {
    if (!arg) throw new Error('join needs a meeting URL or a calendar event id');
    if (/^https:\/\//i.test(arg)) {
      if (!this.#isMeetingUrl(arg)) throw new Error('not a Teams meeting URL');
      return arg;
    }
    if (!this.#graphApiClient) throw new Error('Graph API is not available to look up the event');
    const result = await this.#graphApiClient.makeRequest(`/me/events/${encodeURIComponent(arg)}?$select=onlineMeeting`);
    const url = result?.success ? result.data?.onlineMeeting?.joinUrl : null;
    if (!url) throw new Error('event not found or it has no Teams meeting');
    if (!this.#isMeetingUrl(url)) throw new Error('event join link is not a Teams meeting URL');
    return url;
  }

  async #join(arg) {
    if (this.state().in_call) return { ok: false, error: 'already in a call' };
    const url = await this.resolveJoinUrl(arg);
    const contents = this.#getWebContents();
    if (!contents || contents.isDestroyed?.()) throw new Error('Teams window is not available');
    // A link opened before sign-in finishes (20 to 60 seconds after the app
    // starts) lands on the anonymous join page, which ignores later navigation.
    const signedIn = await this.#waitFor(() => this.#run(presentScript('signedIn')).catch(() => false), this.#timeouts.signedIn);
    if (!signedIn) return { ok: false, error: 'Teams is still loading or is signed out' };
    // Same in-app navigation as Menus.joinMeetingWithUrl, without showing or
    // focusing the window and without an error dialog: the desk reports errors.
    const parsed = new URL(url);
    let target = parsed.href;
    try {
      const current = new URL(contents.getURL());
      if (current.protocol === 'https:' && isTeamsHost(current.hostname)) {
        target = current.origin + parsed.pathname + parsed.search + parsed.hash;
      }
    } catch {
      // Not on a Teams page: navigate to the link as it is.
    }
    await contents.executeJavaScript(`window.location.assign(${JSON.stringify(target)});`, true);
    console.info(`${LOG_PREFIX} Opening meeting`);

    const prejoin = await this.#waitFor(() => this.#run(presentScript('prejoinJoinButton')).catch(() => false), this.#timeouts.prejoin);
    if (!prejoin || !(await this.#click('prejoinJoinButton'))) return { ok: false, error: 'Join now button not found' };
    const joined = await this.#waitFor(() => this.state().in_call, this.#timeouts.joined);
    return joined ? { ok: true, changed: true, in_call: true } : { ok: false, error: 'Join now pressed, call not connected' };
  }
}

module.exports = { DeskControlService, resolveSocketPath, sanitiseSnapshot };
