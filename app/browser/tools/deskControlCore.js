/**
 * Desk control core: the Teams DOM facts the desk control channel depends on,
 * and the pure functions that read them. No Electron access, so unit tests can
 * drive it with fake elements. Used by the browser tool (deskControl.js) and by
 * the main process (app/deskControl), which builds its click scripts from the
 * same table.
 *
 * Every selector Teams can change lives in SELECTORS. A live check that finds a
 * changed attribute fixes it here and nowhere else. Each entry is a list of
 * candidates tried in order.
 *
 * The values were checked in a live meeting on 2026-12-13 (Teams behind
 * Defender for Cloud Apps, two anonymous guests), following the test plan in
 * .scratch/prompter-redesign/job-teams-desk-control.md (work-assistant repo).
 */

const SELECTORS = {
  // Meeting toolbar, checked in a live meeting on 2026-12-13. Mic, camera and
  // share carry only an id. Their data-state attribute gives the toolbar state
  // (TOOLBAR_STATES below).
  micButton: ['#microphone-button'],
  cameraButton: ['#video-button'],
  shareButton: ['#share-button'],
  leaveButton: ['[data-tid="hangup-main-btn"]', '#hangup-button'],
  // Share tray item that starts getDisplayMedia ("Share a screen, window, or tab").
  shareScreenItem: ['[data-tid="share-screen-window-or-tab"]'],
  // Account picture in the title bar, drawn once the signed-in app has loaded.
  signedIn: ['[data-tid="me-control-avatar-trigger"]'],
  // Signed-in prejoin screen.
  prejoinJoinButton: ['[data-tid="prejoin-join-button"]'],
  // Stage tiles.
  tileName: ['[data-tid="calling-stage-item-info-bar-participant-info"]', '[data-tid="participant-info-nametag"]'],
  stream: ['[data-tid="calling-stream"]'],
  // Tile of a shared screen. It is drawn up to two seconds before its
  // calling-stream element with data-type="screen-sharing".
  screenShareTile: ['[data-stream-type="ScreenSharing"]'],
  handRaised: ['[data-tid="raise-hand-stream-outline"]'],
  // Carries data-is-speaking="true" while the participant talks.
  voiceLevel: ['[data-tid="voice-level-stream-outline"]'],
  videoDisabled: ['[data-cid="stage-video-disabled"]'],
  self: ['[data-tid="calling-myself-video"]', '[data-tid="myself-video"]', '[data-tid="calling-myself-video-container"]'],
  // People button and roster pane, checked with anonymous guests waiting on
  // 2026-12-13. The button shows the number of people in the call, or the
  // lobby badge in its place while someone waits.
  rosterButton: ['#roster-button'],
  rosterOpen: ['#roster-button[aria-expanded="true"]'],
  rosterCount: ['#roster-button [data-tid="roster-button-tile"]'],
  lobbyBadge: ['#roster-button [data-tid="roster-button-badge"]'],
  // "Waiting in the lobby" banner and the popup that names the newest arrival.
  lobbyNotice: ['[data-tid="ufd_lobby"]', '[data-tid="lobby-popup"]'],
  lobbyPopupName: ['[data-tid^="participants-in-lobby: "]'],
  // Roster pane rows of people waiting. The data-tid ends with the name.
  lobbyRow: ['[data-tid^="participantsInLobby-"]'],
  admitButton: ['[data-tid^="participantsInLobby-"] button[aria-label="Admit participant in lobby"]'],
  // Confirm dialog "Admit this unverified ..." shown for anonymous guests.
  admitUnverified: ['[data-tid="admit-suspected-admit-button"]'],
};

// data-state values of the toolbar buttons that mean off (mic, camera) or on
// (share). Other values seen: mic-volume-renderer (unmuted), call-video
// (camera on), call-control-present-new (not sharing).
const TOOLBAR_STATES = {
  micOff: 'mic-off',
  cameraOff: 'call-video-off',
  sharing: 'call-control-stop-presenting-new',
};

function first(root, key) {
  for (const selector of SELECTORS[key]) {
    const found = root?.querySelector?.(selector);
    if (found) return found;
  }
  return null;
}

function all(root, key) {
  const seen = new Set();
  const out = [];
  for (const selector of SELECTORS[key]) {
    for (const el of root?.querySelectorAll?.(selector) ?? []) {
      if (!seen.has(el)) {
        seen.add(el);
        out.push(el);
      }
    }
  }
  return out;
}

function clean(value) {
  return (value || '').replace(/\s+/g, ' ').trim();
}

// The outermost ancestor of a name element that holds no other tile name,
// which is the tile itself. Same rule as captionRoot in liveCaptionsCore.js.
function tileRoot(nameEl, root) {
  let tile = nameEl;
  let parent = tile.parentElement;
  while (parent && parent !== root && all(parent, 'tileName').length === 1) {
    tile = parent;
    parent = parent.parentElement;
  }
  return tile;
}

function isSelf(tile) {
  return SELECTORS.self.some((s) => tile.matches?.(s) || tile.querySelector?.(s));
}

function liveVideoTrack(stream) {
  const tracks = typeof stream?.getVideoTracks === 'function' ? stream.getVideoTracks() : [];
  return tracks.some((t) => t.readyState !== 'ended' && t.enabled !== false);
}

/**
 * The media a tile shows, for the strip to mirror. Remote video plays in a
 * <video> with a MediaStream. The <canvas> case is kept for tiles Teams draws
 * itself. Returns { kind: 'stream', stream } or { kind: 'canvas', canvas } or null.
 */
function tileMedia(tile) {
  const stream = first(tile, 'stream');
  return !stream || isScreenShare(stream) ? null : streamMedia(stream);
}

function isScreenShare(streamEl) {
  return streamEl?.getAttribute?.('data-type') === 'screen-sharing';
}

function isScreenShareTile(tile) {
  return SELECTORS.screenShareTile.some((s) => tile.matches?.(s) || tile.querySelector?.(s));
}

function streamMedia(stream) {
  const video = stream.querySelector?.('video');
  if (video?.srcObject && liveVideoTrack(video.srcObject)) return { kind: 'stream', stream: video.srcObject };
  const canvas = stream.querySelector?.('canvas');
  if (canvas) return { kind: 'canvas', canvas };
  return null;
}

/** Teams marks the speaking tile on its voice level outline. */
function isSpeaking(tile) {
  return first(tile, 'voiceLevel')?.getAttribute?.('data-is-speaking') === 'true';
}

/**
 * Reads the remote participants on the stage. Returns
 * [{ name, video, speaking, hand, media }] in document order. Teams draws
 * only the tiles that fit its own layout, so a large meeting lists the
 * participants on stage, not the whole roster.
 */
function readTiles(root) {
  const tiles = [];
  const seen = new Set();
  for (const nameEl of all(root, 'tileName')) {
    const tile = tileRoot(nameEl, root);
    if (seen.has(tile) || isSelf(tile)) continue;
    seen.add(tile);
    if (isScreenShareTile(tile) || isScreenShare(first(tile, 'stream'))) continue;
    const name = clean(nameEl.textContent) || clean(tile.getAttribute?.('aria-label'));
    if (!name) continue;
    const media = tileMedia(tile);
    tiles.push({
      name,
      video: media !== null && !first(tile, 'videoDisabled'),
      speaking: isSpeaking(tile),
      hand: first(tile, 'handRaised') !== null,
      media,
    });
  }
  return tiles;
}

// Teams rebuilds the whole stage when a share starts or stops, and for up to
// 1.3 seconds (measured 2026-12-13) the DOM has no participant tiles.
const TILE_HOLD_MS = 3000;

/**
 * Keeps participants who are off the stage for less than TILE_HOLD_MS, at their
 * old position. held is the previous return value ([] at call start). Returns
 * [{ key, seen, tile }].
 */
function holdTiles(held, tiles, now) {
  const counts = new Map();
  const next = tiles.map((tile) => {
    const n = counts.get(tile.name) ?? 0;
    counts.set(tile.name, n + 1);
    return { key: `${tile.name}#${n}`, seen: now, tile };
  });
  const present = new Set(next.map((entry) => entry.key));
  held.forEach((entry, index) => {
    if (!present.has(entry.key) && now - entry.seen < TILE_HOLD_MS) next.splice(index, 0, entry);
  });
  return next;
}

/**
 * The screen another participant shares, as { name, media }, or null. Teams
 * also draws a preview of the user's own share, so the caller passes sharing
 * from toolbarState and nothing is returned while it is true.
 */
function readGuestScreen(root, sharing) {
  if (sharing === true) return null;
  for (const streamEl of all(root, 'stream')) {
    if (!isScreenShare(streamEl)) continue;
    const media = streamMedia(streamEl);
    if (!media) continue;
    let name = '';
    for (let el = streamEl; el && el !== root && !name; el = el.parentElement) {
      const names = all(el, 'tileName');
      if (names.length > 1) break;
      name = clean(names[0]?.textContent);
    }
    return { name, media };
  }
  return null;
}

function count(text) {
  const n = Number.parseInt(clean(text), 10);
  return Number.isInteger(n) && n >= 0 ? n : null;
}

// Elements matching key that are not inside another match, so a row whose
// children reuse the data-tid prefix counts once.
function outermost(root, key) {
  const found = all(root, key);
  const set = new Set(found);
  return found.filter((el) => {
    for (let p = el.parentElement; p && p !== root; p = p.parentElement) if (set.has(p)) return false;
    return true;
  });
}

/**
 * People waiting in the lobby, as { names, count }. With the roster pane open
 * every row is read. Otherwise only the popup's newest name is known, and the
 * count comes from the People button badge. The badge also counts other
 * activity, so it is used only while the lobby banner or popup shows.
 */
function readLobby(root) {
  const rows = outermost(root, 'lobbyRow');
  if (rows.length > 0) {
    const names = rows.map((row) => clean(row.getAttribute?.('data-tid')).slice('participantsInLobby-'.length)).filter(Boolean);
    return { names, count: rows.length };
  }
  const names = all(root, 'lobbyPopupName')
    .map((el) => clean(el.getAttribute?.('data-tid')).slice('participants-in-lobby: '.length))
    .filter(Boolean);
  if (names.length === 0 && !first(root, 'lobbyNotice')) return { names: [], count: 0 };
  return { names, count: Math.max(count(first(root, 'lobbyBadge')?.textContent) ?? 0, names.length, 1) };
}

/** Number of people in the call from the People button, or null while the lobby badge replaces it. */
function readPeople(root) {
  return count(first(root, 'rosterCount')?.textContent);
}

function inCall(root) {
  return first(root, 'leaveButton') !== null;
}

/**
 * Mic, camera and share state from the toolbar buttons' data-state. A value is
 * null when its button is missing or has no data-state.
 */
function toolbarState(root) {
  const read = (key) => first(root, key)?.getAttribute?.('data-state') || null;
  const mic = read('micButton');
  const camera = read('cameraButton');
  const share = read('shareButton');
  return {
    muted: mic === null ? null : mic === TOOLBAR_STATES.micOff,
    camera: camera === null ? null : camera !== TOOLBAR_STATES.cameraOff,
    sharing: share === null ? null : share === TOOLBAR_STATES.sharing,
  };
}

function initials(name) {
  const words = clean(name).replace(/\(.*?\)/g, '').split(' ').filter(Boolean);
  if (words.length === 0) return '?';
  const letters = words.length === 1 ? words[0].slice(0, 2) : words[0][0] + words[words.length - 1][0];
  return letters.toUpperCase();
}

/**
 * Grid for n tiles in a w x h strip, at most two rows, 16:9 tiles. Picks the
 * row count that gives the larger tiles. Returns { rows, cols, tileW, tileH }.
 */
function stripLayout(n, w, h, gap = 8) {
  if (n <= 0) return { rows: 0, cols: 0, tileW: 0, tileH: 0 };
  let best = null;
  for (const rows of [1, 2]) {
    if (rows > n) continue;
    const cols = Math.ceil(n / rows);
    const cellW = (w - gap * (cols + 1)) / cols;
    const cellH = (h - gap * (rows + 1)) / rows;
    const tileW = Math.floor(Math.min(cellW, (cellH * 16) / 9));
    const tileH = Math.floor((tileW * 9) / 16);
    if (!best || tileW > best.tileW) best = { rows, cols, tileW, tileH };
  }
  return best;
}

/**
 * Source of a function that clicks the first element matching one of the
 * candidate selectors for each key, in the page. The main process runs it
 * with executeJavaScript(code, true), so the click carries a user gesture
 * (getDisplayMedia needs one). Evaluates to the selector clicked, or null.
 */
function clickScript(key) {
  if (!SELECTORS[key]) throw new Error(`Unknown selector key: ${key}`);
  const candidates = JSON.stringify(SELECTORS[key]);
  return `(() => { for (const s of ${candidates}) { const el = document.querySelector(s);`
    + ` if (el && !el.disabled && el.getAttribute('aria-disabled') !== 'true') { el.click(); return s; } } return null; })()`;
}

/** Source of an expression that tells whether any candidate for key is present. */
function presentScript(key) {
  if (!SELECTORS[key]) throw new Error(`Unknown selector key: ${key}`);
  return `${JSON.stringify(SELECTORS[key])}.some((s) => document.querySelector(s) !== null)`;
}

/** Source of an expression that counts the elements matching key. */
function countScript(key) {
  if (!SELECTORS[key]) throw new Error(`Unknown selector key: ${key}`);
  return `new Set(${JSON.stringify(SELECTORS[key])}.flatMap((s) => [...document.querySelectorAll(s)])).size`;
}

module.exports = {
  SELECTORS,
  readLobby,
  readPeople,
  countScript,
  readTiles,
  holdTiles,
  TILE_HOLD_MS,
  readGuestScreen,
  tileMedia,
  isSpeaking,
  inCall,
  toolbarState,
  TOOLBAR_STATES,
  initials,
  stripLayout,
  clickScript,
  presentScript,
};
