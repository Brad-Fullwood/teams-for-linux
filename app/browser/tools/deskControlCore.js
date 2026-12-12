/**
 * Desk control core: the Teams DOM facts the desk control channel depends on,
 * and the pure functions that read them. No Electron access, so unit tests can
 * drive it with fake elements. Used by the browser tool (deskControl.js) and by
 * the main process (app/deskControl), which builds its click scripts from the
 * same table.
 *
 * Every selector Teams can change lives in SELECTORS. A live check that finds a
 * changed attribute fixes it here and nowhere else. Each entry is a list of
 * candidates tried in order: data-tid first, element ids and aria labels last.
 *
 * Source of the data-tid values: the Teams web bundle in the service worker
 * cache on 2026-12-11 (the calling test id enum and the stage item renderers).
 * Values marked "unverified" were not found in that bundle or were found only
 * in a module that may not be the meeting toolbar. The live test in
 * .scratch/prompter-redesign/job-teams-desk-control.md (work-assistant repo)
 * checks each one.
 */

const SELECTORS = {
  // Toolbar. The enum gives calling-*-button, the older toolbar used ids.
  micButton: ['[data-tid="calling-mic-button"]', '#microphone-button', '[data-tid="microphone-button"]'],
  cameraButton: ['[data-tid="calling-video-button"]', '#video-button', '[data-tid="video-button"]'],
  shareButton: ['[data-tid="calling-share-button"]', '#share-button', '[data-tid="share-button"]'],
  leaveButton: ['[data-tid="calling-hangup-main-button"]', '#hangup-button', '[data-tid="hangup-button"]'],
  // Share tray: the screens section is in the bundle, the clickable item inside it is unverified.
  shareScreenItem: [
    '[data-tid="share-tray-v3-screens"] button',
    '[data-tid="share-tray-v3-screens"] [role="button"]',
    '[data-tid="share-tray-v3-screens"] [role="option"]',
    '[data-tid="share-tray-v3-screens"]',
  ],
  // Unverified: stop-sharing is in the bundle, its place in the sharing bar is not.
  stopShareButton: ['[data-tid="stop-sharing"]', '[data-tid="stop-sharing-button"]', '#stop-sharing-button'],
  prejoinJoinButton: ['[data-tid="calling-prejoin-join-button"]', '#prejoin-join-button'],
  // Stage tiles.
  tileName: ['[data-tid="calling-stage-item-info-bar-participant-info"]', '[data-tid="participant-info-nametag"]'],
  stream: ['[data-tid="calling-stream"]'],
  handRaised: ['[data-tid="raise-hand-stream-outline"]'],
  speakerRing: ['[data-tid="participant-speaker-ring"]'],
  videoDisabled: ['[data-cid="stage-video-disabled"]'],
  self: ['[data-tid="calling-myself-video"]', '[data-tid="myself-video"]', '[data-tid="calling-myself-video-container"]'],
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
 * The media a tile shows, for the strip to mirror. Unverified until the live
 * test: Teams may render remote video into a <video> with a MediaStream or into
 * a <canvas>. Returns { kind: 'stream', stream } or { kind: 'canvas', canvas } or null.
 */
function tileMedia(tile) {
  const stream = first(tile, 'stream');
  if (!stream || stream.getAttribute?.('data-type') === 'screen-sharing') return null;
  const video = stream.querySelector?.('video');
  if (video?.srcObject && liveVideoTrack(video.srcObject)) return { kind: 'stream', stream: video.srcObject };
  const canvas = stream.querySelector?.('canvas');
  if (canvas) return { kind: 'canvas', canvas };
  return null;
}

/**
 * Speaking shows as a ring whose class name is hashed, so the ring's computed
 * style is read instead: a visible border, outline or shadow counts as
 * speaking. Unverified until the live test.
 */
function isSpeaking(tile, getStyle) {
  const ring = first(tile, 'speakerRing');
  if (!ring || typeof getStyle !== 'function' || first(tile, 'handRaised')) return false;
  const style = getStyle(ring) || {};
  const width = (v) => Number.parseFloat(v) || 0;
  return (style.boxShadow && style.boxShadow !== 'none')
    || (style.borderStyle && style.borderStyle !== 'none' && width(style.borderWidth) > 0)
    || (style.outlineStyle && style.outlineStyle !== 'none' && width(style.outlineWidth) > 0)
    || false;
}

/**
 * Reads the remote participants on the stage. Returns
 * [{ name, video, speaking, hand, media }] in document order. Teams draws
 * only the tiles that fit its own layout, so a large meeting lists the
 * participants on stage, not the whole roster.
 */
function readTiles(root, getStyle) {
  const tiles = [];
  const seen = new Set();
  for (const nameEl of all(root, 'tileName')) {
    const tile = tileRoot(nameEl, root);
    if (seen.has(tile) || isSelf(tile)) continue;
    seen.add(tile);
    const streamEl = first(tile, 'stream');
    if (streamEl?.getAttribute?.('data-type') === 'screen-sharing') continue;
    const name = clean(nameEl.textContent) || clean(tile.getAttribute?.('aria-label'));
    if (!name) continue;
    const media = tileMedia(tile);
    tiles.push({
      name,
      video: media !== null && !first(tile, 'videoDisabled'),
      speaking: isSpeaking(tile, getStyle),
      hand: first(tile, 'handRaised') !== null,
      media,
    });
  }
  return tiles;
}

function inCall(root) {
  return first(root, 'leaveButton') !== null;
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

module.exports = {
  SELECTORS,
  readTiles,
  tileMedia,
  isSpeaking,
  inCall,
  initials,
  stripLayout,
  clickScript,
  presentScript,
};
