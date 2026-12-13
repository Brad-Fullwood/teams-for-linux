'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');

const core = require('../../app/browser/tools/deskControlCore');

// Minimal DOM: elements with attributes, children and text. The selector
// helper handles only what SELECTORS uses: a tag, #id, [attr="value"] and
// [attr^="prefix"] compounds, and the "A B" descendant form.
function parseCompound(text) {
  const parts = [];
  const re = /\[([\w-]+)(\^?)="([^"]*)"\]|#([\w-]+)|([a-zA-Z][\w-]*)/g;
  let match;
  while ((match = re.exec(text)) !== null) {
    if (match[1]) parts.push({ attr: match[1], prefix: match[2] === '^', value: match[3] });
    else if (match[4]) parts.push({ attr: 'id', value: match[4] });
    else parts.push({ tag: match[5].toLowerCase() });
  }
  return parts;
}

function matchesCompound(el, compound) {
  return parseCompound(compound).every((part) => {
    if (part.tag) return el.tagName === part.tag;
    const value = el.getAttribute(part.attr);
    return part.prefix ? value?.startsWith(part.value) === true : value === part.value;
  });
}

function matchesSelector(el, selector) {
  // Split on spaces outside quotes.
  const steps = selector.trim().match(/(?:[^\s"]+|"[^"]*")+/g);
  if (!matchesCompound(el, steps[steps.length - 1])) return false;
  let ancestor = el.parentElement;
  for (let i = steps.length - 2; i >= 0; i -= 1) {
    while (ancestor && !matchesCompound(ancestor, steps[i])) ancestor = ancestor.parentElement;
    if (!ancestor) return false;
    ancestor = ancestor.parentElement;
  }
  return true;
}

class FakeElement {
  constructor(tagName, { attrs = {}, text = '', style = null } = {}) {
    this.tagName = tagName;
    this.attrs = attrs;
    this.ownText = text;
    this.style = style;
    this.children = [];
    this.parentElement = null;
    this.disabled = false;
    this.clicks = 0;
  }

  append(...children) {
    for (const child of children) {
      child.parentElement = this;
      this.children.push(child);
    }
    return this;
  }

  getAttribute(name) {
    return Object.hasOwn(this.attrs, name) ? this.attrs[name] : null;
  }

  matches(selector) {
    return matchesSelector(this, selector);
  }

  descendants() {
    const out = [];
    const walk = (el) => {
      for (const child of el.children) {
        out.push(child);
        walk(child);
      }
    };
    walk(this);
    return out;
  }

  querySelectorAll(selector) {
    return this.descendants().filter((el) => matchesSelector(el, selector));
  }

  querySelector(selector) {
    return this.querySelectorAll(selector)[0] ?? null;
  }

  get textContent() {
    return this.ownText + this.children.map((c) => c.textContent).join('');
  }

  click() {
    this.clicks += 1;
  }
}

const el = (tag, options) => new FakeElement(tag, options);
const tid = (value, options = {}) => el('div', { ...options, attrs: { 'data-tid': value, ...options.attrs } });

// A stage tile: a wrapper holding the name and whatever else the test adds.
function tile(name, ...extra) {
  return el('div').append(
    tid('calling-stage-item-info-bar-participant-info', { text: name }),
    ...extra,
  );
}

// A stream holding a <video>. The test sets srcObject on the video.
function liveStream() {
  return tid('calling-stream').append(el('video'));
}
function withSrcObject(streamEl, srcObject) {
  streamEl.children[0].srcObject = srcObject;
  return streamEl;
}

describe('deskControlCore stripLayout', () => {
  it('gives all zeros for no tiles', () => {
    assert.deepStrictEqual(core.stripLayout(0, 1920, 444), { rows: 0, cols: 0, tileW: 0, tileH: 0 });
  });

  it('puts one tile in one row that fits the strip', () => {
    const layout = core.stripLayout(1, 1920, 444);
    assert.strictEqual(layout.rows, 1);
    assert.strictEqual(layout.cols, 1);
    assert.ok(layout.tileH <= 444 - 16, `tileH ${layout.tileH} too tall`);
  });

  it('never uses more than two rows and keeps every tile inside the strip for eight tiles', () => {
    const gap = 8;
    const layout = core.stripLayout(8, 1920, 444, gap);
    assert.ok(layout.rows <= 2, `rows ${layout.rows}`);
    assert.ok(layout.cols * layout.tileW + gap * (layout.cols + 1) <= 1920);
    assert.ok(layout.rows * layout.tileH + gap * (layout.rows + 1) <= 444);
    assert.ok(layout.rows * layout.cols >= 8);
  });

  it('keeps tiles at about 16:9', () => {
    const layout = core.stripLayout(8, 1920, 444);
    assert.ok(Math.abs(layout.tileW / layout.tileH - 16 / 9) < 0.02, `${layout.tileW}x${layout.tileH}`);
  });
});

describe('deskControlCore initials', () => {
  it('takes the first and last word', () => {
    assert.strictEqual(core.initials('Ada Lovelace'), 'AL');
  });

  it('takes the first two letters of a single word', () => {
    assert.strictEqual(core.initials('Plato'), 'PL');
  });

  it('drops a bracketed suffix', () => {
    assert.strictEqual(core.initials('Guest (External)'), 'GU');
  });

  it('gives ? for an empty name', () => {
    assert.strictEqual(core.initials(''), '?');
  });
});

describe('deskControlCore readTiles', () => {
  it('returns only the remote names in order, skipping the self tile', () => {
    const self = tile('Brad', tid('calling-myself-video'));
    const root = el('div').append(tile('Ada Lovelace'), self, tile('Plato'));
    const names = core.readTiles(root).map((t) => t.name);
    assert.deepStrictEqual(names, ['Ada Lovelace', 'Plato']);
  });

  it('marks a tile with a raised hand', () => {
    const root = el('div').append(tile('Ada', tid('raise-hand-stream-outline')));
    assert.strictEqual(core.readTiles(root)[0].hand, true);
  });

  it('skips a tile whose stream is screen sharing', () => {
    const share = tid('calling-stream', { attrs: { 'data-type': 'screen-sharing' } });
    const root = el('div').append(tile('Ada', share), tile('Plato'));
    assert.deepStrictEqual(core.readTiles(root).map((t) => t.name), ['Plato']);
  });

  it('skips a shared screen tile that has no stream element yet', () => {
    const pending = el('div', { attrs: { 'data-stream-type': 'ScreenSharing' } }).append(tile('Ada'));
    const root = el('div').append(el('div').append(pending, tile('Ada', liveStream()), tile('Grace')));
    assert.deepStrictEqual(core.readTiles(root).map((t) => t.name), ['Ada', 'Grace']);
  });

  it('returns a guest screen with its media and the name of the person sharing', () => {
    const srcObject = { getVideoTracks: () => [{ readyState: 'live', enabled: true }] };
    const share = () => withSrcObject(tid('calling-stream', { attrs: { 'data-type': 'screen-sharing' } }).append(el('video')), srcObject);
    const root = el('div').append(tile('Ada', share()), tile('Plato'));
    assert.deepStrictEqual(core.readGuestScreen(root, false), { name: 'Ada', media: { kind: 'stream', stream: srcObject } });
    assert.strictEqual(core.readGuestScreen(root, true), null, 'the preview of your own share is not a guest screen');
    const unnamed = el('div').append(el('div').append(share()), tile('Ada'), tile('Plato'));
    assert.strictEqual(core.readGuestScreen(unnamed, false).name, '');
    assert.strictEqual(core.readGuestScreen(el('div').append(tile('Ada', liveStream())), false), null);
  });

  it('reports video and a stream when a live track is playing', () => {
    const srcObject = { getVideoTracks: () => [{ readyState: 'live', enabled: true }] };
    const root = el('div').append(tile('Ada', withSrcObject(liveStream(), srcObject)));
    const [ada] = core.readTiles(root);
    assert.strictEqual(ada.video, true);
    assert.strictEqual(ada.media.kind, 'stream');
    assert.strictEqual(ada.media.stream, srcObject);
  });

  it('reports no video and no media for a tile without a stream', () => {
    const root = el('div').append(tile('Ada'));
    const [ada] = core.readTiles(root);
    assert.strictEqual(ada.video, false);
    assert.strictEqual(ada.media, null);
  });

  it('reports no video when the tile shows the video disabled marker', () => {
    const srcObject = { getVideoTracks: () => [{ readyState: 'live', enabled: true }] };
    const root = el('div').append(
      tile('Ada', withSrcObject(liveStream(), srcObject), el('span', { attrs: { 'data-cid': 'stage-video-disabled' } })),
    );
    const [ada] = core.readTiles(root);
    assert.strictEqual(ada.video, false);
  });
});

describe('deskControlCore holdTiles', () => {
  const names = (held) => held.map((entry) => entry.tile.name);
  const t = (name, video = true) => ({ name, video });

  it('keeps the participants while Teams rebuilds the stage, then drops them', () => {
    const held = core.holdTiles([], [t('Ada'), t('Grace')], 1000);
    const empty = core.holdTiles(held, [], 2000);
    assert.deepStrictEqual(names(empty), ['Ada', 'Grace']);
    assert.deepStrictEqual(names(core.holdTiles(empty, [], 1000 + core.TILE_HOLD_MS)), []);
  });

  it('keeps a missing participant in place and uses the new reading of the others', () => {
    const held = core.holdTiles([], [t('Ada'), t('Grace')], 1000);
    const next = core.holdTiles(held, [t('Grace', false)], 2000);
    assert.deepStrictEqual(next.map((entry) => entry.tile), [t('Ada'), t('Grace', false)]);
  });

  it('tells two participants with the same name apart', () => {
    const held = core.holdTiles([], [t('Ada'), t('Ada')], 1000);
    assert.deepStrictEqual(names(core.holdTiles(held, [t('Ada')], 2000)), ['Ada', 'Ada']);
    assert.deepStrictEqual(names(core.holdTiles(held, [t('Ada')], 5000)), ['Ada']);
  });
});

describe('deskControlCore isSpeaking', () => {
  const voiceTile = (speaking) => el('div').append(
    tid('calling-stage-item-info-bar-participant-info', { text: 'Ada' }),
    tid('voice-level-stream-outline', { attrs: { 'data-is-speaking': speaking } }),
  );

  it('is true when the voice level outline says speaking', () => {
    assert.strictEqual(core.isSpeaking(voiceTile('true')), true);
  });

  it('is false when the voice level outline says not speaking', () => {
    assert.strictEqual(core.isSpeaking(voiceTile('false')), false);
  });

  it('is false when the tile has no voice level outline', () => {
    const t = el('div').append(tid('calling-stage-item-info-bar-participant-info', { text: 'Ada' }));
    assert.strictEqual(core.isSpeaking(t), false);
  });
});

describe('deskControlCore toolbarState', () => {
  const button = (id, state) => el('button', { attrs: { id, 'data-state': state } });

  it('reads muted, camera off and sharing from the toolbar data-state', () => {
    const root = el('div').append(
      button('microphone-button', 'mic-off'),
      button('video-button', 'call-video-off'),
      button('share-button', 'call-control-stop-presenting-new'),
    );
    assert.deepStrictEqual(core.toolbarState(root), { muted: true, camera: false, sharing: true });
  });

  it('reads unmuted, camera on and not sharing', () => {
    const root = el('div').append(
      button('microphone-button', 'mic-volume-renderer'),
      button('video-button', 'call-video'),
      button('share-button', 'call-control-present-new'),
    );
    assert.deepStrictEqual(core.toolbarState(root), { muted: false, camera: true, sharing: false });
  });

  it('reports null for each button that is missing', () => {
    assert.deepStrictEqual(core.toolbarState(el('div')), { muted: null, camera: null, sharing: null });
  });
});

describe('deskControlCore inCall', () => {
  it('is true when the hang up button is on the page', () => {
    const root = el('div').append(tid('hangup-main-btn'));
    assert.strictEqual(core.inCall(root), true);
  });

  it('is false when the hang up button is absent', () => {
    assert.strictEqual(core.inCall(el('div')), false);
  });
});

// People button as Teams draws it: the people count, or the lobby badge in
// its place while someone waits.
function rosterButton({ people = null, badge = null } = {}) {
  const button = el('button', { attrs: { id: 'roster-button', 'aria-expanded': 'false' } });
  if (people !== null) button.append(tid('roster-button-tile', { text: String(people) }));
  if (badge !== null) button.append(tid('roster-button-badge', { text: String(badge) }));
  return button.append(el('span', { text: 'People' }));
}

describe('deskControlCore readLobby', () => {
  it('is empty when nobody waits, even with an activity badge', () => {
    assert.deepStrictEqual(core.readLobby(el('div').append(rosterButton({ people: 3 }))), { names: [], count: 0 });
    assert.deepStrictEqual(core.readLobby(el('div').append(rosterButton({ badge: 1 }))), { names: [], count: 0 });
  });

  it('reads the popup name and the badge count with the pane closed', () => {
    const root = el('div').append(
      rosterButton({ badge: 2 }),
      tid('ufd_lobby', { text: 'Waiting in the lobby' }),
      tid('lobby-popup').append(tid('participants-in-lobby: Guest Four', { text: 'Guest Four' }), el('span', { text: '+1' })),
    );
    assert.deepStrictEqual(core.readLobby(root), { names: ['Guest Four'], count: 2 });
  });

  it('counts one waiting when only the banner shows', () => {
    const root = el('div').append(rosterButton({ people: 3 }), tid('ufd_lobby', { text: 'Waiting in the lobby' }));
    assert.deepStrictEqual(core.readLobby(root), { names: [], count: 1 });
  });

  it('reads every row of the open pane, each row once', () => {
    const row = (name) => tid(`participantsInLobby-${name}`).append(
      tid(`participantsInLobby-${name}-avatar`),
      el('button', { attrs: { 'aria-label': 'Admit participant in lobby' } }),
    );
    const root = el('div').append(
      rosterButton({ badge: 9 }),
      tid('calling-roster-wrapper').append(row('Guest Three'), row('Guest Four')),
    );
    assert.deepStrictEqual(core.readLobby(root), { names: ['Guest Three', 'Guest Four'], count: 2 });
  });
});

describe('deskControlCore readPeople', () => {
  it('reads the number on the People button', () => {
    assert.strictEqual(core.readPeople(el('div').append(rosterButton({ people: 9 }))), 9);
  });

  it('is null while the lobby badge replaces it, or with no button', () => {
    assert.strictEqual(core.readPeople(el('div').append(rosterButton({ badge: 2 }))), null);
    assert.strictEqual(core.readPeople(el('div')), null);
  });
});

// Runs a generated script against a fake global document.
function evaluate(code, doc) {
  return new Function('document', 'return ' + code)(doc);
}

describe('deskControlCore clickScript and presentScript', () => {
  it('clickScript names the mic button and clicks the first match', () => {
    const code = core.clickScript('micButton');
    assert.ok(code.includes('microphone-button'));

    const mic = el('button');
    const doc = {
      querySelector: (selector) => (selector === '#microphone-button' ? mic : null),
    };
    assert.strictEqual(evaluate(code, doc), '#microphone-button');
    assert.strictEqual(mic.clicks, 1);
  });

  it('countScript counts the matches of every candidate once', () => {
    const rows = [el('div'), el('div')];
    const doc = { querySelectorAll: (selector) => (selector.startsWith('[data-tid^="participantsInLobby-"]') ? rows : []) };
    assert.strictEqual(evaluate(core.countScript('lobbyRow'), doc), 2);
    assert.throws(() => core.countScript('nope'), /Unknown selector key/);
  });

  it('clickScript returns null and clicks nothing when no candidate exists', () => {
    const doc = { querySelector: () => null };
    assert.strictEqual(evaluate(core.clickScript('micButton'), doc), null);
  });

  it('clickScript skips a disabled button', () => {
    const disabled = el('button');
    disabled.disabled = true;
    const doc = { querySelector: () => disabled };
    assert.strictEqual(evaluate(core.clickScript('micButton'), doc), null);
    assert.strictEqual(disabled.clicks, 0);
  });

  it('clickScript throws for an unknown key', () => {
    assert.throws(() => core.clickScript('nope'), /Unknown selector key/);
  });

  it('presentScript is true when the leave button is on the page', () => {
    const code = core.presentScript('leaveButton');
    const doc = { querySelector: (s) => (s === '[data-tid="hangup-main-btn"]' ? el('button') : null) };
    assert.strictEqual(evaluate(code, doc), true);
  });

  it('presentScript is false when no candidate is on the page', () => {
    const code = core.presentScript('leaveButton');
    assert.strictEqual(evaluate(code, { querySelector: () => null }), false);
  });

  it('presentScript throws for an unknown key', () => {
    assert.throws(() => core.presentScript('nope'), /Unknown selector key/);
  });
});
