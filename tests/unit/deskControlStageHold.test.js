'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');

const { createGate, createHold, DELAY_MS } = require('../../app/screenSharing/stageHold');

// A frame that records whether it was closed.
function frame(timestamp) {
  return {
    timestamp,
    closed: false,
    close() {
      this.closed = true;
    },
    clone() {
      return frame(timestamp);
    },
  };
}

// Timers that run when the test says so.
function clock() {
  const waiting = [];
  return {
    setTimer: (fn, ms) => waiting.push({ fn, ms }),
    run() {
      for (const { fn } of waiting.splice(0)) fn();
    },
    waiting,
  };
}

describe('stage hold gate', () => {
  it('passes a frame after the delay', () => {
    const timers = clock();
    const out = [];
    const gate = createGate({ emit: (f) => out.push(f), setTimer: timers.setTimer });
    const first = frame(1);
    gate.push(first);
    assert.deepStrictEqual(out, []);
    assert.strictEqual(timers.waiting[0].ms, DELAY_MS);
    timers.run();
    assert.deepStrictEqual(out, [first]);
    assert.strictEqual(first.closed, false);
  });

  it('drops the frames still waiting when the hold starts', () => {
    const timers = clock();
    const out = [];
    const gate = createGate({ emit: (f) => out.push(f), setTimer: timers.setTimer });
    const leaked = frame(1);
    gate.push(leaked);
    assert.strictEqual(gate.set(true), true);
    timers.run();
    assert.deepStrictEqual(out, []);
    assert.strictEqual(leaked.closed, true);
  });

  it('closes frames that arrive during the hold and sets no timer for them', () => {
    const timers = clock();
    const out = [];
    const gate = createGate({ emit: (f) => out.push(f), setTimer: timers.setTimer });
    gate.set(true);
    const hidden = frame(2);
    gate.push(hidden);
    assert.strictEqual(hidden.closed, true);
    assert.strictEqual(timers.waiting.length, 0);
  });

  it('passes new frames after the release, and none from before it', () => {
    const timers = clock();
    const out = [];
    const gate = createGate({ emit: (f) => out.push(f), setTimer: timers.setTimer });
    const before = frame(1);
    gate.push(before);
    gate.set(true);
    gate.set(false);
    const after = frame(3);
    gate.push(after);
    timers.run();
    assert.deepStrictEqual(out, [after]);
    assert.strictEqual(before.closed, true);
  });

  it('keeps waiting frames when hold on is sent twice', () => {
    const timers = clock();
    const out = [];
    const gate = createGate({ emit: (f) => out.push(f), setTimer: timers.setTimer });
    gate.set(false);
    const kept = frame(1);
    gate.push(kept);
    gate.set(false);
    timers.run();
    assert.deepStrictEqual(out, [kept]);
  });
});

// Fakes for the insertable stream classes: the test feeds frames to the
// processor and reads what reaches the generator.
function fakeBrowser() {
  const written = [];
  const feed = [];
  let wake = null;
  const source = {
    stopped: false,
    label: 'screen:DP-1',
    contentHint: '',
    stop() {
      this.stopped = true;
    },
    getSettings: () => ({ width: 2400, height: 1350, displaySurface: 'monitor' }),
    getConstraints: () => ({}),
    applyConstraints: async () => {},
  };
  class MediaStreamTrackProcessor {
    constructor() {
      this.readable = {
        getReader: () => ({
          read: () =>
            new Promise((resolve) => {
              const next = () => {
                const item = feed.shift();
                resolve(item === null ? { done: true } : { value: item, done: false });
              };
              if (feed.length) next();
              else wake = next;
            }),
          cancel: async () => {},
        }),
      };
    }
  }
  class MediaStreamTrackGenerator {
    constructor() {
      this.kind = 'video';
      this.stopped = false;
      this.events = [];
      this.writable = {
        getWriter: () => ({
          write: async (f) => {
            written.push(f);
          },
          close: async () => {},
        }),
      };
    }
    stop() {
      this.stopped = true;
    }
    dispatchEvent(event) {
      this.events.push(event.type);
    }
  }
  class MediaStream {
    constructor(tracks) {
      this.tracks = tracks;
    }
    getVideoTracks() {
      return this.tracks.filter((t) => t.kind === 'video');
    }
    getAudioTracks() {
      return [];
    }
  }
  class VideoFrame {
    constructor(from, init) {
      Object.assign(this, frame(init.timestamp));
      this.from = from;
    }
  }
  const captured = { getVideoTracks: () => [source], getAudioTracks: () => [] };
  const push = (item) => {
    feed.push(item);
    if (wake) {
      const run = wake;
      wake = null;
      run();
    }
  };
  return { deps: { MediaStreamTrackProcessor, MediaStreamTrackGenerator, MediaStream, VideoFrame }, captured, source, written, push };
}

const settle = (ms = DELAY_MS + 100) => new Promise((resolve) => setTimeout(resolve, ms));

describe('stage hold wrap', () => {
  it('returns the capture itself when the browser has no insertable streams', () => {
    const { captured } = fakeBrowser();
    const hold = createHold({});
    assert.strictEqual(hold.wrap(captured), captured);
    assert.deepStrictEqual(hold.status(), { held: false, gated: false });
  });

  it('gives Teams a gated track that carries the capture settings', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const stream = hold.wrap(browser.captured);
    const [track] = stream.getVideoTracks();
    assert.notStrictEqual(stream, browser.captured);
    assert.strictEqual(track.getSettings().displaySurface, 'monitor');
    assert.strictEqual(track.label, 'screen:DP-1');
    assert.strictEqual(track.contentHint, 'detail');
    assert.deepStrictEqual(hold.status(), { held: false, gated: true });
    track.stop();
    await settle(20);
  });

  it('holds the call on the last frame and lets new frames through after the release', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    browser.push(frame(1000));
    await settle();
    assert.deepStrictEqual(browser.written.map((f) => f.timestamp), [1000]);

    const leaked = frame(2000);
    browser.push(leaked);
    await settle(20);
    assert.deepStrictEqual(hold.set(true), { held: true, gated: true });
    const hidden = frame(3000);
    browser.push(hidden);
    await settle();
    assert.deepStrictEqual(browser.written.map((f) => f.timestamp), [1000]);
    assert.ok(leaked.closed && hidden.closed);

    hold.set(false);
    browser.push(frame(4000));
    await settle();
    assert.deepStrictEqual(browser.written.map((f) => f.timestamp), [1000, 4000]);
    track.stop();
  });

  it('starts held when the hold was set before the share began', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    hold.set(true);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    browser.push(frame(1000));
    await settle();
    assert.deepStrictEqual(browser.written, []);
    track.stop();
  });

  it('stops the real capture when Teams stops the track', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    track.stop();
    assert.strictEqual(browser.source.stopped, true);
    assert.strictEqual(track.stopped, true);
    assert.deepStrictEqual(hold.status(), { held: false, gated: false });
  });

  it('ends the track Teams holds when the capture ends by itself', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    browser.push(null);
    await settle(20);
    assert.strictEqual(track.stopped, true);
    assert.deepStrictEqual(track.events, ['ended']);
    assert.strictEqual(hold.status().gated, false);
  });
});
