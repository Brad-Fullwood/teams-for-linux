'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');

const { createGate, createHold, DELAY_MS, REPEAT_MS } = require('../../app/screenSharing/stageHold');

// A frame that records whether it was closed.
function frame(timestamp) {
  return {
    timestamp,
    closed: false,
    format: 'I420',
    visibleRect: { width: 4, height: 2 },
    allocationSize: () => 12,
    copyTo: async (pixels) => {
      pixels.fill(timestamp % 251);
      return [{ offset: 0, stride: 4 }];
    },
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

// The frames of the capture itself, without the gate's repeats.
const passed = (browser) => browser.written.filter((f) => !f.from).map((f) => f.timestamp);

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
    assert.deepStrictEqual(passed(browser), [1000]);

    const leaked = frame(2000);
    browser.push(leaked);
    await settle(20);
    assert.deepStrictEqual(hold.set(true), { held: true, gated: true });
    const hidden = frame(3000);
    browser.push(hidden);
    await settle();
    assert.deepStrictEqual(passed(browser), [1000]);
    assert.ok(leaked.closed && hidden.closed);

    hold.set(false);
    // Microseconds, as Chromium counts: 4 s in, later than every repeat of the hold.
    browser.push(frame(4000000));
    await settle();
    assert.deepStrictEqual(passed(browser), [1000, 4000000]);
    track.stop();
  });

  it('repeats the last picture during the hold, built from its pixels, so a guest who joins gets a key frame', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    browser.push(frame(1000));
    await settle();
    hold.set(true);
    const before = browser.written.length;
    await settle(REPEAT_MS * 4 + 100);
    const repeats = browser.written.slice(before);
    assert.ok(repeats.length >= 2, `${repeats.length} repeats in ${REPEAT_MS * 4} ms`);
    for (const repeat of repeats) {
      // Chromium drops a copy of a captured VideoFrame, only pixels get through.
      assert.ok(repeat.from instanceof Uint8Array);
      assert.ok(repeat.from.every((value) => value === 1000 % 251));
      assert.strictEqual(repeat.closed, true);
    }
    const stamps = browser.written.map((f) => f.timestamp);
    assert.ok(stamps.every((at, i) => i === 0 || at > stamps[i - 1]), stamps.join());
    track.stop();
  });

  it('keeps timestamps rising when a captured frame is older than the last repeat', async () => {
    const browser = fakeBrowser();
    const hold = createHold(browser.deps);
    const [track] = hold.wrap(browser.captured).getVideoTracks();
    browser.push(frame(5000));
    browser.push(frame(4000));
    await settle();
    assert.deepStrictEqual(browser.written.slice(0, 2).map((f) => f.timestamp), [5000, 5001]);
    assert.ok(browser.written[1].from.every((value) => value === 4000 % 251));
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
