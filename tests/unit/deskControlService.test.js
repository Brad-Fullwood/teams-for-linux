'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { EventEmitter } = require('node:events');

const { DeskControlService } = require('../../app/deskControl/index');
const popups = require('../../app/deskControl/videoStripWindow');

const TIMEOUTS = { toggle: 200, tray: 200, shareStart: 200, shareStop: 200, leave: 200, signedIn: 200, prejoin: 200, joined: 200 };
const MEETING_URL = 'https://teams.microsoft.com/l/meetup-join/abc';

function makeConfig(extra = {}) {
  return {
    meetupJoinRegEx: '^https://teams\\.microsoft\\.com/l/meetup-join/',
    ...extra,
  };
}

// Builds a service over a mutable `current` state. `page` decides what
// executeJavaScript does with each script; it gets the code and returns the
// result, and it may change `current`. Every script is recorded in `scripts`.
function makeService({ config = makeConfig(), page = () => null, graphApiClient = null, current = {} } = {}) {
  const state = {
    inCall: false,
    microphoneControlState: null,
    cameraEnabled: false,
    screenSharing: false,
    ...current,
  };
  const scripts = [];
  const contents = {
    isDestroyed: () => false,
    getURL: () => 'https://teams.microsoft.com/v2/',
    executeJavaScript: async (code) => {
      scripts.push(code);
      return page(code, state);
    },
  };
  const ipcMain = new EventEmitter();
  const service = new DeskControlService(config, {
    getWebContents: () => contents,
    stateService: { getState: () => state },
    graphApiClient,
    ipcMain,
    timeouts: TIMEOUTS,
    pollMs: 10,
  });
  return { service, state, scripts, contents, ipcMain };
}

// A page where the toolbar buttons exist: a click on the mic, camera, share,
// or hang up button flips the matching state field.
function toolbarPage(code, state) {
  if (code.includes('microphone-button')) {
    state.microphoneControlState = state.microphoneControlState === 'muted' ? 'unmuted' : 'muted';
    return '#microphone-button';
  }
  if (code.includes('hangup-main-btn')) {
    state.inCall = false;
    return '[data-tid="hangup-main-btn"]';
  }
  return null;
}

describe('DeskControlService state', () => {
  it('reports nothing in a call when no call is open', () => {
    const { service } = makeService();
    assert.deepStrictEqual(service.state(), {
      in_call: false,
      muted: null,
      camera: false,
      sharing: false,
      guest_screen: null,
      participants: [],
    });
  });

  it('reports mute and camera from the state service during a call', () => {
    const { service } = makeService({
      current: { inCall: true, microphoneControlState: 'muted', cameraEnabled: true, screenSharing: false },
    });
    const state = service.state();
    assert.strictEqual(state.in_call, true);
    assert.strictEqual(state.muted, true);
    assert.strictEqual(state.camera, true);
  });
});

describe('DeskControlService mute and camera', () => {
  it('rejects a value that is not on or off', async () => {
    const { service } = makeService({ current: { inCall: true, microphoneControlState: 'unmuted' } });
    const reply = await service.handle('mute', 'maybe');
    assert.strictEqual(reply.ok, false);
    assert.strictEqual(reply.error, 'argument must be on or off');
  });

  it('refuses when not in a call', async () => {
    const { service } = makeService();
    const reply = await service.handle('mute', 'on');
    assert.deepStrictEqual(reply, { ok: false, error: 'not in a call' });
  });

  it('does nothing when already in the wanted state', async () => {
    const { service, scripts } = makeService({ current: { inCall: true, microphoneControlState: 'muted' } });
    const reply = await service.handle('mute', 'on');
    assert.strictEqual(reply.ok, true);
    assert.strictEqual(reply.changed, false);
    assert.strictEqual(reply.muted, true);
    assert.strictEqual(scripts.length, 0);
  });

  it('clicks the mic button and reports the new state', async () => {
    const { service, scripts } = makeService({
      current: { inCall: true, microphoneControlState: 'unmuted' },
      page: toolbarPage,
    });
    const reply = await service.handle('mute', 'on');
    assert.deepStrictEqual(reply, { ok: true, changed: true, muted: true });
    assert.ok(scripts.some((code) => code.includes('microphone-button')));
  });

  it('reports the button as not found when the click script finds nothing', async () => {
    const { service } = makeService({
      current: { inCall: true, microphoneControlState: 'unmuted' },
      page: () => null,
    });
    const reply = await service.handle('mute', 'on');
    assert.strictEqual(reply.ok, false);
    assert.match(reply.error, /not found/);
  });
});

describe('DeskControlService leave', () => {
  it('clicks hang up and reports the call ended', async () => {
    const { service } = makeService({ current: { inCall: true }, page: toolbarPage });
    const reply = await service.handle('leave');
    assert.deepStrictEqual(reply, { ok: true, changed: true, in_call: false });
  });
});

describe('DeskControlService dispatch', () => {
  it('rejects an unknown command', async () => {
    const { service } = makeService();
    const reply = await service.handle('frobnicate');
    assert.deepStrictEqual(reply, { ok: false, error: 'unknown command: frobnicate' });
  });
});

describe('DeskControlService resolveJoinUrl', () => {
  it('returns a Teams meeting URL as it is', async () => {
    const { service } = makeService();
    assert.strictEqual(await service.resolveJoinUrl(MEETING_URL), MEETING_URL);
  });

  it('rejects an https URL that is not a Teams meeting', async () => {
    const { service } = makeService();
    await assert.rejects(service.resolveJoinUrl('https://evil.example/x'), /not a Teams meeting URL/);
  });

  it('looks up a calendar event id and returns its join URL', async () => {
    const paths = [];
    const graphApiClient = {
      makeRequest: async (requestPath) => {
        paths.push(requestPath);
        return {
          success: true,
          data: { onlineMeeting: { joinUrl: 'https://teams.microsoft.com/l/meetup-join/xyz' } },
        };
      },
    };
    const { service } = makeService({ graphApiClient });
    const url = await service.resolveJoinUrl('EVENTID');
    assert.strictEqual(url, 'https://teams.microsoft.com/l/meetup-join/xyz');
    assert.strictEqual(paths.length, 1);
    assert.ok(paths[0].startsWith('/me/events/EVENTID'), paths[0]);
  });

  it('rejects an event that has no online meeting', async () => {
    const graphApiClient = { makeRequest: async () => ({ success: true, data: {} }) };
    const { service } = makeService({ graphApiClient });
    await assert.rejects(service.resolveJoinUrl('EVENTID'), /no Teams meeting/);
  });
});

describe('DeskControlService join', () => {
  it('navigates to the meeting, presses Join now and reports the call', async () => {
    const page = (code, state) => {
      if (code.includes('location.assign')) {
        const target = JSON.parse(code.match(/assign\((.*)\);$/)[1]);
        state.assignedTo = target;
        return undefined;
      }
      if (code.includes('.some(')) return true;
      if (code.includes('prejoin-join-button')) {
        state.inCall = true;
        return '[data-tid="prejoin-join-button"]';
      }
      return null;
    };
    const { service, state } = makeService({ page });
    const reply = await service.handle('join', MEETING_URL);
    assert.deepStrictEqual(reply, { ok: true, changed: true, in_call: true });
    assert.ok(state.assignedTo.startsWith('https://teams.microsoft.com/l/meetup-join/'), state.assignedTo);
  });

  it('does not open the link before the signed-in app has loaded', async () => {
    let opened = false;
    const page = (code) => {
      if (code.includes('location.assign')) opened = true;
      return false;
    };
    const { service } = makeService({ page });
    const reply = await service.handle('join', MEETING_URL);
    assert.deepStrictEqual(reply, { ok: false, error: 'Teams is still loading or is signed out' });
    assert.strictEqual(opened, false);
  });
});

describe('DeskControlService command order', () => {
  it('answers state while another command is still waiting', async () => {
    const { service } = makeService({ page: () => false });
    let joinDone = false;
    const join = service.handle('join', MEETING_URL).then(() => {
      joinDone = true;
    });
    const reply = await service.handle('state');
    assert.strictEqual(reply.ok, true);
    assert.strictEqual(joinDone, false);
    await join;
  });

  it('runs two commands started together one after the other', async () => {
    const order = [];
    const page = (code, state) => {
      if (code.includes('microphone-button')) {
        order.push('mic');
        state.microphoneControlState = 'muted';
        return '#microphone-button';
      }
      if (code.includes('video-button')) {
        order.push('video');
        state.cameraEnabled = true;
        return '#video-button';
      }
      return null;
    };
    const { service } = makeService({
      current: { inCall: true, microphoneControlState: 'unmuted', cameraEnabled: false },
      page,
    });
    const [mute, camera] = await Promise.all([
      service.handle('mute', 'on'),
      service.handle('camera', 'on'),
    ]);
    assert.strictEqual(mute.ok, true);
    assert.strictEqual(camera.ok, true);
    assert.deepStrictEqual(order, ['mic', 'video']);
  });
});

describe('DeskControlService share off', () => {
  it('clicks the share button to stop a running share', async () => {
    const { service, scripts } = makeService({
      current: { inCall: true, screenSharing: true },
      page: (code, state) => {
        if (code.includes('share-button')) {
          state.screenSharing = false;
          return '#share-button';
        }
        return null;
      },
    });
    const reply = await service.handle('share', 'off');
    assert.deepStrictEqual(reply, { ok: true, changed: true, sharing: false });
    assert.ok(!scripts.some((code) => code.includes('stop-sharing')));
  });
});

describe('DeskControlService start', () => {
  it('stores the snapshot from the page without extra keys and answers state', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'desk-svc-'));
    const socketPath = path.join(dir, 'control.sock');
    const config = makeConfig({ deskControl: { socketPath } });
    const { service, contents, ipcMain } = makeService({ config });
    try {
      await service.start();
      ipcMain.emit(
        'desk-control-snapshot',
        { sender: contents },
        {
          in_call: true,
          participants: [{ name: 'Ada', video: true, speaking: false, hand: true, extra: 1 }],
        },
      );
      const state = service.state();
      assert.strictEqual(state.in_call, true);
      assert.strictEqual(state.guest_screen, null);
      assert.deepStrictEqual(state.participants, [{ name: 'Ada', video: true, speaking: false, hand: true }]);
    } finally {
      await service.stop();
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });

  it('prefers the toolbar state in the snapshot over the state service', async () => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'desk-svc-'));
    const socketPath = path.join(dir, 'control.sock');
    const config = makeConfig({ deskControl: { socketPath } });
    const { service, contents, ipcMain } = makeService({
      config,
      current: { inCall: true, microphoneControlState: 'unmuted', cameraEnabled: true, screenSharing: true },
    });
    try {
      await service.start();
      ipcMain.emit('desk-control-snapshot', { sender: contents }, {
        in_call: true, muted: true, camera: false, sharing: false, participants: [],
      });
      let state = service.state();
      assert.deepStrictEqual([state.muted, state.camera, state.sharing], [true, false, false]);
      ipcMain.emit('desk-control-snapshot', { sender: contents }, {
        in_call: true, muted: 'yes', camera: null, participants: [],
      });
      state = service.state();
      assert.deepStrictEqual([state.muted, state.camera, state.sharing], [false, true, true]);
    } finally {
      await service.stop();
      fs.rmSync(dir, { recursive: true, force: true });
    }
  });
});

describe('desk control popup windows', () => {
  const config = { deskControl: { enabled: true } };
  const titles = [[popups.STRIP_FRAME_NAME, 'Teams video strip'], [popups.SCREEN_FRAME_NAME, 'Teams guest screen']];

  for (const [frameName, title] of titles) {
    const details = { url: 'about:blank', frameName };

    it(`recognises "${title}" only when desk control is enabled`, () => {
      assert.strictEqual(popups.isDeskPopupRequest(details, config), true);
      assert.strictEqual(popups.isDeskPopupRequest(details, { deskControl: { enabled: false } }), false);
      assert.strictEqual(popups.isDeskPopupRequest({ ...details, url: 'https://x' }, config), false);
      assert.strictEqual(popups.isDeskPopupRequest({ ...details, frameName: 'other' }, config), false);
    });

    it(`opens "${title}" frameless and unfocused`, () => {
      const options = popups.deskPopupResponse(details).overrideBrowserWindowOptions;
      assert.deepStrictEqual([options.frame, options.show, options.title], [false, false, title]);
    });
  }
});
