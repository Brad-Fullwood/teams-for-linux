/**
 * Window-open handling for the "Teams video strip" popup that the desk control
 * browser tool opens (app/browser/tools/deskControl.js).
 *
 * The tool opens an about:blank popup named STRIP_FRAME_NAME. The root
 * window's onNewWindow denies other about:blank popups, so this one is
 * recognised first. The strip is frameless and keeps the title
 * "Teams video strip", which the desk window rules match
 * (work-assistant prompter/desk_wm.py). The window manager places it, so no
 * always-on-top request and no size cap apply.
 *
 * Pure (no Electron imports) so the decision is unit-testable.
 */

const { randomUUID } = require('node:crypto');

// Random per launch, handed to the browser tool through the config, for the
// same reason as PIP_FRAME_NAME: a frame inside Teams that learnt a fixed
// name could open this window.
const STRIP_FRAME_NAME = `teams-for-linux-desk-video-strip-${randomUUID()}`;
const STRIP_TITLE = 'Teams video strip';
const STRIP_WIDTH = 1920;
const STRIP_HEIGHT = 444;

function isVideoStripRequest(details, config) {
  return (
    config?.deskControl?.enabled === true
    && details?.url === 'about:blank'
    && details?.frameName === STRIP_FRAME_NAME
  );
}

function videoStripResponse() {
  return {
    action: 'allow',
    overrideBrowserWindowOptions: {
      title: STRIP_TITLE,
      frame: false,
      width: STRIP_WIDTH,
      height: STRIP_HEIGHT,
      autoHideMenuBar: true,
      fullscreenable: false,
      backgroundColor: '#111111',
      show: false,
    },
  };
}

/**
 * Keeps the title fixed and shows the strip without taking focus from the
 * window the user works in. Call from the opener's did-create-window event.
 */
function attachVideoStripWindow(child) {
  child.on('page-title-updated', (event) => event.preventDefault());
  child.setTitle(STRIP_TITLE);
  child.once('ready-to-show', () => child.showInactive());
  // ready-to-show does not fire for every about:blank popup.
  setTimeout(() => {
    if (!child.isDestroyed() && !child.isVisible()) child.showInactive();
  }, 500).unref?.();
}

module.exports = {
  STRIP_FRAME_NAME,
  STRIP_TITLE,
  STRIP_WIDTH,
  STRIP_HEIGHT,
  isVideoStripRequest,
  videoStripResponse,
  attachVideoStripWindow,
};
