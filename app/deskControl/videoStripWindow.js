/**
 * Window-open handling for the popups the desk control browser tool opens
 * (app/browser/tools/deskControl.js): "Teams video strip" with the remote
 * participants, and "Teams guest screen" with a screen another participant
 * shares.
 *
 * The tool opens each as an about:blank popup with a frame name from this
 * file. The root window's onNewWindow denies other about:blank popups, so
 * these are recognised first. They are frameless and keep their titles, which
 * the desk window rules match (work-assistant prompter/desk_wm.py). The window
 * manager places them, so no always-on-top request and no size cap apply.
 *
 * Pure (no Electron imports) so the decision is unit-testable.
 */

const { randomUUID } = require('node:crypto');

// Random per launch, handed to the browser tool through the config, for the
// same reason as PIP_FRAME_NAME: a frame inside Teams that learnt a fixed
// name could open these windows.
const STRIP_FRAME_NAME = `teams-for-linux-desk-video-strip-${randomUUID()}`;
const SCREEN_FRAME_NAME = `teams-for-linux-desk-guest-screen-${randomUUID()}`;

const POPUPS = new Map([
  [STRIP_FRAME_NAME, { title: 'Teams video strip', width: 1920, height: 444 }],
  [SCREEN_FRAME_NAME, { title: 'Teams guest screen', width: 1920, height: 1080 }],
]);

function isDeskPopupRequest(details, config) {
  return (
    config?.deskControl?.enabled === true
    && details?.url === 'about:blank'
    && POPUPS.has(details?.frameName)
  );
}

function deskPopupResponse(details) {
  return {
    action: 'allow',
    overrideBrowserWindowOptions: {
      ...POPUPS.get(details.frameName),
      frame: false,
      autoHideMenuBar: true,
      fullscreenable: false,
      backgroundColor: '#111111',
      show: false,
    },
  };
}

/**
 * Keeps the title fixed and shows the popup without taking focus from the
 * window the user works in. Call from the opener's did-create-window event.
 * Windows that are not desk popups are left alone.
 */
function attachDeskPopup(child, details) {
  const popup = POPUPS.get(details?.frameName);
  if (!popup) return;
  child.on('page-title-updated', (event) => event.preventDefault());
  child.setTitle(popup.title);
  child.once('ready-to-show', () => child.showInactive());
  // ready-to-show does not fire for every about:blank popup.
  setTimeout(() => {
    if (!child.isDestroyed() && !child.isVisible()) child.showInactive();
  }, 500).unref?.();
}

module.exports = {
  STRIP_FRAME_NAME,
  SCREEN_FRAME_NAME,
  isDeskPopupRequest,
  deskPopupResponse,
  attachDeskPopup,
};
