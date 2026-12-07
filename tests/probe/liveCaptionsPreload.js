// Probe preload: loads the real live captions browser tool, as app/browser/preload.js does.
const { ipcRenderer } = require('electron');
const liveCaptions = require('../../app/browser/tools/liveCaptions');

liveCaptions.init({ liveCaptions: { enabled: true } }, ipcRenderer);
