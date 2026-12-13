/**
 * Desk control browser tool (deskControl.enabled, off by default).
 *
 * Once a second it reads the meeting stage (deskControlCore.readTiles) and
 * 1. sends the call snapshot {in_call, participants} to the main process on
 *    the `desk-control-snapshot` IPC channel when it changes, for the desk
 *    control socket (app/deskControl) to report, and
 * 2. keeps the "Teams video strip" window open while a call runs: a
 *    same-origin popup that mirrors each remote participant's video, or their
 *    initials when the camera is off, with the name under it.
 *
 * The strip is a window.open popup from the Teams page, as the Document
 * Picture-in-Picture tool does, because a MediaStream cannot cross into a
 * window the main process creates. Its frame name is random per launch and
 * comes in as config.deskVideoStripFrameName, so the main process can tell
 * it apart (app/deskControl/videoStripWindow.js). It reads the DOM only and
 * clicks nothing. Closing the strip by hand keeps it closed until the next call.
 */
const { readTiles, inCall, toolbarState, initials, stripLayout } = require('./deskControlCore');

const LOG_PREFIX = '[DESK_CONTROL]';
const POLL_MS = 1000;
const STRIP_TITLE = 'Teams video strip';
const STRIP_WIDTH = 1920;
const STRIP_HEIGHT = 444;
const STRIP_CSS = `
html, body { margin: 0; height: 100%; background: #111; overflow: hidden; font-family: sans-serif; }
#grid { display: grid; gap: 8px; padding: 8px; height: 100%; box-sizing: border-box; justify-content: center; align-content: center; }
.tile { position: relative; background: #2a2a2e; border-radius: 6px; overflow: hidden; outline: 3px solid transparent; }
.tile.speaking { outline-color: #5b9bd5; }
.tile video { width: 100%; height: 100%; object-fit: cover; display: block; }
.tile .initials { position: absolute; inset: 0; display: flex; align-items: center; justify-content: center; font-size: 56px; color: #ddd; }
.tile .name { position: absolute; left: 8px; bottom: 8px; padding: 2px 8px; border-radius: 4px; background: rgba(0,0,0,.6); color: #fff; font-size: 18px; max-width: calc(100% - 16px); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.tile .hand { position: absolute; right: 8px; top: 8px; font-size: 24px; }
`;

class DeskControl {
	#config = null;
	#ipc = null;
	#strip = null;
	#dismissed = false;
	#lastSnapshot = '';
	#canvasStreams = new WeakMap();

	init(config, ipcRenderer, win = globalThis) {
		if (config.deskControl?.enabled !== true || !ipcRenderer) return;
		if (!config.deskVideoStripFrameName) {
			console.warn(`${LOG_PREFIX} No video strip frame name from the main process; strip off`);
		}
		this.#config = config;
		this.#ipc = ipcRenderer;
		win.addEventListener?.('pagehide', () => this.#closeStrip());
		setInterval(() => this.tick(win), POLL_MS);
		console.info(`${LOG_PREFIX} Initialized`);
	}

	tick(win = globalThis) {
		try {
			const doc = win.document;
			const call = inCall(doc);
			const tiles = call ? readTiles(doc) : [];
			this.#report(call, call ? toolbarState(doc) : { muted: null, camera: null, sharing: null }, tiles);
			this.#syncStrip(win, call, tiles);
		} catch (error) {
			console.error(`${LOG_PREFIX} Tick failed`, { message: error.message });
		}
	}

	#report(call, toolbar, tiles) {
		const snapshot = {
			in_call: call,
			...toolbar,
			participants: tiles.map(({ name, video, speaking, hand }) => ({ name, video, speaking, hand })),
		};
		const json = JSON.stringify(snapshot);
		if (json === this.#lastSnapshot) return;
		this.#lastSnapshot = json;
		this.#ipc.send('desk-control-snapshot', snapshot);
	}

	#syncStrip(win, call, tiles) {
		if (!call) {
			this.#dismissed = false;
			this.#closeStrip();
			return;
		}
		if (!this.#strip && !this.#dismissed) this.#openStrip(win);
		if (this.#strip) this.#render(tiles);
	}

	#openStrip(win) {
		const frameName = this.#config.deskVideoStripFrameName;
		if (!frameName) return;
		const strip = win.open('about:blank', frameName, `popup,width=${STRIP_WIDTH},height=${STRIP_HEIGHT}`);
		if (!strip) {
			console.warn(`${LOG_PREFIX} Video strip window was not opened`);
			this.#dismissed = true;
			return;
		}
		const doc = strip.document;
		doc.title = STRIP_TITLE;
		const style = doc.createElement('style');
		style.textContent = STRIP_CSS;
		doc.head.appendChild(style);
		const grid = doc.createElement('div');
		grid.id = 'grid';
		doc.body.appendChild(grid);
		strip.addEventListener('pagehide', () => {
			if (this.#strip?.window === strip) {
				this.#strip = null;
				this.#dismissed = true;
			}
		});
		this.#strip = { window: strip, grid, tiles: new Map() };
		console.info(`${LOG_PREFIX} Video strip opened`);
	}

	#closeStrip() {
		const strip = this.#strip;
		this.#strip = null;
		if (strip && !strip.window.closed) {
			strip.window.close();
			console.info(`${LOG_PREFIX} Video strip closed`);
		}
	}

	#mediaStream(media) {
		if (media?.kind === 'stream') return media.stream;
		if (media?.kind === 'canvas' && typeof media.canvas.captureStream === 'function') {
			let stream = this.#canvasStreams.get(media.canvas);
			if (!stream) {
				stream = media.canvas.captureStream(15);
				this.#canvasStreams.set(media.canvas, stream);
			}
			return stream;
		}
		return null;
	}

	#render(tiles) {
		const { window: strip, grid } = this.#strip;
		const doc = strip.document;
		const width = strip.innerWidth || STRIP_WIDTH;
		const height = strip.innerHeight || STRIP_HEIGHT;
		const layout = stripLayout(tiles.length, width, height);
		grid.style.gridTemplateColumns = `repeat(${layout.cols}, ${layout.tileW}px)`;
		grid.style.gridAutoRows = `${layout.tileH}px`;

		const keep = new Set();
		tiles.forEach((tile, index) => {
			const key = `${tile.name}#${tiles.slice(0, index).filter((t) => t.name === tile.name).length}`;
			keep.add(key);
			let view = this.#strip.tiles.get(key);
			if (!view) {
				view = this.#createTile(doc);
				this.#strip.tiles.set(key, view);
			}
			grid.appendChild(view.root);
			this.#updateTile(view, tile);
		});
		for (const [key, view] of this.#strip.tiles) {
			if (!keep.has(key)) {
				view.video.srcObject = null;
				view.root.remove();
				this.#strip.tiles.delete(key);
			}
		}
	}

	#createTile(doc) {
		const root = doc.createElement('div');
		root.className = 'tile';
		const video = doc.createElement('video');
		video.autoplay = true;
		video.muted = true;
		video.playsInline = true;
		const placeholder = doc.createElement('div');
		placeholder.className = 'initials';
		const name = doc.createElement('div');
		name.className = 'name';
		const hand = doc.createElement('div');
		hand.className = 'hand';
		hand.textContent = '✋';
		root.append(video, placeholder, name, hand);
		return { root, video, placeholder, name, hand };
	}

	#updateTile(view, tile) {
		const stream = tile.video ? this.#mediaStream(tile.media) : null;
		if (view.video.srcObject !== stream) {
			view.video.srcObject = stream;
			if (stream) view.video.play?.().catch(() => {});
		}
		view.video.style.display = stream ? 'block' : 'none';
		view.placeholder.style.display = stream ? 'none' : 'flex';
		view.placeholder.textContent = initials(tile.name);
		view.name.textContent = tile.name;
		view.hand.style.display = tile.hand ? 'block' : 'none';
		view.root.classList.toggle('speaking', tile.speaking);
	}
}

module.exports = new DeskControl();
module.exports.DeskControl = DeskControl;
