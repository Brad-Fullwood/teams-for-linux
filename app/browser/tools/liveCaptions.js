/**
 * Live captions browser tool (liveCaptions.enabled, off by default).
 *
 * Copies what the Teams captions pane shows into caption lines and sends each
 * one to the main process on the `live-captions-line` IPC channel, which
 * appends it to a JSON lines file (app/liveCaptions). It only reads the DOM:
 * the user turns captions on in the meeting (More > Captions), and this tool
 * never clicks anything. Live captions are per user and Teams does not save
 * them, so nobody else in the meeting sees a change.
 *
 * A one-second poll looks for the captions wrapper, which is cheaper than
 * observing the whole Teams DOM. While the wrapper exists, a
 * MutationObserver on it triggers a read soon after each change, and the poll
 * keeps running so a quiet caption still turns final. Parsing and the final
 * rule live in liveCaptionsCore.js.
 *
 * Not covered: captions popped out into their own window, and the older
 * streaming captions renderer (closed-captions-renderer), which tags the
 * speaker name rather than the text with closed-caption-text.
 */
const { CaptionTracker, readCaptionItems, WRAPPER_SELECTOR } = require('./liveCaptionsCore');

const LOG_PREFIX = '[LIVE_CAPTIONS]';
const POLL_MS = 1000;
const MUTATION_DELAY_MS = 150;

class LiveCaptions {
	#tracker = null;
	#wrapper = null;
	#observer = null;
	#scanTimer = null;

	init(config, ipcRenderer) {
		if (config.liveCaptions?.enabled !== true || !ipcRenderer) {
			return;
		}
		this.#tracker = new CaptionTracker({
			emit: (line) => ipcRenderer.send('live-captions-line', line),
		});
		setInterval(() => this.#poll(), POLL_MS);
		console.info(`${LOG_PREFIX} Initialized`);
	}

	#poll() {
		const wrapper = document.querySelector(WRAPPER_SELECTOR);
		if (wrapper !== this.#wrapper) {
			this.#attach(wrapper);
		}
		this.#scan();
	}

	#attach(wrapper) {
		this.#observer?.disconnect();
		this.#observer = null;
		this.#wrapper = wrapper;
		if (!wrapper) {
			console.info(`${LOG_PREFIX} Captions pane closed`);
			return;
		}
		this.#observer = new MutationObserver(() => this.#scheduleScan());
		this.#observer.observe(wrapper, { childList: true, subtree: true, characterData: true });
		console.info(`${LOG_PREFIX} Captions pane found`);
	}

	#scheduleScan() {
		if (this.#scanTimer) return;
		this.#scanTimer = setTimeout(() => {
			this.#scanTimer = null;
			this.#scan();
		}, MUTATION_DELAY_MS);
	}

	#scan() {
		try {
			const items = this.#wrapper?.isConnected ? readCaptionItems(this.#wrapper) : [];
			this.#tracker.update(items, Date.now());
		} catch (error) {
			console.error(`${LOG_PREFIX} Scan failed`, { message: error.message });
		}
	}
}

module.exports = new LiveCaptions();
