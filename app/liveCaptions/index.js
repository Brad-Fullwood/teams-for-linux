const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const LOG_PREFIX = '[LIVE_CAPTIONS]';
const MAX_TEXT = 4000;
const MAX_SPEAKER = 200;

/**
 * Appends caption lines from the meeting window (app/browser/tools/liveCaptions.js)
 * to a JSON lines file, one object per line: {at, speaker, text, final}.
 * Only runs with liveCaptions.enabled. The file and its folder are private
 * to the user (0600 and 0700). Caption text and names stay out of the logs.
 */
class LiveCaptionsWriter {
	#filePath;
	#fd = null;
	#written = 0;

	constructor(config, env = process.env) {
		this.#filePath = LiveCaptionsWriter.resolvePath(config, env);
	}

	static resolvePath(config, env = process.env) {
		const configured = config.liveCaptions?.outputPath;
		if (configured) return configured;
		const base = env.XDG_RUNTIME_DIR || os.tmpdir();
		return path.join(base, 'teams-for-linux', 'live-captions.jsonl');
	}

	get filePath() {
		return this.#filePath;
	}

	initialize(ipcMain) {
		fs.mkdirSync(path.dirname(this.#filePath), { recursive: true, mode: 0o700 });
		this.#fd = fs.openSync(this.#filePath, 'a', 0o600);
		// Caption line from the meeting window's captions pane (fire-and-forget)
		ipcMain.on('live-captions-line', (_event, line) => this.write(line));
		console.info(`${LOG_PREFIX} Writing captions`, { file: path.basename(this.#filePath) });
	}

	/** Validates one line and appends it. Returns false when the line is rejected. */
	write(line) {
		const clean = LiveCaptionsWriter.sanitise(line);
		if (!clean || this.#fd === null) return false;
		fs.writeSync(this.#fd, JSON.stringify(clean) + '\n');
		this.#written++;
		return true;
	}

	static sanitise(line) {
		if (!line || typeof line !== 'object') return null;
		const { at, speaker, text, final } = line;
		if (typeof at !== 'string' || Number.isNaN(Date.parse(at))) return null;
		if (typeof speaker !== 'string' || typeof text !== 'string' || typeof final !== 'boolean') return null;
		if (!text.trim()) return null;
		return {
			at,
			speaker: speaker.slice(0, MAX_SPEAKER),
			text: text.slice(0, MAX_TEXT),
			final,
		};
	}

	close() {
		if (this.#fd === null) return;
		fs.closeSync(this.#fd);
		this.#fd = null;
		console.info(`${LOG_PREFIX} Closed`, { lines: this.#written });
	}
}

module.exports = { LiveCaptionsWriter };
