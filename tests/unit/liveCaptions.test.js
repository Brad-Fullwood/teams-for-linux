'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');

const { CaptionTracker, readCaptionItems } = require('../../app/browser/tools/liveCaptionsCore');
const { LiveCaptionsWriter } = require('../../app/liveCaptions');
const { allowedChannels } = require('../../app/security/ipcValidator');
const fixture = require('../fixtures/live-captions-sequence.json');

const T0 = Date.parse('2026-12-07T13:30:00.000Z');

// Minimal stand-ins for the elements readCaptionItems touches. One object per
// fixture id, so node identity survives between steps as it does in the DOM.
function fakeElement(tid, text) {
	return { textContent: text, getAttribute: (name) => (name === 'data-tid' ? tid : null) };
}

function makePane() {
	const nodes = new Map();
	const node = (key, tid) => {
		if (!nodes.has(key)) nodes.set(key, fakeElement(tid, ''));
		return nodes.get(key);
	};
	return {
		render(rows) {
			const matched = [];
			for (const row of rows) {
				// Event rows hold neither an author nor a closed-caption-text node.
				if (row.kind === 'event') continue;
				if (row.author) {
					const author = node(`${row.id}:author`, 'author');
					author.textContent = row.author;
					matched.push(author);
				}
				const text = node(`${row.id}:text`, 'closed-caption-text');
				text.textContent = row.text;
				matched.push(text);
			}
			return { querySelectorAll: () => matched };
		},
	};
}

function replay(steps) {
	const lines = [];
	const tracker = new CaptionTracker({ emit: (line) => lines.push(line) });
	const pane = makePane();
	for (const step of steps) {
		tracker.update(readCaptionItems(pane.render(step.rows)), T0 + step.t);
	}
	return lines;
}

describe('live captions core', () => {
	it('turns the recorded pane sequence into the expected lines', () => {
		const expected = fixture.expected.map(({ t, ...rest }) => ({
			at: new Date(T0 + t).toISOString(),
			...rest,
		}));
		assert.deepStrictEqual(replay(fixture.steps), expected);
	});

	it('emits each final line once, even when the virtual list mounts it again', () => {
		const finals = replay(fixture.steps).filter((line) => line.final).map((line) => line.text);
		assert.strictEqual(new Set(finals).size, finals.length);
	});

	it('carries the speaker forward when Teams leaves the author out', () => {
		const line = replay(fixture.steps).find((l) => l.text === 'Today we cover purchase orders.');
		assert.strictEqual(line.speaker, 'Brad Fullwood');
	});

	it('collapses whitespace inside caption text', () => {
		const pane = { querySelectorAll: () => [fakeElement('author', ' Jane\n Customer '), fakeElement('closed-caption-text', 'a\n  b ')] };
		assert.deepStrictEqual(
			readCaptionItems(pane).map(({ speaker, text }) => ({ speaker, text })),
			[{ speaker: 'Jane Customer', text: 'a b' }],
		);
	});
});

describe('live captions writer', () => {
	it('writes JSON lines to a private file and rejects malformed lines', () => {
		const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'live-captions-'));
		const writer = new LiveCaptionsWriter({ liveCaptions: { enabled: true } }, { XDG_RUNTIME_DIR: dir });
		const handlers = {};
		writer.initialize({ on: (channel, fn) => { handlers[channel] = fn; } });

		const good = { at: new Date(T0).toISOString(), speaker: 'Jane Customer', text: 'Can we look at returns?', final: true };
		handlers['live-captions-line']({}, good);
		handlers['live-captions-line']({}, { ...good, final: 'yes' });
		handlers['live-captions-line']({}, { ...good, at: 'not a date' });
		handlers['live-captions-line']({}, { ...good, text: '   ' });
		handlers['live-captions-line']({}, null);
		writer.close();

		assert.strictEqual(writer.filePath, path.join(dir, 'teams-for-linux', 'live-captions.jsonl'));
		const lines = fs.readFileSync(writer.filePath, 'utf8').trim().split('\n').map((l) => JSON.parse(l));
		assert.deepStrictEqual(lines, [good]);
		assert.strictEqual(fs.statSync(writer.filePath).mode & 0o777, 0o600);
		assert.strictEqual(fs.statSync(path.dirname(writer.filePath)).mode & 0o777, 0o700);
		fs.rmSync(dir, { recursive: true, force: true });
	});

	it('uses outputPath when it is set', () => {
		assert.strictEqual(LiveCaptionsWriter.resolvePath({ liveCaptions: { outputPath: '/x/y.jsonl' } }, {}), '/x/y.jsonl');
	});

	it('allows the IPC channel', () => {
		assert.ok(allowedChannels.has('live-captions-line'));
	});
});

describe('live captions config', () => {
	it('is off by default', () => {
		const options = require('../../app/config/options');
		assert.deepStrictEqual(options.liveCaptions.default, { enabled: false, outputPath: '' });
	});
});
