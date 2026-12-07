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

// A small element tree with just what readCaptionItems touches:
// querySelectorAll / querySelector on [data-tid="..."], parentElement and
// textContent. One node per fixture id, so node identity survives between
// steps as it does in the DOM.
class FakeElement {
	constructor(tid = null, text = '') {
		this.tid = tid;
		this.textContent = text;
		this.children = [];
		this.parentElement = null;
	}
	getAttribute(name) {
		return name === 'data-tid' ? this.tid : null;
	}
	setChildren(children) {
		this.children = children;
		children.forEach((child) => { child.parentElement = this; });
	}
	querySelectorAll(selector) {
		const tid = /data-tid="([^"]+)"/.exec(selector)[1];
		const found = [];
		const walk = (el) => el.children.forEach((child) => {
			if (child.tid === tid) found.push(child);
			walk(child);
		});
		walk(this);
		return found;
	}
	querySelector(selector) {
		return this.querySelectorAll(selector)[0] || null;
	}
}

function makePane() {
	const nodes = new Map();
	const node = (key, tid) => {
		if (!nodes.has(key)) nodes.set(key, new FakeElement(tid));
		return nodes.get(key);
	};
	const wrapper = new FakeElement('closed-caption-v2-window-wrapper');
	const list = new FakeElement('closed-caption-v2-virtual-list-content');
	wrapper.setChildren([list]);
	return {
		render(rows) {
			list.setChildren(rows.map((row, i) => {
				if (row.kind === 'event') {
					const ev = node(`event${i}`, 'closed-captions-v2-event-message');
					ev.setChildren([new FakeElement(null, row.text)]);
					return ev;
				}
				const message = node(`${row.id}:message`, null);
				const body = node(`${row.id}:body`, null);
				const text = node(`${row.id}:text`, 'closed-caption-text');
				text.textContent = row.text;
				body.setChildren([text]);
				const slots = [body];
				if (row.author) {
					const author = node(`${row.id}:author`, 'author');
					author.textContent = row.author;
					if (row.authorAfter) slots.push(author); else slots.unshift(author);
				}
				message.setChildren(slots);
				return message;
			}));
			return wrapper;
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

	it('takes the author from the same message when it follows the text', () => {
		const pane = makePane().render([
			{ id: 'x', author: 'Jane Customer', authorAfter: true, text: 'first' },
			{ id: 'y', author: 'Brad Fullwood', authorAfter: true, text: 'second' },
		]);
		assert.deepStrictEqual(readCaptionItems(pane).map((i) => i.speaker), ['Jane Customer', 'Brad Fullwood']);
	});

	it('writes a second final with the same at when Teams revises a final caption', () => {
		const lines = [];
		const tracker = new CaptionTracker({ emit: (line) => lines.push(line) });
		const pane = makePane();
		const step = (t, rows) => tracker.update(readCaptionItems(pane.render(rows)), T0 + t);
		step(0, [{ id: 'a', author: 'Jane Customer', text: 'their' }]);
		step(3000, [{ id: 'a', author: 'Jane Customer', text: 'their' }]);
		step(3500, [{ id: 'a', author: 'Jane Customer', text: 'there' }]);
		step(7000, [{ id: 'a', author: 'Jane Customer', text: 'there' }]);
		const finals = lines.filter((l) => l.final);
		assert.deepStrictEqual(finals.map((l) => l.text), ['their', 'there']);
		assert.strictEqual(finals[0].at, finals[1].at);
	});

	it('collapses whitespace inside caption text', () => {
		const pane = makePane().render([{ id: 'x', author: ' Jane\n Customer ', text: 'a\n  b ' }]);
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
