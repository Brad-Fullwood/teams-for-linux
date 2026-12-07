/**
 * Renderer probe for the live captions tool. Not part of the unit suite
 * (unit tests have no DOM). It starts its own hidden Electron window with a
 * temporary profile, so it does not touch a running Teams:
 *
 *   node_modules/.bin/electron tests/probe/liveCaptions.probe.js
 *
 * The page plays tests/fixtures/live-captions-sequence.json as DOM changes in
 * the v2 captions markup (author and closed-caption-text inside the window
 * wrapper, text nodes rewritten in place, an event row, a remounted node).
 * The real preload tool observes it and the real main-process writer appends
 * to a JSON lines file. Exit code 0 when the final lines match the fixture.
 */
const { app, BrowserWindow, ipcMain } = require('electron');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { LiveCaptionsWriter } = require('../../app/liveCaptions');
const fixture = require('../fixtures/live-captions-sequence.json');

const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'live-captions-probe-'));
app.setPath('userData', path.join(tmp, 'profile'));

// Runs in the page. Builds the captions pane 1.5 s after load so the tool has
// to find it by polling, then applies each fixture step at its time.
function pageScript(steps) {
	const START = 1500;
	const rows = new Map();
	let wrapper;
	let list;

	function rowFor(row) {
		if (rows.has(row.id)) return rows.get(row.id);
		const el = document.createElement('div');
		el.className = 'fui-ChatMessage';
		el.innerHTML = '<div class="author-slot"></div><div class="body"><span data-tid="closed-caption-text"></span></div>';
		const parts = { el, authorSlot: el.firstChild, text: el.querySelector('[data-tid="closed-caption-text"]') };
		parts.text.appendChild(document.createTextNode(''));
		rows.set(row.id, parts);
		return parts;
	}

	function render(stepRows) {
		const wanted = [];
		for (const row of stepRows) {
			if (row.kind === 'event') {
				const ev = document.getElementById('event') || document.createElement('div');
				ev.id = 'event';
				ev.setAttribute('data-tid', 'closed-captions-v2-event-message');
				ev.textContent = row.text;
				wanted.push(ev);
				continue;
			}
			const parts = rowFor(row);
			const author = parts.authorSlot.querySelector('[data-tid="author"]');
			if (row.author && !author) {
				parts.authorSlot.innerHTML = `<span data-tid="author">${row.author}</span>`;
				if (row.authorAfter) parts.el.appendChild(parts.authorSlot);
			} else if (!row.author && author) {
				author.remove();
			}
			// React rewrites the text node in place while Teams refines a caption.
			if (parts.text.firstChild.data !== row.text) parts.text.firstChild.data = row.text;
			wanted.push(parts.el);
		}
		for (const child of [...list.children]) {
			if (!wanted.includes(child)) child.remove();
		}
		wanted.forEach((el) => list.appendChild(el));
	}

	setTimeout(() => {
		wrapper = document.createElement('div');
		wrapper.setAttribute('data-tid', 'closed-caption-v2-window-wrapper');
		list = document.createElement('div');
		list.setAttribute('data-tid', 'closed-caption-v2-virtual-list-content');
		wrapper.appendChild(list);
		document.body.appendChild(wrapper);
	}, START);
	for (const step of steps) {
		setTimeout(() => render(step.rows), START + 200 + step.t);
	}
	const last = steps[steps.length - 1].t;
	setTimeout(() => wrapper.remove(), START + 200 + last + 500);
	return START + 200 + last + 500;
}

app.whenReady().then(async () => {
	const writer = new LiveCaptionsWriter({ liveCaptions: { enabled: true } }, { XDG_RUNTIME_DIR: tmp });
	writer.initialize(ipcMain);

	const win = new BrowserWindow({
		show: false,
		webPreferences: {
			preload: path.join(__dirname, 'liveCaptionsPreload.js'),
			contextIsolation: true,
			sandbox: false,
		},
	});
	await win.loadURL('data:text/html,<!doctype html><html><body></body></html>');
	const endsAt = await win.webContents.executeJavaScript(`(${pageScript.toString()})(${JSON.stringify(fixture.steps)})`);
	await new Promise((resolve) => setTimeout(resolve, endsAt + 4000));
	writer.close();

	const lines = fs.readFileSync(writer.filePath, 'utf8').trim().split('\n').filter(Boolean).map((l) => JSON.parse(l));
	const finals = lines.filter((l) => l.final).map(({ speaker, text }) => ({ speaker, text }));
	const expected = fixture.expected.filter((l) => l.final).map(({ speaker, text }) => ({ speaker, text }));
	const partials = lines.filter((l) => !l.final).length;
	console.log(JSON.stringify({ file: writer.filePath, lines: lines.length, partials, finals }, null, 2));
	const ok = JSON.stringify(finals) === JSON.stringify(expected) && partials > 0;
	console.log(ok ? 'PROBE PASS' : `PROBE FAIL: expected finals ${JSON.stringify(expected)}`);
	fs.rmSync(tmp, { recursive: true, force: true });
	app.exit(ok ? 0 : 1);
});
