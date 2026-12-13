'use strict';

const { describe, it, before, after } = require('node:test');
const assert = require('node:assert');
const fs = require('node:fs');
const net = require('node:net');
const os = require('node:os');
const path = require('node:path');

const { startDeskSocketServer, parseRequest } = require('../../app/deskControl/socketServer');

// Sends the given text in one write and resolves with `count` reply lines.
function talk(socketPath, text, count) {
  return new Promise((resolve, reject) => {
    const client = net.connect(socketPath);
    let data = '';
    client.setEncoding('utf8');
    client.on('error', reject);
    client.on('connect', () => client.write(text));
    client.on('data', (chunk) => {
      data += chunk;
      const lines = data.split('\n').filter(Boolean);
      if (lines.length >= count) {
        client.end();
        resolve(lines.slice(0, count).map((line) => JSON.parse(line)));
      }
    });
  });
}

describe('desk control socket parseRequest', () => {
  it('reads a plain text line as cmd and arg', () => {
    assert.deepStrictEqual(parseRequest('state'), { cmd: 'state', arg: '' });
    assert.deepStrictEqual(parseRequest('mute on'), { cmd: 'mute', arg: 'on' });
  });

  it('reads a JSON request', () => {
    const request = parseRequest('{"cmd":"join","arg":"https://x"}');
    assert.strictEqual(request.cmd, 'join');
    assert.strictEqual(request.arg, 'https://x');
  });

  it('reports invalid JSON as an error', () => {
    assert.match(parseRequest('{bad').error, /not valid JSON/);
  });

  it('reports a JSON request without a string cmd as an error', () => {
    assert.match(parseRequest('{"arg":1}').error, /no cmd/);
  });

  it('returns null for a blank line', () => {
    assert.strictEqual(parseRequest('   '), null);
  });
});

describe('desk control socket server', () => {
  let dir;
  let socketPath;
  const servers = [];

  before(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'desk-'));
    socketPath = path.join(dir, 'control.sock');
  });

  after(() => {
    fs.rmSync(dir, { recursive: true, force: true });
  });

  it('answers two requests sent in one write, in order', async () => {
    const handle = await startDeskSocketServer({
      socketPath,
      handle: (cmd, arg) => ({ ok: true, cmd, arg }),
    });
    servers.push(handle);
    const [first, second] = await talk(socketPath, 'state\nmute on\n', 2);
    assert.deepStrictEqual(first, { ok: true, cmd: 'state', arg: '' });
    assert.deepStrictEqual(second, { ok: true, cmd: 'mute', arg: 'on' });
  });

  it('creates the socket file with mode 0600', () => {
    assert.strictEqual(fs.statSync(socketPath).mode & 0o777, 0o600);
  });

  it('removes the socket file on close', async () => {
    const handle = servers.pop();
    await handle.close();
    assert.strictEqual(fs.existsSync(socketPath), false);
  });

  it('reports a thrown error as ok false with its message', async () => {
    const handle = await startDeskSocketServer({
      socketPath: path.join(dir, 'boom.sock'),
      handle: () => {
        throw new Error('boom');
      },
    });
    servers.push(handle);
    const [reply] = await talk(path.join(dir, 'boom.sock'), 'state\n', 1);
    assert.deepStrictEqual(reply, { ok: false, error: 'boom' });
    await handle.close();
  });

  it('replaces a stale socket file left by a dead process', async () => {
    const stalePath = path.join(dir, 'stale.sock');
    fs.writeFileSync(stalePath, '');
    const handle = await startDeskSocketServer({ socketPath: stalePath, handle: () => ({ ok: true }) });
    servers.push(handle);
    const [reply] = await talk(stalePath, 'state\n', 1);
    assert.deepStrictEqual(reply, { ok: true });
    await handle.close();
  });

  it('refuses to start on a socket that another server still listens on', async () => {
    const livePath = path.join(dir, 'live.sock');
    const live = await startDeskSocketServer({ socketPath: livePath, handle: () => ({ ok: true }) });
    servers.push(live);
    await assert.rejects(
      startDeskSocketServer({ socketPath: livePath, handle: () => ({ ok: true }) }),
      /in use/,
    );
    await live.close();
  });
});
