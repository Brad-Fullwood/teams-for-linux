/**
 * Unix socket for the desk control channel. One request per line, one JSON
 * reply per line, any number of requests per connection.
 *
 * A request is either JSON, {"cmd": "mute", "arg": "on"}, or plain text,
 * "mute on", so `echo state | socat - UNIX-CONNECT:<path>` works by hand.
 * Replies are {"ok": true, ...} or {"ok": false, "error": "..."}.
 *
 * Access control is the file system: the socket sits in a 0700 folder and is
 * 0600 itself, so only the user who runs Teams can connect. A unix socket was
 * chosen over loopback HTTP because a web page in any browser can reach a
 * loopback port, and ports 3040 and 3041 are already taken by the MCP and the
 * send service.
 *
 * No Electron imports, so tests can run it against a temp path.
 */

const fs = require('node:fs');
const net = require('node:net');
const path = require('node:path');

const MAX_LINE_BYTES = 8 * 1024;

function parseRequest(line) {
  const text = line.trim();
  if (!text) return null;
  if (text.startsWith('{')) {
    let parsed;
    try {
      parsed = JSON.parse(text);
    } catch {
      return { error: 'request is not valid JSON' };
    }
    if (!parsed || typeof parsed.cmd !== 'string') return { error: 'request has no cmd' };
    const arg = parsed.arg === undefined || parsed.arg === null ? '' : String(parsed.arg);
    return { cmd: parsed.cmd, arg };
  }
  const [cmd, ...rest] = text.split(/\s+/);
  return { cmd, arg: rest.join(' ') };
}

// A socket file left by a crashed instance refuses connections. Remove it only
// then, so a second instance never takes over a live socket.
function clearStaleSocket(socketPath) {
  return new Promise((resolve, reject) => {
    if (!fs.existsSync(socketPath)) return resolve();
    const probe = net.connect(socketPath);
    probe.once('connect', () => {
      probe.destroy();
      reject(new Error('desk control socket is in use by another process'));
    });
    probe.once('error', () => {
      try {
        fs.unlinkSync(socketPath);
        resolve();
      } catch (error) {
        reject(error);
      }
    });
  });
}

/**
 * @param {{ socketPath: string, handle: (cmd: string, arg: string) => Promise<object>|object }} options
 * @returns {Promise<{ server: net.Server, close: () => Promise<void> }>}
 */
async function startDeskSocketServer({ socketPath, handle }) {
  fs.mkdirSync(path.dirname(socketPath), { recursive: true, mode: 0o700 });
  await clearStaleSocket(socketPath);

  const server = net.createServer((connection) => {
    let buffer = '';
    let queue = Promise.resolve();
    connection.setEncoding('utf8');
    connection.on('error', () => {});
    connection.on('data', (chunk) => {
      buffer += chunk;
      if (buffer.length > MAX_LINE_BYTES && !buffer.includes('\n')) {
        connection.end(JSON.stringify({ ok: false, error: 'request too long' }) + '\n');
        return;
      }
      let newline;
      while ((newline = buffer.indexOf('\n')) !== -1) {
        const line = buffer.slice(0, newline);
        buffer = buffer.slice(newline + 1);
        queue = queue.then(() => answer(line, handle)).then((reply) => {
          if (reply && !connection.destroyed) connection.write(JSON.stringify(reply) + '\n');
        });
      }
    });
  });

  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(socketPath, () => {
      server.removeListener('error', reject);
      resolve();
    });
  });
  fs.chmodSync(socketPath, 0o600);

  return {
    server,
    close: () => new Promise((resolve) => {
      server.close(() => resolve());
      try {
        fs.unlinkSync(socketPath);
      } catch {
        // Already gone.
      }
    }),
  };
}

async function answer(line, handle) {
  const request = parseRequest(line);
  if (!request) return null;
  if (request.error) return { ok: false, error: request.error };
  try {
    return await handle(request.cmd, request.arg);
  } catch (error) {
    return { ok: false, error: error.message || String(error) };
  }
}

module.exports = { startDeskSocketServer, parseRequest, clearStaleSocket };
