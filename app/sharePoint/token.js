const TOKEN_EXPIRY_BUFFER_MS = 5 * 60 * 1000;

/**
 * SharePoint bearer tokens from the Teams web client's auth provider, one per
 * SharePoint origin, cached until five minutes before they expire.
 */
class SharePointTokens {
  #mainWindow = null;
  #tokens = new Map(); // origin -> { token, expiry }
  #pending = new Map();
  #renew = new Set();

  initialize(mainWindow) {
    if (this.#mainWindow !== mainWindow) {
      this.#tokens.clear();
      this.#pending.clear();
      this.#renew.clear();
    }
    this.#mainWindow = mainWindow;
  }

  // Several parts of a list item load in parallel. A late 401 for an old
  // request must never clear a newer session or trigger another renewal.
  reject(origin, token) {
    if (this.#tokens.get(origin)?.token === token) {
      this.#tokens.delete(origin);
      this.#renew.add(origin);
    }
  }

  async get(origin) {
    const cached = this.#tokens.get(origin);
    if (cached && cached.expiry - Date.now() > TOKEN_EXPIRY_BUFFER_MS) return { success: true, token: cached.token };
    if (!this.#mainWindow?.webContents) return { success: false, error: 'Main window not initialized' };
    if (this.#pending.has(origin)) return this.#pending.get(origin);
    const pending = this.#acquire(origin, this.#renew.has(origin) || Boolean(cached));
    this.#pending.set(origin, pending);
    try {
      return await pending;
    } finally {
      if (this.#pending.get(origin) === pending) this.#pending.delete(origin);
    }
  }

  async #acquire(origin, refresh) {
    const mainWindow = this.#mainWindow;
    try {
      const result = await mainWindow.webContents.executeJavaScript(`
        (async () => {
          const handler = window.teamsForLinuxReactHandler;
          if (!handler?.acquireToken) return { success: false, error: 'ReactHandler not available' };
          return await handler.acquireToken(${JSON.stringify(origin)}, {
            prompt: 'none', forceRenew: ${refresh}, forceRefresh: ${refresh}, skipCache: ${refresh}
          });
        })()
      `);
      if (mainWindow !== this.#mainWindow || !result?.success || !result.token) return { success: false, error: 'SharePoint sign-in required. Check Teams.' };
      const raw = Number(result.expiry);
      const until = raw > 0 ? (raw < 1e11 ? raw * 1000 : raw) : Date.parse(result.expiry);
      const expiry = Number.isFinite(until) ? until : Date.now() + 30 * 60 * 1000;
      this.#tokens.set(origin, { token: result.token, expiry });
      this.#renew.delete(origin);
      return { success: true, token: result.token };
    } catch {
      return { success: false, error: 'SharePoint sign-in required. Check Teams.' };
    }
  }

  // Only GETs may be replayed. Keep the deadline and any file precondition.
  async read(url, headers, signal) {
    const origin = new URL(url).origin;
    const session = this.#mainWindow;
    for (let attempt = 0; attempt < 2; attempt++) {
      const auth = await this.get(origin);
      if (!auth.success) return auth;
      if (session !== this.#mainWindow) return { success: false, error: 'Teams session changed. Check the account.' };
      const response = await fetch(url, { method: 'GET', headers: { ...headers, Authorization: `Bearer ${auth.token}` }, signal });
      if (response.status !== 401) return { success: true, response };
      this.reject(origin, auth.token);
      await response.body?.cancel();
    }
    return { success: false, status: 401, error: 'SharePoint sign-in required. Check Teams.' };
  }
}

module.exports = { SharePointTokens };
