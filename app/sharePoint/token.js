const TOKEN_EXPIRY_BUFFER_MS = 5 * 60 * 1000;

/**
 * SharePoint bearer tokens from the Teams web client's auth provider, one per
 * SharePoint origin, cached until five minutes before they expire.
 */
class SharePointTokens {
  #mainWindow = null;
  #tokens = new Map(); // origin -> { token, expiry }

  initialize(mainWindow) {
    this.#mainWindow = mainWindow;
  }

  async get(origin) {
    const cached = this.#tokens.get(origin);
    if (cached && cached.expiry - Date.now() > TOKEN_EXPIRY_BUFFER_MS) return { success: true, token: cached.token };
    if (!this.#mainWindow?.webContents) return { success: false, error: 'Main window not initialized' };
    try {
      const result = await this.#mainWindow.webContents.executeJavaScript(`
        (async () => {
          const handler = window.teamsForLinuxReactHandler;
          if (!handler?.acquireToken) return { success: false, error: 'ReactHandler not available' };
          return await handler.acquireToken(${JSON.stringify(origin)}, {});
        })()
      `);
      if (!result?.success || !result.token) return { success: false, error: result?.error || 'Failed to acquire SharePoint token' };
      const expiry = result.expiry ? new Date(result.expiry).getTime() : Date.now() + 30 * 60 * 1000;
      this.#tokens.set(origin, { token: result.token, expiry });
      return { success: true, token: result.token };
    } catch (error) {
      return { success: false, error: error.message };
    }
  }
}

module.exports = { SharePointTokens };
