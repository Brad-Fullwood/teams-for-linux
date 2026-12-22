const { randomInt } = require('node:crypto');
const path = require('node:path');
const { textToHtml, parseRecipients } = require('./format');
const { locateItem, parseMentions } = require('../sharePoint/listItems');

const REQUEST_TIMEOUT_MS = 30000;
const OUTLOOK_RESOURCE = 'https://outlook.office.com';
const OUTLOOK_REPLY_URL = 'https://outlook.office.com/api/v2.0/me/messages';
const TOKEN_EXPIRY_BUFFER_S = 5 * 60;
const NOTES_TO_SELF = '48:notes';
const CHAT_ID = /^19:[^\s/?#;@]+@[a-z0-9.]+$/i;
const MAIL_ID = /^[A-Za-z0-9+/=_-]{16,512}$/;
const GRAPH_MESSAGES_URL = 'https://graph.microsoft.com/v1.0/me/messages';
const GRAPH_DRAFTS_FOLDER_URL = 'https://graph.microsoft.com/v1.0/me/mailFolders/drafts';
// Graph takes a fileAttachment of up to 3 MB in one POST. Larger files need an upload session.
const MAX_DRAFT_ATTACHMENT_BYTES = 3 * 1024 * 1024;
const MAX_DRAFT_TOTAL_BYTES = 10 * 1024 * 1024;
const CONTENT_TYPES = {
  '.pdf': 'application/pdf',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.txt': 'text/plain',
  '.csv': 'text/csv',
  '.md': 'text/markdown',
  '.zip': 'application/zip',
};

/** Decode a JWT payload. Returns {} when the token is not a JWT. The token itself is not kept. */
function jwtClaims(token) {
  try {
    const part = String(token).split('.')[1];
    return JSON.parse(Buffer.from(part.replace(/-/g, '+').replace(/_/g, '/'), 'base64').toString('utf8'));
  } catch {
    return {};
  }
}

const scopesOf = (token) => new Set(String(jwtClaims(token).scp || '').split(' ').filter(Boolean));

/**
 * Target checks per tool.
 * @returns {{status: number, error: string} | null}
 */
function checkTarget(tool, target, to = [], cc = []) {
  if (tool === 'mail_create_draft') {
    return parseRecipients(to).invalid || parseRecipients(cc).invalid ? { status: 400, error: 'invalid recipient' } : null;
  }
  if (tool === 'sharepoint_review_comment') {
    let where;
    try { where = locateItem({ list: target }); } catch (error) { return { status: 400, error: `target: ${error.message}` }; }
    const url = new URL(target);
    if (!where || !url.pathname.endsWith('/DispForm.aspx') || url.search !== `?ID=${where.id}` || !/^#review=[0-9a-f]{64}$/.test(url.hash)) {
      return { status: 400, error: 'Expected an exact item URL and revision' };
    }
    return null;
  }
  if (tool === 'teams_send_message') {
    if (/@thread\.tacv2|;messageid=/i.test(target)) return { status: 400, error: 'channel threads are not supported' };
    if (target !== NOTES_TO_SELF && !CHAT_ID.test(target)) return { status: 400, error: 'target is not a chat id' };
    return null;
  }
  if (!MAIL_ID.test(target)) return { status: 400, error: 'target is not a mail message id' };
  if (parseRecipients(to).invalid || parseRecipients(cc).invalid) return { status: 400, error: 'invalid recipient' };
  return null;
}

const randomDigits = (count) => Array.from({ length: count }, (_, i) => randomInt(i === 0 ? 1 : 0, 10)).join('');

async function readJson(response) {
  const text = await response.text();
  try {
    return text ? JSON.parse(text) : null;
  } catch {
    return null;
  }
}

const upstreamError = (service, status, data) => {
  const detail = data?.error?.message || data?.message || data?.errorCode || '';
  return { status: 502, error: `${service} HTTP ${status}${detail ? `: ${String(detail).slice(0, 200)}` : ''}` };
};

const networkError = (error) => error.name === 'TimeoutError' || error.name === 'AbortError'
  ? { status: 504, error: 'send timed out, check the thread before sending again' }
  : { status: 502, error: error.message };

/**
 * Post a chat message through the Teams chat service, inside ChatServiceClient's throttle and session.
 * @param {{chatServiceClient: object, getDisplayName: () => Promise<string>}} deps
 */
async function sendTeamsMessage(deps, { target, body }) {
  const payload = {
    content: textToHtml(body),
    messagetype: 'RichText/Html',
    contenttype: 'text',
    clientmessageid: randomDigits(19),
    imdisplayname: (await deps.getDisplayName()) || '',
  };
  const result = await deps.chatServiceClient.withSession(async ({ skypeToken, baseUrl }) => {
    try {
      const response = await fetch(`${baseUrl}/v1/users/ME/conversations/${encodeURIComponent(target)}/messages`, {
        method: 'POST',
        headers: { Authentication: `skypetoken=${skypeToken}`, 'Content-Type': 'application/json', Accept: 'application/json' },
        body: JSON.stringify(payload),
        signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
      const data = await readJson(response);
      // The real status goes back so withSession can retry on 401 and 429.
      if (!response.ok) return { status: response.status, error: upstreamError('chat service', response.status, data).error };
      const location = response.headers?.get?.('location') || '';
      const id = location.split('/').pop() || (data?.OriginalArrivalTime ? String(data.OriginalArrivalTime) : null);
      return { status: 200, id };
    } catch (error) {
      return networkError(error);
    }
  });
  if (result.status === 200) return result;
  return { status: result.status === 504 ? 504 : 502, error: result.error || 'send failed' };
}

/** Outlook-audience token from the Teams auth provider, cached in memory until 5 minutes before expiry. */
class OutlookTokenSource {
  #getWebContents;
  #token = null;
  #expiry = 0;

  constructor(getWebContents) {
    this.#getWebContents = getWebContents;
  }

  async get() {
    if (this.#token && this.#expiry - Date.now() / 1000 > TOKEN_EXPIRY_BUFFER_S) return { success: true, token: this.#token };
    const webContents = this.#getWebContents();
    if (!webContents) return { success: false, error: 'main window not initialized' };
    try {
      const result = await webContents.executeJavaScript(`
        (async () => {
          const handler = window.teamsForLinuxReactHandler;
          if (!handler?.acquireToken) return { success: false, error: 'ReactHandler not available' };
          return await handler.acquireToken(${JSON.stringify(OUTLOOK_RESOURCE)}, {});
        })()
      `);
      if (!result?.success || !result.token) return { success: false, error: result?.error || 'no Outlook token' };
      this.#token = result.token;
      this.#expiry = Number(jwtClaims(result.token).exp) || Date.now() / 1000 + 3600;
      return { success: true, token: this.#token };
    } catch (error) {
      return { success: false, error: error.message };
    }
  }
}

/**
 * Reply to a mail message with exactly the given recipients. Uses Graph when its token carries Mail.Send,
 * else Outlook REST v2.0 with an Outlook-audience token that carries Mail.Send, else 501.
 * @param {{graphApiClient: object, outlookTokens: {get: () => Promise<object>}}} deps
 */
async function sendMailReply(deps, { target, body, to, cc }) {
  const html = textToHtml(body);
  const toList = parseRecipients(to).recipients;
  const ccList = parseRecipients(cc).recipients;

  const graphToken = await deps.graphApiClient.acquireToken();
  if (graphToken?.success && scopesOf(graphToken.token).has('Mail.Send')) {
    const recipient = ({ name, address }) => ({ emailAddress: name ? { name, address } : { address } });
    const result = await deps.graphApiClient.makeRequest(`/me/messages/${encodeURIComponent(target)}/reply`, {
      method: 'POST',
      sensitive: true,
      body: { comment: html, message: { toRecipients: toList.map(recipient), ccRecipients: ccList.map(recipient) } },
    });
    if (result.success) return { status: 200, id: null };
    return upstreamError('Graph', result.status ?? 'error', { message: result.error });
  }

  const outlook = await deps.outlookTokens.get();
  if (!outlook.success) return { status: 501, error: `mail send not available: Graph token has no Mail.Send and no Outlook token (${outlook.error})` };
  if (!scopesOf(outlook.token).has('Mail.Send')) return { status: 501, error: 'mail send not available: neither the Graph nor the Outlook token has Mail.Send' };

  const recipient = ({ name, address }) => ({ EmailAddress: name ? { Name: name, Address: address } : { Address: address } });
  try {
    const response = await fetch(`${OUTLOOK_REPLY_URL}/${encodeURIComponent(target)}/reply`, {
      method: 'POST',
      headers: { Authorization: `Bearer ${outlook.token}`, 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify({ Comment: html, Message: { ToRecipients: toList.map(recipient), CcRecipients: ccList.map(recipient) } }),
      signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
    if (!response.ok) return upstreamError('Outlook', response.status, await readJson(response));
    return { status: 200, id: null };
  } catch (error) {
    return networkError(error);
  }
}

/**
 * Create a draft in the Drafts folder with cc and any number of file attachments. It does not send: it uses
 * only the Graph token, which carries Mail.ReadWrite and no Mail.Send, and calls only POST /me/messages (or
 * POST /me/messages/{replyTo}/createReply or createReplyAll, then PATCH of the draft) and
 * POST /me/messages/{id}/attachments (one per file, in order). The Outlook token, which can send, is not used.
 * @param {{graphApiClient: object}} deps
 * @param {{to: string[], cc?: string[], subject: string, body: string, attachments?: {name: string, bytes: Buffer}[]}} request
 * @returns {Promise<{status: number, id?: string, webLink?: string, error?: string}>}
 */
async function createMailDraft(deps, { to, cc = [], subject, body, replyTo, attachments = [] }) {
  const overSize = attachments.findIndex((a) => a.bytes.length > MAX_DRAFT_ATTACHMENT_BYTES);
  if (overSize >= 0) return { status: 400, error: `attachment ${overSize + 1} is over 3 MB` };
  if (attachments.reduce((sum, a) => sum + a.bytes.length, 0) > MAX_DRAFT_TOTAL_BYTES) return { status: 400, error: 'attachments total over 10 MB' };
  const graphToken = await deps.graphApiClient.acquireToken();
  if (!graphToken?.success || !graphToken.token) return { status: 502, error: `no Graph token (${graphToken?.error || 'unknown'})` };
  if (!scopesOf(graphToken.token).has('Mail.ReadWrite')) return { status: 501, error: 'draft not available: the Graph token has no Mail.ReadWrite' };

  const headers = { Authorization: `Bearer ${graphToken.token}`, 'Content-Type': 'application/json', Accept: 'application/json' };
  const post = (url, payload) => fetch(url, { method: 'POST', headers, body: JSON.stringify(payload), signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) });
  const recipient = ({ name, address }) => ({ emailAddress: name ? { name, address } : { address } });

  const send = (url, method, payload) => fetch(url, { method, headers, body: payload === undefined ? undefined : JSON.stringify(payload), signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) });
  const toRecipients = parseRecipients(to).recipients.map(recipient);
  const ccRecipients = parseRecipients(cc).recipients.map(recipient);

  let draft;
  try {
    if (replyTo) {
      // Standard route: createReply (createReplyAll when the draft has cc) makes the draft on the thread with the
      // quoted history. Our text goes above it and the recipients are the ones on the draft.
      const response = await post(`${GRAPH_MESSAGES_URL}/${encodeURIComponent(replyTo)}/${ccRecipients.length ? 'createReplyAll' : 'createReply'}`, {});
      const data = await readJson(response);
      if (!response.ok) return upstreamError('Graph', response.status, data);
      if (!data?.id) return { status: 502, error: 'Graph returned no draft id' };
      draft = { id: data.id, webLink: data.webLink ?? null };
      const quoted = data.body?.content ?? '';
      const html = textToHtml(body);
      const content = /<body[^>]*>/i.test(quoted) ? quoted.replace(/<body[^>]*>/i, (tag) => `${tag}${html}`) : html + quoted;
      const patch = await send(`${GRAPH_MESSAGES_URL}/${encodeURIComponent(draft.id)}`, 'PATCH', {
        body: { contentType: 'HTML', content }, toRecipients, ccRecipients,
      });
      if (!patch.ok) return { status: 502, error: `draft ${draft.id} created from the reply but not filled: ${upstreamError('Graph', patch.status, await readJson(patch)).error}` };
    } else {
      const response = await post(GRAPH_MESSAGES_URL, {
        subject,
        body: { contentType: 'HTML', content: textToHtml(body) },
        toRecipients,
        ccRecipients,
      });
      const data = await readJson(response);
      if (!response.ok) return upstreamError('Graph', response.status, data);
      if (!data?.id) return { status: 502, error: 'Graph returned no draft id' };
      draft = { id: data.id, webLink: data.webLink ?? null };
    }
  } catch (error) {
    return networkError(error);
  }

  for (const [index, attachment] of attachments.entries()) {
    const failed = (detail) => ({ status: 502, error: `draft ${draft.id} created with ${index} of ${attachments.length} attachments: ${detail}` });
    try {
      const response = await post(`${GRAPH_MESSAGES_URL}/${encodeURIComponent(draft.id)}/attachments`, {
        '@odata.type': '#microsoft.graph.fileAttachment',
        name: attachment.name,
        contentType: CONTENT_TYPES[path.extname(attachment.name).toLowerCase()] || 'application/octet-stream',
        contentBytes: attachment.bytes.toString('base64'),
      });
      if (!response.ok) return failed(upstreamError('Graph', response.status, await readJson(response)).error);
    } catch (error) {
      return failed(networkError(error).error);
    }
  }
  return { status: 200, id: draft.id, webLink: draft.webLink };
}

/**
 * Move one unsent draft from Drafts to Deleted Items, where it can be recovered. Reads the message first and
 * refuses anything that is not an unsent draft in the Drafts folder with exactly the expected subject. Calls no
 * permanent delete. Uses the Graph token only.
 * @param {{graphApiClient: object}} deps
 * @param {{target: string, body: string}} request - target is the Graph message id, body the expected subject
 * @returns {Promise<{status: number, id?: string, error?: string}>} id is the message's id in Deleted Items
 */
async function discardMailDraft(deps, { target, body: expectedSubject }) {
  const graphToken = await deps.graphApiClient.acquireToken();
  if (!graphToken?.success || !graphToken.token) return { status: 502, error: `no Graph token (${graphToken?.error || 'unknown'})` };
  if (!scopesOf(graphToken.token).has('Mail.ReadWrite')) return { status: 501, error: 'discard not available: the Graph token has no Mail.ReadWrite' };

  const headers = { Authorization: `Bearer ${graphToken.token}`, 'Content-Type': 'application/json', Accept: 'application/json' };
  const call = async (url, method, payload) => {
    const response = await fetch(url, { method, headers, body: payload === undefined ? undefined : JSON.stringify(payload), signal: AbortSignal.timeout(REQUEST_TIMEOUT_MS) });
    return { ok: response.ok, status: response.status, data: await readJson(response) };
  };
  const url = `${GRAPH_MESSAGES_URL}/${encodeURIComponent(target)}`;
  try {
    const message = await call(`${url}?$select=id,subject,isDraft,parentFolderId`, 'GET');
    if (message.status === 404) return { status: 404, error: 'the draft is no longer in the mailbox' };
    if (!message.ok) return upstreamError('Graph', message.status, message.data);
    if (message.data?.isDraft !== true) return { status: 409, error: 'the message is not an unsent draft' };
    const drafts = await call(`${GRAPH_DRAFTS_FOLDER_URL}?$select=id`, 'GET');
    if (!drafts.ok) return upstreamError('Graph', drafts.status, drafts.data);
    if (!drafts.data?.id || message.data.parentFolderId !== drafts.data.id) return { status: 409, error: 'the draft is not in the Drafts folder' };
    if (message.data.subject !== expectedSubject) return { status: 409, error: 'the draft has a different subject' };
    const moved = await call(`${url}/move`, 'POST', { destinationId: 'deleteditems' });
    if (!moved.ok) return upstreamError('Graph', moved.status, moved.data);
    return { status: 200, id: moved.data?.id ?? null };
  } catch (error) {
    if (error.name === 'TimeoutError' || error.name === 'AbortError') return { status: 504, error: 'discard timed out, check Drafts before trying again' };
    return { status: 502, error: error.message };
  }
}

/** Post one comment on a SharePoint list item. target is the item's DispForm URL, body the text with @[Name](email) mentions. */
async function postListComment({ listItemClient, now = Date.now }, { target, body, expiry }) {
  const parsed = parseMentions(body);
  if (parsed.error) return { status: 400, error: parsed.error };
  const current = await listItemClient.getItem({ list: target });
  if (!current.success || Object.keys(current.data.errors).length || current.data.attachments?.some(file => file.error || !file.etag)
      || new URL(target).hash !== `#review=${current.data.revision}`) {
    return { status: 409, error: 'Item changed or could not be checked. Refresh and approve again.' };
  }
  if (expiry <= Math.floor(now() / 1000)) return { status: 409, error: 'Review expired. Nothing posted.' };
  const result = await listItemClient.postComment({ list: target }, body);
  if (!result.success) return { status: result.status === 400 ? 400 : 502, error: `SharePoint ${result.status ?? ''} ${result.error ?? ''}`.trim() };
  return { status: 200, id: result.data.id === null ? null : String(result.data.id) };
}

module.exports = { postListComment, jwtClaims, scopesOf, checkTarget, sendTeamsMessage, sendMailReply, createMailDraft, discardMailDraft, OutlookTokenSource, NOTES_TO_SELF };
