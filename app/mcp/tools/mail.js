const { z } = require('zod');
const logger = require('electron-log');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { docxToText, xlsxBufferToText, fileError, MAX_DOWNLOAD_BYTES } = require('./files');
const { pdfToolResult, pptxToText } = require('./documents');
const { validateNext, graphLink, pathParts, readPage, invalidPage } = require('./discovery');
const { htmlToText, truncate, formatDate, isoDaysAgo, odataString, toolResult, personName, personAddress } = require('./format');

const LIST_SELECT = 'id,subject,from,toRecipients,receivedDateTime,isRead,flag,bodyPreview,hasAttachments,importance,conversationId,webLink';

function renderMessageLine(m) {
  const flags = [
    m.isRead ? '' : 'UNREAD',
    m.flag?.flagStatus === 'flagged' ? 'FLAGGED' : '',
    m.hasAttachments ? 'ATT' : '',
    m.importance === 'high' ? 'HIGH' : '',
  ].filter(Boolean).join(',');
  const from = `${personName(m.from)}${personAddress(m.from)}`;
  return [
    `- [${formatDate(m.receivedDateTime)}] ${m.subject || '(no subject)'}${flags ? ` [${flags}]` : ''}`,
    `  from: ${from}`,
    `  id: ${m.id}`,
    `  preview: ${truncate((m.bodyPreview || '').replaceAll(/\s+/g, ' '), 200)}`,
  ].join('\n');
}

function renderMessageList(data) {
  const items = data?.value ?? [];
  if (items.length === 0) return '';
  const footer = data?.truncated ? '\n(more results available; narrow the query)' : '';
  return `${items.length} message(s):\n${items.map(renderMessageLine).join('\n')}${footer}`;
}

// An opt-in local consumer needs stable conversation IDs and the original timestamp.
// The text view deliberately omits both and can contain arbitrary subject line breaks.
function mailPage(data) {
  return JSON.stringify({
    more: Boolean(data?.truncated || data?.['@odata.nextLink']),
    nextCursor: data?.nextCursor,
    messages: (data?.value ?? []).map(m => ({
      id: m.id, when: m.receivedDateTime, conversation: m.conversationId,
      sender: personName(m.from) + personAddress(m.from), subject: m.subject || '(no subject)',
      preview: truncate((m.bodyPreview || '').replaceAll(/\s+/g, ' '), 1000),
      attachments: Boolean(m.hasAttachments),
    })),
  });
}

const structured = z.boolean().optional().describe('Return JSON with message and conversation IDs and full received timestamps');

// The path without ids, addresses or query, safe to log.
function linkShape(next) {
  try {
    return decodeURIComponent(new URL(next).pathname).replaceAll(/[^/()']+/g,
      word => (/^(?:v1\.0|beta|me|users|mailFolders|messages|inbox|sentitems)$/i.test(word) ? word : '*'));
  } catch {
    return 'unreadable';
  }
}

// Graph can name the folder by its resolved id and the signed-in user by account id
// or address. Accept another name only after Graph confirms it is the same one.
async function folderLink(graph, next, folder) {
  try {
    const url = graphLink(next);
    const parts = pathParts(url.pathname);
    const owner = parts[2] === 'users' ? parts.splice(2, 2, 'me')[1] : undefined;
    const named = parts[4];
    if (JSON.stringify(parts) !== JSON.stringify(['', 'v1.0', 'me', 'mailFolders', named, 'messages'])) throw new Error('Invalid mail link');
    const lookup = async (endpoint) => {
      const found = await graph.makeRequest(endpoint, { method: 'GET', sensitive: true });
      if (!found?.success || !found.data?.id) throw new Error('Unconfirmed mail link');
      return found.data;
    };
    if (owner !== undefined) {
      const user = await lookup('/me?$select=id,userPrincipalName');
      if (![user.id, user.userPrincipalName].some(name => name?.toLowerCase() === owner.toLowerCase())) throw new Error('Another mailbox');
    }
    // Well-known folder names ignore case. Folder ids do not.
    const sameName = named === folder || (/^[a-z]+$/i.test(folder) && named.toLowerCase() === folder.toLowerCase());
    if (!sameName && (await lookup('/me/mailFolders/' + encodeURIComponent(folder) + '?$select=id')).id !== named) throw new Error('Another folder');
    return url.href;
  } catch (error) {
    logger.warn('[MCP] Refused mail page link', { shape: linkShape(next) });
    throw error;
  }
}

// Graph can put the search state inside $skiptoken. Check the parts it echoes
// without rewriting the service URL or reapplying the client-side date bounds.
function searchLink(next, { search, top }) {
  if (typeof next !== 'string') throw new Error('Invalid search continuation');
  const checked = validateNext(next, '/me/messages');
  const params = new URL(checked).searchParams;
  for (const [name, expected] of [['$search', search], ['$top', String(top)]]) {
    if (params.getAll(name).length > 1 || (params.has(name) && params.get(name) !== expected)) throw new Error('Changed search');
  }
  const tokens = params.getAll('$skiptoken');
  const offsets = params.getAll('$skip');
  if (params.has('$filter') || tokens.length + offsets.length !== 1 ||
    (tokens.length ? !tokens[0].trim() : !/^[1-9]\d*$/.test(offsets[0]))) throw new Error('Invalid search continuation');
  return checked;
}

// The same Graph position may return with a different parameter order or encoding.
function searchPosition(url) {
  const params = new URL(url).searchParams;
  return JSON.stringify([params.get('$skiptoken'), params.get('$skip')]);
}

async function searchPage(graph, options, url) {
  let response;
  try {
    response = url ? await graph.makeRequest(url, { method: 'GET', sensitive: true }) : await graph.getMailMessages(options);
  } catch {
    return { success: false, error: 'Outlook search failed.' };
  }
  // Upstream error text can echo the query or private continuation URL.
  if (response?.success || response?.error === 'Failed to acquire token') return response;
  return { success: false, status: response?.status, error: 'Outlook search failed.' };
}

// Graph only accepts $filter together with $orderby=receivedDateTime when the
// filter's first clause is on receivedDateTime, so every filter starts with one.
const EPOCH = '1970-01-01T00:00:00Z';

function buildMailFilter({ unreadOnly, from, sinceDays, subjectContains, flaggedOnly }) {
  const clauses = [`receivedDateTime ge ${sinceDays ? isoDaysAgo(sinceDays) : EPOCH}`];
  if (unreadOnly) clauses.push('isRead eq false');
  if (flaggedOnly) clauses.push("flag/flagStatus eq 'flagged'");
  if (from) {
    const f = odataString(from);
    clauses.push(`(from/emailAddress/address eq '${f}' or contains(from/emailAddress/name,'${f}') or contains(from/emailAddress/address,'${f}'))`);
  }
  if (subjectContains) clauses.push(`contains(subject,'${odataString(subjectContains)}')`);
  return clauses.join(' and ');
}

/**
 * Register read-only mail tools.
 * @param {import('@modelcontextprotocol/sdk/server/mcp.js').McpServer} server
 * @param {object} graph - GraphApiClient
 */
function registerMailTools(server, graph) {
  server.registerTool('mail_list_messages', {
    title: 'List mail messages',
    description: 'List recent Outlook messages in a folder, newest first. Filter by unread, sender, subject, flagged, or age. Returns ids for mail_get_message.',
    inputSchema: {
      folder: z.string().default('inbox').describe("Well-known folder name (inbox, sentitems, drafts, archive, junkemail, deleteditems) or a folder id"),
      limit: z.number().int().min(1).max(50).default(25),
      unreadOnly: z.boolean().default(false),
      flaggedOnly: z.boolean().default(false),
      from: z.string().optional().describe('Sender email address or a fragment of the sender display name'),
      sinceDays: z.number().int().min(1).max(365).optional().describe('Only messages received within the last N days'),
      subjectContains: z.string().optional(),
      cursor: z.string().min(1).optional().describe('With structured=true, pass nextCursor from the previous page with the same folder and filters.'),
      structured,
    },
  }, async (args) => {
    const options = { top: args.limit, select: LIST_SELECT, orderby: 'receivedDateTime desc', filter: buildMailFilter(args) };
    const { folder = 'inbox', limit = 25, sinceDays, unreadOnly = false, flaggedOnly = false, from, subjectContains, cursor } = args;
    const first = () => graph.getMailFolderMessages(folder, options);
    if (!args.structured) return toolResult(cursor === undefined ? await first() : invalidPage(), renderMessageList);
    const scope = ['mail', folder, limit, sinceDays, unreadOnly, flaggedOnly, from, subjectContains];
    const result = await readPage(graph, scope, cursor,
      url => url ? graph.makeRequest(url, { method: 'GET', sensitive: true }) : first(),
      data => {
        if (!Array.isArray(data.value) || data.value.length > limit) throw new Error('Invalid mail page');
        const next = data['@odata.nextLink'];
        if (next == null) return null;
        return folderLink(graph, next, folder);
      });
    return toolResult(result, mailPage);
  });

  server.registerTool('mail_get_message', {
    title: 'Get a mail message',
    description: 'Read one Outlook message in full (headers and body as plain text). Use the id from mail_list_messages or mail_search.',
    inputSchema: {
      id: z.string(),
      maxBodyChars: z.number().int().min(200).max(50_000).default(8000),
    },
  }, async ({ id, maxBodyChars }) => {
    const result = await graph.getMailMessage(id, {
      select: 'id,subject,from,toRecipients,ccRecipients,receivedDateTime,isRead,flag,hasAttachments,importance,conversationId,webLink,body',
    });
    return toolResult(result, (m) => {
      const recipients = (list) => (list ?? []).map((r) => `${personName(r)}${personAddress(r)}`).join(', ');
      const body = m.body?.contentType === 'html' ? htmlToText(m.body.content) : (m.body?.content ?? '');
      return [
        `Subject: ${m.subject || '(no subject)'}`,
        `From: ${personName(m.from)}${personAddress(m.from)}`,
        `To: ${recipients(m.toRecipients)}`,
        m.ccRecipients?.length ? `Cc: ${recipients(m.ccRecipients)}` : null,
        `Received: ${formatDate(m.receivedDateTime)}`,
        `Status: ${m.isRead ? 'read' : 'unread'}${m.flag?.flagStatus === 'flagged' ? ', flagged' : ''}${m.hasAttachments ? ', has attachments (use mail_list_attachments)' : ''}`,
        `Conversation: ${m.conversationId}`,
        `Link: ${m.webLink}`,
        '',
        truncate(body, maxBodyChars),
      ].filter((line) => line !== null).join('\n');
    });
  });

  server.registerTool('mail_search', {
    title: 'Search mail',
    description: 'Full-text search across all mail folders using Outlook KQL syntax, e.g. "invoice 4412", "from:alice subject:outage", "hasattachment:true". Results are relevance-ordered. Pass back a "more: cursor" value to fetch the next page. receivedAfter/receivedBefore (ISO dates) are applied client-side to the returned page, since Graph cannot reliably combine $search with $filter.',
    inputSchema: {
      query: z.string().min(1),
      structured,
      limit: z.number().int().min(1).max(50).default(20),
      cursor: z.string().min(1).optional().describe('With structured=true, pass the previous nextCursor once with the same query, limit and dates, even after an empty page. In text mode pass the "more: cursor" value.'),
      receivedAfter: z.string().optional().describe('ISO date; drop messages received before this (applied to this page only)'),
      receivedBefore: z.string().optional().describe('ISO date; drop messages received on/after this (applied to this page only)'),
    },
  }, async ({ query, limit = 20, cursor, receivedAfter, receivedBefore, structured: asJson }) => {
    const after = receivedAfter === undefined ? null : Date.parse(receivedAfter);
    const before = receivedBefore === undefined ? null : Date.parse(receivedBefore);
    const options = { search: '"' + query.replaceAll('"', '\\"') + '"', top: limit, select: LIST_SELECT };
    let result, next;
    if (asJson) {
      if (Number.isNaN(after) || Number.isNaN(before) || (after != null && before != null && after >= before)) {
        return toolResult({ success: false, error: 'Invalid search date range.' });
      }
      const scope = ['mail_search', query, limit, receivedAfter, receivedBefore];
      result = await readPage(graph, scope, cursor, url => searchPage(graph, options, url), data => {
        if (!Array.isArray(data.value) || data.value.length > limit || data.value.some(m => !m?.id)) throw new Error('Invalid mail page');
        const next = data['@odata.nextLink'];
        return next == null ? null : searchLink(next, options);
      }, { singleUse: true, position: searchPosition, resultLimit: 1000 });
    } else {
      try {
        const validated = cursor === undefined ? undefined : searchLink(cursor, options);
        result = await searchPage(graph, options, validated);
        if (result.success && result.data?.['@odata.nextLink'] != null) {
          next = searchLink(result.data['@odata.nextLink'], options);
          if (validated && searchPosition(validated) === searchPosition(next)) return toolResult(invalidPage());
        }
      } catch {
        return { isError: true, content: [{ type: 'text', text: 'Invalid or expired cursor.' }] };
      }
    }
    if (!result.success) return toolResult(result, () => '');
    const items = (result.data?.value ?? []).filter((m) => {
      if (!Number.isFinite(after) && !Number.isFinite(before)) return true;
      const received = new Date(m.receivedDateTime).getTime();
      if (Number.isNaN(received)) return true; // defensive: never silently drop on an unparsable date
      if (Number.isFinite(after) && received < after) return false;
      if (Number.isFinite(before) && received >= before) return false;
      return true;
    });
    if (asJson) return toolResult(result, () => mailPage({ ...result.data, value: items }));
    return toolResult({ success: true, data: items }, (data) => {
      const lines = [];
      const rendered = renderMessageList({ value: data });
      if (rendered) lines.push(rendered);
      if (next) lines.push(`more: cursor=${next}`);
      return lines.join('\n');
    });
  });

  server.registerTool('mail_get_attachment', {
    title: 'Read a mail attachment',
    description: 'Content of one attachment from mail_list_attachments: Word (.docx), Excel (.xlsx), PDF and PowerPoint (.pptx) become text; plain text is returned as is; other types (images) are saved to saveDir and the path is returned. For the original file use mail_download_attachment. Read-only against Microsoft.',
    inputSchema: {
      messageId: z.string(),
      attachmentId: z.string(),
      saveDir: z.string().optional().describe('Directory to save binary attachments into (default: the OS temp dir)'),
      maxChars: z.number().int().min(1000).max(400_000).default(60_000),
      maxPages: z.number().int().min(1).max(2000).default(200).describe('PDF only: maximum pages to extract text from'),
    },
  }, async ({ messageId, attachmentId, saveDir, maxChars, maxPages }) => {
    const meta = await graph.makeRequest(`/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}?$select=id,name,contentType,size`, { sensitive: true });
    if (!meta.success) return toolResult(meta, () => '');
    const name = String(meta.data?.name ?? 'attachment');
    const content = await graph.makeRequest(`/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}/$value`, { raw: true, sensitive: true });
    if (!content.success) return toolResult(content, () => '');
    const buffer = content.data;
    const ext = name.toLowerCase().split('.').pop();
    const header = `${name} (${Math.round(buffer.length / 1024)} KB)\n`;
    if (ext === 'docx') {
      const text = docxToText(buffer);
      if (text !== null) return { content: [{ type: 'text', text: header + '\n' + truncate(text, maxChars) }] };
    }
    if (ext === 'xlsx' || ext === 'xlsm') {
      const text = xlsxBufferToText(buffer, 500);
      if (text !== null) return { content: [{ type: 'text', text: header + '\n' + truncate(text, maxChars) }] };
    }
    if (ext === 'pdf' || String(meta.data?.contentType ?? '') === 'application/pdf') {
      return pdfToolResult(buffer, { header, name, maxPages, maxChars, saveDir });
    }
    if (ext === 'pptx') {
      const text = pptxToText(buffer);
      if (text !== null) return { content: [{ type: 'text', text: header + '\n' + truncate(text, maxChars) }] };
    }
    if (['txt', 'md', 'csv', 'json', 'log', 'xml', 'al', 'yml', 'yaml', 'html', 'htm'].includes(ext) || String(meta.data?.contentType ?? '').startsWith('text/')) {
      const raw = buffer.toString('utf8');
      return { content: [{ type: 'text', text: header + '\n' + truncate(ext === 'html' || ext === 'htm' ? htmlToText(raw) : raw, maxChars) }] };
    }
    const dir = saveDir || os.tmpdir();
    fs.mkdirSync(dir, { recursive: true });
    const target = path.join(dir, name.replaceAll(/[\\/:*?"<>|]/g, '_'));
    fs.writeFileSync(target, buffer);
    return { content: [{ type: 'text', text: `${header}Saved to ${target} (${meta.data?.contentType || 'unknown type'}).` }] };
  });

  server.registerTool('mail_download_attachment', {
    title: 'Download an original mail attachment',
    description: 'Save the original bytes of one attachment from mail_list_attachments. No conversion: use this when the file itself is needed (spreadsheets, Word documents, archives). Maximum 25 MB; existing local files are never overwritten. Read-only against Microsoft.',
    inputSchema: {
      messageId: z.string(),
      attachmentId: z.string(),
      saveDir: z.string().optional().describe('Local destination directory; defaults to a new temporary directory'),
    },
  }, async ({ messageId, attachmentId, saveDir }) => {
    const base = `/me/messages/${encodeURIComponent(messageId)}/attachments/${encodeURIComponent(attachmentId)}`;
    const meta = await graph.makeRequest(`${base}?$select=id,name,contentType,size`, { sensitive: true });
    if (!meta.success) return toolResult(meta, () => '');
    if (meta.data?.size > MAX_DOWNLOAD_BYTES) return fileError('Attachment too large to download (limit 25 MB).');
    const content = await graph.makeRequest(`${base}/$value`, { raw: true, sensitive: true });
    if (!content.success) return toolResult(content, () => '');
    if (!Buffer.isBuffer(content.data)) return fileError('Download did not return file bytes.');
    if (content.data.length > MAX_DOWNLOAD_BYTES) return fileError('Attachment too large to save (limit 25 MB).');
    // eslint-disable-next-line no-control-regex -- stripping control characters from the file name is the point
    const name = String(meta.data?.name ?? 'attachment').replaceAll(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/[. ]+$/, '') || 'attachment';
    try {
      const dir = saveDir ? path.resolve(saveDir) : fs.mkdtempSync(path.join(os.tmpdir(), 'o365-download-'));
      fs.mkdirSync(dir, { recursive: true });
      const target = path.join(dir, name);
      fs.writeFileSync(target, content.data, { flag: 'wx', mode: 0o600 });
      return { content: [{ type: 'text', text: `Saved original attachment to ${target} (${content.data.length} bytes, ${meta.data?.contentType || 'unknown type'}).` }] };
    } catch (error) {
      return fileError(error.code === 'EEXIST' ? 'Destination already exists; choose a different saveDir. Nothing was overwritten.' : `Could not save attachment (${error.code ?? 'local filesystem error'}).`);
    }
  });

  server.registerTool('mail_list_attachments', {
    title: 'List mail attachments',
    description: 'List attachment names, types and sizes for a message. Does not download content.',
    inputSchema: { messageId: z.string() },
  }, async ({ messageId }) => {
    const result = await graph.getMailAttachments(messageId, { select: 'id,name,contentType,size,isInline' });
    return toolResult(result, (data) => (data?.value ?? [])
      .map((a) => `- ${a.name} (${a.contentType || 'unknown type'}, ${Math.round((a.size || 0) / 1024)} KB${a.isInline ? ', inline' : ''}) id: ${a.id}`)
      .join('\n'));
  });
}

module.exports = { registerMailTools, buildMailFilter, renderMessageLine, LIST_SELECT };
