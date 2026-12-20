const logger = require('electron-log');
const { createHash } = require('node:crypto');
const { z } = require('zod');
const { SharePointTokens } = require('./token');

const REQUEST_TIMEOUT_MS = 30000;
const MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024;
// Columns every list has that say nothing about the item.
const SYSTEM_FIELDS = new Set(['ContentType', 'Attachments', 'Edit', 'LinkTitle', 'LinkTitleNoMenu', 'DocIcon', 'ItemChildCount',
  'FolderChildCount', 'AppAuthor', 'AppEditor', '_UIVersionString', '_ComplianceFlags', '_ComplianceTag', '_ComplianceTagWrittenTime',
  '_ComplianceTagUserId', '_IsRecord', 'ComplianceAssetId', 'SelectTitle', 'ID']);

const quote = (value) => String(value).replaceAll("'", "''");
const fileResource = (serverRelativeUrl) => `web/GetFileByServerRelativePath(decodedurl='${encodeURIComponent(quote(serverRelativeUrl))}')`;
const MENTION = /@\[([^[\]\n]{1,100})\]\(([^()\s@]+@[^()\s@]+\.[^()\s@]+)\)/g;
const MAX_MENTIONS = 20;

/**
 * Comment text with @[Name](email) mentions turned into SharePoint's @mention{n} placeholders.
 * Returns { text, mentions } or { error }.
 */
function parseMentions(text) {
  if (/@mention\{/.test(text)) return { error: 'text contains @mention{, which is reserved: write @[Name](email) for a mention' };
  const mentions = [];
  const out = text.replaceAll(MENTION, (all, name, email) => {
    mentions.push({ name: name.trim(), email });
    return `@mention{${mentions.length - 1}}`;
  });
  if (mentions.length > MAX_MENTIONS) return { error: `at most ${MAX_MENTIONS} mentions` };
  return { text: out, mentions };
}

/**
 * Where a list item lives. `list` is a list form URL (DispForm.aspx?ID=12 or any page
 * under /Lists/<name>/) or a list title with `siteUrl`. Returns { siteUrl, listPath, id }
 * where listPath is the REST segment that selects the list.
 */
function locateItem({ list, id, siteUrl }) {
  let url;
  try { url = new URL(list); } catch { url = null; }
  if (url) {
    if (url.protocol !== 'https:' || !url.hostname.endsWith('.sharepoint.com') || url.username || url.password) throw new Error('list must be an https SharePoint URL');
    const path = decodeURIComponent(url.pathname);
    const at = path.indexOf('/Lists/');
    if (at < 0) throw new Error('list URL has no /Lists/<name>/ segment');
    const name = path.slice(at + '/Lists/'.length).split('/')[0];
    const site = path.slice(0, at);
    const itemId = id ?? Number(url.searchParams.get('ID'));
    if (!Number.isInteger(itemId) || itemId < 1) throw new Error('no item id: pass id or a URL with ?ID=');
    return { siteUrl: `${url.origin}${site}`, listPath: `GetList('${encodeURIComponent(quote(`${site}/Lists/${name}`))}')`, id: itemId };
  }
  if (!siteUrl) throw new Error('siteUrl is needed when list is a title');
  const site = new URL(siteUrl);
  if (site.protocol !== 'https:' || !site.hostname.endsWith('.sharepoint.com')) throw new Error('siteUrl must be an https SharePoint URL');
  if (!Number.isInteger(id) || id < 1) throw new Error('id is needed when list is a title');
  return { siteUrl: `${site.origin}${site.pathname.replace(/\/$/, '')}`, listPath: `lists/getbytitle('${encodeURIComponent(quote(list))}')`, id };
}

const collection = (value) => Array.isArray(value) ? value : value?.results ?? value?.value ?? [];
const more = (page) => page?.['odata.nextLink'] ?? page?.['@odata.nextLink'] ?? page?.__next;

const utcStamp = z.iso.datetime().min(20);
const siteId = z.number().int().positive();
const changeUser = z.object({ Id: siteId, Email: z.string().trim().min(1), Title: z.string().trim().min(1) });
// Project only the RFQ fields, even when SharePoint includes extra metadata.
const changeRow = z.object({
  Id: siteId, Title: z.string().nullish(), Client: z.string().nullish(), State: z.string().nullish(),
  Progress: z.union([z.string(), z.number()]).nullish(), Description: z.string().nullish(),
  AssignedTo0Id: z.array(siteId).nullish(), EditorId: siteId.nullish(), Editor: z.object({ Title: z.string().nullable() }).nullish(),
  Created: utcStamp, Modified: utcStamp,
});
const CHANGE_FIELDS = Object.keys(changeRow.shape).map(field => field === 'Editor' ? 'Editor/Title' : field).join(',');

function changeQuery(modifiedSince, afterId, limit) {
  const time = `datetime'${modifiedSince}'`;
  const filter = afterId === undefined ? `Modified ge ${time}` : `(Modified gt ${time} or (Modified eq ${time} and Id gt ${afterId}))`;
  return `$select=${CHANGE_FIELDS}&$expand=Editor&$orderby=Modified%20asc,Id%20asc&$top=${limit}&$filter=${encodeURIComponent(filter)}`;
}

// Date.parse drops sub-millisecond changes. Validated UTC strings have fixed
// width through the seconds. Ignore only trailing zeroes in their fractions.
function orderStamp(stamp) {
  const [seconds, fraction = ''] = stamp.slice(0, -1).split('.');
  return `${seconds}.${fraction.replace(/0+$/, '')}`;
}

function changesPage(items, user, { siteUrl, modifiedSince, afterId, limit }) {
  const failed = [items, user].find(reply => !reply.success);
  if (failed) {
    const status = Number.isInteger(failed.status) ? ` (HTTP ${failed.status})` : '';
    return { success: false, error: `SharePoint change request failed${status}. Check access in Teams.` };
  }
  const incomplete = { success: false, error: 'Incomplete or unordered SharePoint change page or unknown user' };
  const siteUser = changeUser.safeParse(user.data);
  const page = items.data;
  if (!siteUser.success || !Array.isArray(page?.value) || page.value.length > limit) return incomplete;
  if ([page, user.data].some(data => data.error || data['odata.error'] || (data.truncated !== undefined && data.truncated !== false))) return incomplete;
  if (page.count !== undefined && page.count !== page.value.length) return incomplete;
  const link = more(page);
  if (link != null) {
    const target = typeof link === 'string' && URL.parse(link, siteUrl);
    if (!page.value.length || !target?.search || target.origin !== new URL(siteUrl).origin || target.username || target.password) return incomplete;
  }
  const rows = [];
  const ids = new Set();
  let previous = orderStamp(modifiedSince);
  let previousId = afterId ?? 0;
  for (const item of page.value) {
    const parsed = changeRow.safeParse(item);
    if (!parsed.success) return incomplete;
    const row = parsed.data;
    const modified = orderStamp(row.Modified);
    if (ids.has(row.Id) || orderStamp(row.Created) > modified || modified < previous || (modified === previous && row.Id <= previousId)) return incomplete;
    previous = modified;
    previousId = row.Id;
    ids.add(row.Id);
    rows.push(row);
  }
  const { Id: id, Email: email, Title: name } = siteUser.data;
  // The upstream link signals another page. Never return or follow its URL.
  const next = rows.length === limit || link ? { modifiedSince: rows.at(-1).Modified, afterId: previousId } : null;
  return { success: true, data: { modifiedSince, currentUser: { id, email, name }, rows, next } };
}

function person(p) {
  return { id: String(p?.id ?? p?.Id ?? ''), name: p?.name ?? p?.title ?? '', email: p?.email ?? p?.Email ?? '', login: p?.loginName ?? '' };
}

/** Keep the identity and parent even when SharePoint does not expand a marker. */
function commentRecord(c, parent = '') {
  const mentions = collection(c.mentions).map(person);
  const text = commentText(c);
  return {
    id: String(c.id ?? ''), parent: String(parent || c.parentId || ''), created: c.createdDate ?? '',
    author: person(c.author).name, by: person(c.author), text, mentions,
    unresolved: /@mention\{\d+\}/.test(text), replies: Number(c.replyCount ?? 0),
  };
}

/** Comment text with each @mention{n} placeholder replaced by the person's name. */
function commentText(comment) {
  const mentions = collection(comment.mentions);
  return String(comment.text ?? '').replaceAll(/@mention\{(\d+)\}/g, (all, n) => (mentions[Number(n)]?.name ? `@${mentions[Number(n)].name}` : all));
}

/** Readable columns of an item: display name -> text, system and empty columns left out. */
function itemFields(values, fields) {
  const titles = new Map();
  for (const f of fields) {
    if (f.Hidden || SYSTEM_FIELDS.has(f.InternalName)) continue;
    if (f.FromBaseType && !['Title', 'Created', 'Modified', 'Author', 'Editor'].includes(f.InternalName)) continue;
    titles.set(f.InternalName, f.Title);
  }
  const out = {};
  for (const [key, value] of Object.entries(values ?? {})) {
    const name = key.replaceAll('_x005f_', '_');
    const title = titles.get(name);
    if (!title || value === null || String(value).trim() === '') continue;
    out[title] = String(value);
  }
  return out;
}

/**
 * Read-only access to SharePoint list items (an RFQ, a request), which Graph does not
 * serve with the Teams token. Uses SharePoint REST with a Teams-issued SharePoint token,
 * the same route as meeting transcripts. Every call is a GET.
 */
class ListItemClient {
  #tokens = new SharePointTokens();

  initialize(mainWindow) {
    this.#tokens.initialize(mainWindow);
  }

  async #get(siteUrl, path, { raw = false, post, etag, complete = false } = {}) {
    const controller = new AbortController();
    const timeout = setTimeout(() => controller.abort(), REQUEST_TIMEOUT_MS);
    try {
      const headers = { Accept: 'application/json;odata=nometadata' };
      if (etag) headers['If-Match'] = etag;
      const url = `${siteUrl}/_api/${path}`;
      let response;
      if (post) {
        const origin = new URL(siteUrl).origin;
        const auth = await this.#tokens.get(origin);
        if (!auth.success) return auth;
        headers.Authorization = `Bearer ${auth.token}`;
        headers['Content-Type'] = 'application/json;odata=nometadata';
        response = await fetch(url, { method: 'POST', headers, body: JSON.stringify(post), signal: controller.signal, redirect: 'error' });
        if (response.status === 401) this.#tokens.reject(origin, auth.token);
      } else {
        const read = await this.#tokens.read(url, headers, controller.signal);
        if (!read.success) return read;
        response = read.response;
      }
      if (!response.ok) {
        logger.warn('[SP_LISTS] SharePoint request failed', { status: response.status });
        let message = `HTTP ${response.status}`;
        try { message = JSON.parse(await response.text())?.['odata.error']?.message?.value || message; } catch { /* keep the status */ }
        return { success: false, status: response.status, error: message };
      }
      if (complete && (response.status === 206 || response.headers.has('content-range'))) {
        await response.body?.cancel();
        return { success: false, error: 'Incomplete SharePoint response' };
      }
      if (raw) {
        const returned = response.headers.get('etag');
        if (etag && returned && etag !== returned) return { success: false, error: 'Attachment changed. Refresh the item.' };
        if (Number(response.headers.get('content-length')) > MAX_ATTACHMENT_BYTES) return { success: false, error: 'Attachment too large (limit 25 MB)' };
        return { success: true, data: Buffer.from(await response.arrayBuffer()) };
      }
      return { success: true, data: await response.json() };
    } catch (error) {
      return { success: false, error: error.name === 'AbortError' ? 'Request timed out' : error.message };
    } finally {
      clearTimeout(timeout);
    }
  }

  /** Comments keep their descending id scan because adding a comment leaves Modified unchanged. */
  async getPage({ list, before, modifiedSince, afterId, limit = 50 }) {
    const { siteUrl, listPath } = locateItem({ list, id: 1 });
    if (!Number.isSafeInteger(limit) || limit < 1 || limit > 200 || (before !== undefined && (!Number.isSafeInteger(before) || before < 1))) {
      throw new Error('Invalid list cursor or page size');
    }
    const changes = modifiedSince !== undefined;
    if (changes && /[?#]/.test(siteUrl)) throw new Error('Invalid SharePoint site path');
    if ((changes && (before !== undefined || !utcStamp.safeParse(modifiedSince).success))
        || (afterId !== undefined && (!changes || !siteId.safeParse(afterId).success))) {
      throw new Error('Invalid change cursor. Use modifiedSince in UTC and an optional positive afterId, without before.');
    }
    const filter = before ? `&$filter=Id%20lt%20${before}` : '';
    const query = changes ? changeQuery(modifiedSince, afterId, limit) : `$orderby=Id%20desc&$top=${limit}${filter}`;
    const [items, user] = await Promise.all([
      this.#get(siteUrl, `web/${listPath}/items?${query}`, { complete: changes }),
      this.#get(siteUrl, 'web/currentuser?$select=Id,Email,Title', { complete: changes }),
    ]);
    if (changes) return changesPage(items, user, { siteUrl, modifiedSince, afterId, limit });
    if (!items.success) return items;
    if (!user.success) return user;
    const rows = items.data?.value;
    if (!Array.isArray(rows) || !user.data?.Id || rows.some((r, i) => !Number.isSafeInteger(r.Id) || r.Id < 1 || r.Id >= (i ? rows[i - 1].Id : (before ?? Infinity)))) {
      return { success: false, error: 'Incomplete list page or unknown user' };
    }
    const next = rows.length === limit || more(items.data) ? rows.at(-1)?.Id : null;
    return { success: true, data: { rows, next, currentUser: { id: user.data.Id, email: user.data.Email, name: user.data.Title } } };
  }

  async #comments(siteUrl, item) {
    const path = `${item}/Comments`;
    // SharePoint versions differ in whether mentions and replies need an explicit expansion.
    let page = await this.#get(siteUrl, `${path}?$expand=mentions,replies&$top=100`);
    if ([400, 404].includes(page.status)) page = await this.#get(siteUrl, `${path}?$top=100`);
    const result = [];
    let requests = 0;
    while (page.success && Array.isArray(page.data?.value)) {
      for (const c of page.data.value) {
        const row = commentRecord(c);
        if (!/^\d+$/.test(row.id)) return { success: false, error: 'Comment has no id' };
        result.push(row);
        let replies = collection(c.replies);
        if (row.replies > replies.length) {
          if (++requests > 20) return { success: false, error: 'Reply check incomplete' };
          const reply = await this.#get(siteUrl, `${path}(${row.id})/replies?$top=100`);
          if (!reply.success) return reply;
          replies = collection(reply.data);
          if (more(reply.data) || replies.length < row.replies) return { success: false, error: 'Incomplete replies' };
        }
        for (const r of replies) result.push(commentRecord(r, row.id));
      }
      const next = more(page.data);
      if (!next) return { success: true, data: result.sort((a, b) => String(a.created).localeCompare(String(b.created)) || a.id.localeCompare(b.id)) };
      // Only carry over the query, never the destination of an upstream link.
      if (++requests > 20) return { success: false, error: 'Comment check incomplete' };
      page = await this.#get(siteUrl, path + new URL(next, siteUrl).search);
    }
    return page.success ? { success: false, error: 'Invalid comment page' } : page;
  }

  /** FieldValuesAsText rounds times. The file ETag changes even for a same-name replacement. */
  async getItem(where) {
    const { siteUrl, listPath, id } = locateItem(where);
    const item = `web/${listPath}/items(${id})`;
    const [values, fields, comments, attachments] = await Promise.all([
      this.#get(siteUrl, `${item}/FieldValuesAsText`),
      this.#get(siteUrl, `web/${listPath}/fields?$select=InternalName,Title,Hidden,FromBaseType`),
      this.#comments(siteUrl, item),
      this.#get(siteUrl, `${item}/AttachmentFiles`),
    ]);
    if (!values.success) return values;
    const errors = {};
    if (!fields.success) errors.fields = fields.error;
    if (!comments.success) errors.comments = comments.error;
    if (!attachments.success || !Array.isArray(attachments.data?.value) || more(attachments.data)) errors.attachments = attachments.error || 'Incomplete attachments';
    const data = {
        siteUrl,
        id,
        version: values.data?._UIVersionString ?? values.data?.OData__UIVersionString ?? values.data?.owshiddenversion ?? null,
        fields: itemFields(values.data, fields.data?.value ?? []),
        comments: comments.success ? comments.data : [],
        attachments: (attachments.data?.value ?? []).map((a) => ({ name: a.FileName, serverRelativeUrl: a.ServerRelativeUrl,
          url: new URL(siteUrl).origin + String(a.ServerRelativeUrl).split('/').map(encodeURIComponent).join('/') }))
          .sort((a, b) => a.name.localeCompare(b.name)),
        errors,
    };
    // Only request metadata when reconciling the list. A download is a separate user action.
    for (let i = 0; i < data.attachments.length; i += 4) {
      await Promise.all(data.attachments.slice(i, i + 4).map(async (file) => {
        const info = await this.#get(siteUrl, fileResource(file.serverRelativeUrl) + '?$select=ETag,Length,UniqueId');
        if (!info.success || !info.data?.ETag || !info.data?.UniqueId) {
          file.error = 'Could not confirm this attachment version. Refresh before posting.';
          return;
        }
        file.etag = info.data.ETag;
        file.fileId = info.data.UniqueId;
        file.size = Number(info.data.Length);
      }));
    }
    data.revision = createHash('sha256').update(JSON.stringify(data)).digest('hex');
    return { success: true, data };
  }

  /**
   * Add one comment to a list item. Only the gated send service calls this (app/sendService),
   * never the MCP. `text` holds mentions as @[Name](email).
   */
  async postComment(where, text) {
    const parsed = parseMentions(text);
    if (parsed.error) return { success: false, status: 400, error: parsed.error };
    const { siteUrl, listPath, id } = locateItem(where);
    const payload = parsed.mentions.length ? { text: parsed.text, mentions: parsed.mentions } : { text: parsed.text };
    const result = await this.#get(siteUrl, `web/${listPath}/items(${id})/Comments`, { post: payload });
    if (!result.success) return result;
    return { success: true, data: { id: result.data?.id ?? null, created: result.data?.createdDate ?? null } };
  }

  /** Bytes of one attachment, by its server relative URL from getItem. */
  async getAttachment(siteUrl, serverRelativeUrl, etag) {
    const result = await this.#get(siteUrl, fileResource(serverRelativeUrl) + '/$value', { raw: true, etag });
    if (result.success && result.data.length > MAX_ATTACHMENT_BYTES) return { success: false, error: 'Attachment too large (limit 25 MB)' };
    return result;
  }
}

module.exports = { ListItemClient, locateItem, commentRecord, commentText, itemFields, parseMentions };
