const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { locateItem, commentText, commentRecord, itemFields, parseMentions } = require('../../app/sharePoint/listItems');
const { registerListTools } = require('../../app/mcp/tools/lists');
const { ListItemClient } = require('../../app/sharePoint/listItems');
const { SharePointTokens } = require('../../app/sharePoint/token');

function signedClient(Client = ListItemClient) {
  const renewals = [];
  const client = new Client({});
  client.initialize({ webContents: { executeJavaScript: async (source) => {
    const renewed = source.includes('forceRenew: true');
    renewals.push(renewed);
    return { success: true, token: renewed ? 'fresh' : 'old', expiry: new Date(Date.now() + 3600000) };
  } } });
  return { client, renewals };
}

test('parallel list reads recover one rejected session and retain the replacement', async (t) => {
  const { client, renewals } = signedClient();
  let attempts = 0;
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    attempts++;
    assert.equal(options.method, 'GET');
    if (options.headers.Authorization === 'Bearer old') {
      if (url.includes('currentuser')) await new Promise((resolve) => setImmediate(resolve));
      return new Response('', { status: 401 });
    }
    assert.equal(options.headers.Authorization, 'Bearer fresh');
    return Response.json(url.includes('currentuser') ? { Id: 1 } : { value: [{ Id: 8 }] });
  });
  const args = { list: RFQ, limit: 2 };
  assert.equal((await client.getPage(args)).success, true);
  assert.equal((await client.getPage(args)).success, true);
  assert.deepEqual(renewals, [false, true]);
  assert.equal(attempts, 6);
});

test('each SharePoint host refreshes before expiry, including a provider reporting epoch seconds', async (t) => {
  let now = 1800000000000;
  t.mock.method(Date, 'now', () => now);
  const calls = [];
  const tokens = new SharePointTokens();
  tokens.initialize({ webContents: { executeJavaScript: async (source) => {
    calls.push(source.includes('forceRenew: true'));
    return { success: true, token: String(calls.length), expiry: String(now / 1000 + 3600) };
  } } });
  const a = 'https://a.sharepoint.com';
  const b = 'https://a-my.sharepoint.com';
  assert.equal((await tokens.get(a)).token, '1');
  now += 45 * 60 * 1000;
  assert.equal((await tokens.get(a)).token, '1');
  assert.equal((await tokens.get(b)).token, '2');
  now += 12 * 60 * 1000;
  assert.equal((await tokens.get(a)).token, '3');
  assert.equal((await tokens.get(b)).token, '2');
  tokens.reject(a, '1');
  assert.equal((await tokens.get(a)).token, '3');
  assert.deepEqual(calls, [false, false, true]);
});

test('failed renewal exposes no provider detail and does not cache the rejected session', async (t) => {
  let attempts = 0;
  const client = new ListItemClient();
  client.initialize({ webContents: { executeJavaScript: async () => {
    attempts++;
    if (attempts === 2) throw new Error('private provider detail');
    return { success: true, token: attempts === 1 ? 'expired' : 'fresh' };
  } } });
  t.mock.method(globalThis, 'fetch', async (_url, options) =>
    options.headers.Authorization === 'Bearer expired' ? new Response('', { status: 401 }) : new Response('opened'));
  const read = () => client.getAttachment('https://t.sharepoint.com/sites/demo', '/sites/demo/example.docx');
  const first = await read();
  assert.equal(first.success, false);
  assert.doesNotMatch(first.error, /private provider/);
  assert.equal((await read()).success, true);
  assert.equal(attempts, 3);
});

test('a rejected attachment read retries once with its ETag and a denied read never retries', async (t) => {
  for (const status of [401, 403]) {
    const { client, renewals } = signedClient();
    const fetchMock = t.mock.method(globalThis, 'fetch', async (_url, options) => {
      assert.equal(options.headers['If-Match'], '"v2"');
      return new Response('', { status });
    });
    const result = await client.getAttachment('https://t.sharepoint.com/sites/a', '/sites/a/spec', '"v2"');
    assert.equal(result.status, status);
    assert.equal(fetchMock.mock.callCount(), status === 401 ? 2 : 1);
    assert.deepEqual(renewals, status === 401 ? [false, true] : [false]);
    fetchMock.mock.restore();
  }
});

test('a rejected comment is never sent again, even if the next read renews the session', async (t) => {
  const { client, renewals } = signedClient();
  const methods = [];
  t.mock.method(globalThis, 'fetch', async (_url, options) => {
    methods.push(options.method);
    return options.method === 'POST' ? new Response('', { status: 401 }) : new Response('contents');
  });
  const result = await client.postComment({ list: RFQ }, 'Test only');
  assert.equal(result.status, 401);
  assert.deepEqual(renewals, [false]);
  const file = await client.getAttachment('https://example.sharepoint.com/sites/demo', '/sites/demo/example.docx');
  assert.equal(file.success, true);
  assert.deepEqual(renewals, [false, true]);
  assert.deepEqual(methods, ['POST', 'GET']);
});

test('recording reads use the same single retry for their own SharePoint origin', async (t) => {
  const { TranscriptClient } = require('../../app/chatService/transcripts');
  const { client, renewals } = signedClient(TranscriptClient);
  t.mock.method(globalThis, 'fetch', async (_url, options) => {
    assert.equal(options.method, 'GET');
    return options.headers.Authorization === 'Bearer old' ? new Response('', { status: 401 }) : Response.json({ value: [] });
  });
  const recordings = await client.listTranscripts({ siteUrl: 'https://t-my.sharepoint.com/personal/user', driveId: 'D', itemId: 'I' });
  assert.equal(recordings.success, true);
  assert.deepEqual(renewals, [false, true]);
});

test('a same-name replacement changes the review and a stale download fails', async (t) => {
  let etag = '"file-1"';
  t.mock.method(SharePointTokens.prototype, 'get', async () => ({ success: true, token: 'fixture' }));
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    if (url.endsWith('/FieldValuesAsText')) return Response.json({ _UIVersionString: '3.0' });
    if (url.endsWith('/AttachmentFiles')) return Response.json({ value: [{ FileName: 'spec.docx', ServerRelativeUrl: '/sites/a/Lists/R/Attachments/1/spec.docx' }] });
    if (url.endsWith('/$value')) {
      assert.equal(options.headers['If-Match'], '"file-1"');
      return new Response('replacement', { headers: { ETag: etag } });
    }
    if (url.includes('GetFileByServerRelativePath')) return Response.json({ ETag: etag, UniqueId: 'file', Length: '25' });
    return Response.json({ value: [] });
  });
  const client = new ListItemClient();
  const where = { list: 'https://t.sharepoint.com/sites/a/Lists/R/DispForm.aspx?ID=1' };
  const old = (await client.getItem(where)).data;
  assert.equal(old.version, '3.0');
  assert.equal(old.attachments[0].etag, etag);
  etag = '"file-2"';
  const fresh = (await client.getItem(where)).data;
  assert.notEqual(fresh.revision, old.revision);
  const file = old.attachments[0];
  assert.equal((await client.getAttachment(old.siteUrl, file.serverRelativeUrl, file.etag)).success, false);
});

const RFQ = 'https://example.sharepoint.com/sites/Requests/Lists/RFQs/DispForm.aspx?ID=1193&commentId=3&e=x';

const LIST = 'https://example.sharepoint.com/sites/Requests/Lists/RFQs/AllItems.aspx?view=mine';
const SINCE = '2026-12-01T09:00:00.1234567Z';
const ME = { Id: 7, Title: 'Test user', Email: 'user@example.test' };
const change = (Id, Modified = SINCE) => ({
  Id, Title: 'Test request', Client: null, State: 'Open', Progress: null, Description: 'Fixture',
  AssignedTo0Id: [7, 29], EditorId: 21, Editor: { Title: 'Editor' }, Created: '2026-01-02T09:00:00Z', Modified,
});

test('list changes include the boundary, page ties by Id and keep exact UTC precision', async (t) => {
  const { client } = signedClient();
  const requests = [];
  const pages = [
    { value: [{ ...change(2), Other: 'omitted', Editor: { Title: 'Editor', Email: 'omitted' } }, change(8)] },
    { value: [change(13), change(1, '2026-12-01T09:00:00.1234568Z')] },
    { value: [] },
  ];
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    requests.push({ url: new URL(url), method: options.method });
    return Response.json(url.includes('currentuser') ? ME : pages.shift());
  });
  const first = await client.getPage({ list: LIST, limit: 2, modifiedSince: SINCE, filter: 'should never reach SharePoint' });
  assert.deepEqual(first, { success: true, data: { modifiedSince: SINCE,
    currentUser: { id: 7, email: ME.Email, name: ME.Title }, rows: [change(2), change(8)], next: { modifiedSince: SINCE, afterId: 8 } } });
  const second = await client.getPage({ list: LIST, limit: 2, ...first.data.next });
  assert.deepEqual(second.data.rows, [change(13), change(1, '2026-12-01T09:00:00.1234568Z')]);
  assert.deepEqual(second.data.next, { modifiedSince: '2026-12-01T09:00:00.1234568Z', afterId: 1 });
  const last = await client.getPage({ list: LIST, limit: 200, ...second.data.next });
  assert.equal(last.data.modifiedSince, second.data.next.modifiedSince);
  assert.deepEqual(last.data.rows, []);
  assert.equal(last.data.next, null);
  assert.equal(requests.length, 6);
  assert.ok(requests.every(({ url, method }) => method === 'GET' && url.origin === new URL(LIST).origin));
  const queries = requests.filter(({ url }) => url.pathname.endsWith('/items')).map(({ url }) => url.searchParams);
  assert.equal(queries.length, 3);
  assert.equal(queries[0].get('$filter'), `Modified ge datetime'${SINCE}'`);
  assert.equal(queries[1].get('$filter'), `(Modified gt datetime'${SINCE}' or (Modified eq datetime'${SINCE}' and Id gt 8))`);
  assert.equal(queries[2].get('$top'), '200');
  for (const params of queries) {
    assert.deepEqual([...params.keys()].sort(), ['$expand', '$filter', '$orderby', '$select', '$top']);
    assert.equal(params.get('$orderby'), 'Modified asc,Id asc');
    assert.equal(params.get('$expand'), 'Editor');
    assert.equal(params.get('$select'), 'Id,Title,Client,State,Progress,Description,AssignedTo0Id,EditorId,Editor/Title,Created,Modified');
  }
});

test('list changes reject mixed or malformed cursors before contacting SharePoint', async (t) => {
  const { client, renewals } = signedClient();
  const calls = t.mock.method(globalThis, 'fetch', async () => Response.json({ value: [] }));
  for (const args of [
    { afterId: 3 }, { modifiedSince: SINCE, before: 4 }, { modifiedSince: SINCE, before: 4, afterId: 8 },
    ...[0, -1, 1.5, '4', true, null, Number.MAX_SAFE_INTEGER + 1].map(afterId => ({ modifiedSince: SINCE, afterId })),
    ...[null, 0, '', '2026-12-01', '2026-02-29T12:00:00Z', '2026-12-01T12:00Z', '2026-12-01T12:00:00+01:00',
      '2026-12-01T12:00:00', '2026-12-01T24:00:00Z', `${SINCE}' or Id gt 1`].map(modifiedSince => ({ modifiedSince })),
    { modifiedSince: SINCE, limit: 0 }, { modifiedSince: SINCE, limit: 201 },
  ]) {
    await assert.rejects(client.getPage({ list: LIST, ...args }), /cursor|modifiedSince|page size/i);
  }
  await assert.rejects(client.getPage({ list: LIST.replace('Requests', 'Requests%3Fview=other'), modifiedSince: SINCE }), /site path/i);
  assert.deepEqual(renewals, []);
  assert.equal(calls.mock.callCount(), 0);
});

test('list changes read 401 simultaneous edits in three bounded pages without losing a tie', async (t) => {
  const { client, renewals } = signedClient();
  const rows = Array.from({ length: 401 }, (_, index) => change(index + 1));
  const queries = [];
  t.mock.method(globalThis, 'fetch', async url => {
    if (url.includes('currentuser')) return Response.json(ME);
    const params = new URL(url).searchParams;
    const after = Number(params.get('$filter').match(/Id gt (\d+)/)?.[1] ?? 0);
    const size = Number(params.get('$top'));
    queries.push([after, size]);
    return Response.json({ value: rows.slice(after, after + size) });
  });
  const read = [];
  let cursor = { modifiedSince: SINCE };
  for (let page = 0; page < 3; page++) {
    const result = await client.getPage({ list: LIST, limit: 200, ...cursor });
    assert.equal(result.success, true);
    read.push(...result.data.rows.map(row => row.Id));
    cursor = result.data.next;
  }
  assert.deepEqual(read, rows.map(row => row.Id));
  assert.deepEqual(queries, [[0, 200], [200, 200], [400, 200]]);
  assert.equal(cursor, null);
  assert.deepEqual(renewals, [false]);
});

test('list changes reject missing identities, unordered or truncated pages and stalled continuations', async (t) => {
  const { client } = signedClient();
  let user = ME;
  let page;
  t.mock.method(globalThis, 'fetch', async url => Response.json(url.includes('currentuser') ? user : page));
  const read = () => client.getPage({ list: LIST, modifiedSince: SINCE, afterId: 5, limit: 2 });
  for (page of [
    {}, { value: null }, { value: [null] }, { value: [{ Id: 9 }] }, { value: [change(0)] }, { value: [change('9')] },
    { value: [change(6, 'yesterday')] }, { value: [change(6, '2026-12-01T09:00:00.1234566Z')] },
    { value: [change(5, '2026-12-01T09:00:00.12345670Z')] }, { value: [change(4)] },
    { value: [change(8), change(7)] }, { value: [change(7), change(7)] },
    { value: [change(7, '2026-12-02T09:00:00Z'), change(8)] }, { value: [change(7), change(7, '2026-12-02T09:00:00Z')] },
    { value: [{ ...change(7), AssignedTo0Id: ['7'] }] }, { value: [{ ...change(7), EditorId: -2 }] },
    { value: [{ ...change(7), Created: 'not a timestamp' }] }, { value: [change(8)], error: { code: 403 } },
    { value: [{ ...change(7), Created: undefined }] }, { value: [{ ...change(7), Created: '2026-12-02T09:00:00Z' }] },
    { value: [change(6)], count: 2 }, { value: [change(6)], 'odata.nextLink': 'not a link' },
    { value: [change(6)], 'odata.nextLink': 'https://outside.invalid/next?$skiptoken=1' },
    { value: [change(6), change(7), change(8)] }, { value: [change(6)], truncated: true },
    { value: [], 'odata.nextLink': LIST }, { value: [change(6)], '@odata.nextLink': true },
  ]) {
    assert.equal((await read()).success, false);
  }
  page = { value: [change(6)] };
  for (user of [{}, { ...ME, Id: -1 }, { ...ME, Id: '7' }, { ...ME, Id: 1.25 }, { ...ME, Id: 0 },
    { ...ME, Email: ' ' }, { ...ME, Title: null }, { ...ME, truncated: true }, { ...ME, error: { code: 401 } }]) {
    assert.equal((await read()).success, false);
  }
});

test('list changes use the existing MCP tool and leave descending comment scans intact', async (t) => {
  const { McpServer } = require('@modelcontextprotocol/sdk/server/mcp.js');
  const { Client } = require('@modelcontextprotocol/sdk/client/index.js');
  const { InMemoryTransport } = require('@modelcontextprotocol/sdk/inMemory.js');
  const { client: lists } = signedClient();
  const calls = [];
  t.mock.method(globalThis, 'fetch', async url => {
    if (url.includes('currentuser')) return Response.json(ME);
    const query = new URL(url).searchParams;
    calls.push(query);
    if (query.get('$orderby') === 'Id desc') return Response.json({ value: [{ Id: 9, Attachments: true }, { Id: 2 }] });
    return Response.json({ value: [change(8)], 'odata.nextLink': `${LIST}&$skiptoken=private` });
  });
  const server = new McpServer({ name: 'lists', version: '1' });
  registerListTools(server, lists);
  const client = new Client({ name: 'unit', version: '1' });
  const [reader, writer] = InMemoryTransport.createLinkedPair();
  await server.connect(writer);
  await client.connect(reader);
  t.after(async () => { await client.close(); await server.close(); });
  const name = 'sharepoint_list_items';
  const tool = (await client.listTools()).tools.find(item => item.name === name);
  assert.equal(tool.annotations.readOnlyHint, true);
  assert.deepEqual(Object.keys(tool.inputSchema.properties).sort(), ['afterId', 'before', 'limit', 'list', 'modifiedSince']);
  const call = args => client.callTool({ name, arguments: { list: LIST, ...args } });
  const old = JSON.parse((await call({ before: 10, limit: 2 })).content[0].text);
  assert.deepEqual(old, { rows: [{ Id: 9, Attachments: true }, { Id: 2 }], next: 2, currentUser: { id: ME.Id, email: ME.Email, name: ME.Title } });
  assert.equal(calls[0].get('$filter'), 'Id lt 10');
  assert.equal(calls[0].has('$select'), false);
  for (const bad of [{ modifiedSince: SINCE, before: 10 }, { afterId: 1 }, { modifiedSince: SINCE, afterId: -1 },
    { modifiedSince: '2026-12-01T12:00:00+00:00' }, { modifiedSince: SINCE, limit: 201 }]) {
    assert.equal((await call(bad)).isError, true);
  }
  assert.equal(calls.length, 1);
  const result = await call({ modifiedSince: SINCE, afterId: 7 });
  assert.equal(calls.length, 2);
  assert.equal(calls[1].get('$top'), '50');
  assert.match(calls[1].get('$filter'), /Id gt 7/);
  assert.doesNotMatch(result.content[0].text, /skiptoken|private/);
  assert.deepEqual(JSON.parse(result.content[0].text), { modifiedSince: SINCE, currentUser: { id: 7, email: ME.Email, name: ME.Title },
    rows: [change(8)], next: { modifiedSince: SINCE, afterId: 8 } });
});

test('list changes fail closed on partial HTTP responses and keep credentials and upstream errors private', async (t) => {
  const { client } = signedClient();
  const warnings = t.mock.method(require('electron-log'), 'warn', () => {});
  let reply;
  let failUser = false;
  t.mock.method(globalThis, 'fetch', async url => {
    const user = url.includes('currentuser');
    const normal = user ? ME : { value: [change(7)] };
    return user === failUser ? reply(normal) : Response.json(normal);
  });
  for (failUser of [false, true]) {
    for (reply of [
      data => Response.json(data, { status: 206 }),
      data => Response.json(data, { headers: { 'Content-Range': 'bytes 0-99/199' } }),
      () => Response.json({ 'odata.error': { message: { value: 'private test detail' } } }, { status: 403 }),
      () => new Response('malformed response containing private test detail'),
      () => { throw new Error('private test detail'); },
    ]) {
      const result = await client.getPage({ list: LIST, modifiedSince: SINCE });
      assert.equal(result.success, false);
      assert.doesNotMatch(JSON.stringify(result), /private test detail|user@example|Bearer|Fixture/);
    }
  }
  assert.deepEqual(warnings.mock.calls.map(c => c.arguments), Array(2).fill(['[SP_LISTS] SharePoint request failed', { status: 403 }]));
});

test('list reader keeps reply ids, identities, unresolved markers and structured cursors', async () => {
  const reply = commentRecord({ id: 3, text: '@mention{0} and @mention{1}', mentions: { results: [{ name: 'Brad', email: 'b@example.org', id: 2 }] } }, '1');
  assert.equal(reply.parent, '1');
  assert.equal(reply.mentions[0].email, 'b@example.org');
  assert.equal(reply.text, '@Brad and @mention{1}');
  assert.equal(reply.unresolved, true);
  const tools = {};
  const sample = { comments: [reply], attachments: [], revision: 'a'.repeat(64) };
  registerListTools({ registerTool: (n, s, h) => { tools[n] = h; } }, {
    getPage: async ({ before }) => ({ success: true, data: { next: before - 5 } }),
    getItem: async () => ({ success: true, data: sample }),
  });
  assert.deepEqual(JSON.parse((await tools.sharepoint_list_items({ list: RFQ, before: 50 })).content[0].text), { next: 45 });
  assert.deepEqual(JSON.parse((await tools.sharepoint_list_item({ list: RFQ, structured: true })).content[0].text), sample);
});

test('a DispForm URL gives the site, the list by server path and the id', () => {
  assert.deepEqual(locateItem({ list: RFQ }), {
    siteUrl: 'https://example.sharepoint.com/sites/Requests',
    listPath: `GetList('${encodeURIComponent('/sites/Requests/Lists/RFQs')}')`,
    id: 1193,
  });
  assert.equal(locateItem({ list: RFQ, id: 7 }).id, 7);
});

test('a title needs siteUrl and id, and only SharePoint https URLs are accepted', () => {
  assert.equal(locateItem({ list: "Bob's list", id: 2, siteUrl: 'https://t.sharepoint.com/sites/a/' }).listPath, `lists/getbytitle('${encodeURIComponent("Bob''s list")}')`);
  assert.throws(() => locateItem({ list: 'RFQs', id: 2 }), /siteUrl/);
  assert.throws(() => locateItem({ list: 'https://evil.example/Lists/RFQs/DispForm.aspx?ID=1' }), /SharePoint/);
  assert.throws(() => locateItem({ list: 'https://t.sharepoint.com/sites/a/Shared%20Documents/x.docx' }), /Lists/);
  assert.throws(() => locateItem({ list: 'https://t.sharepoint.com/sites/a/Lists/RFQs/AllItems.aspx' }), /item id/);
});

test('mentions are named and readable columns keep their display names', () => {
  assert.equal(commentText({ text: '@mention{0} can you look?', mentions: [{ name: 'Brad Fullwood' }] }), '@Brad Fullwood can you look?');
  const fields = [
    { InternalName: 'Title', Title: 'Title', FromBaseType: true },
    { InternalName: 'Customer_x0020_Name', Title: 'Customer Name' },
    { InternalName: 'ContentType', Title: 'Content Type', FromBaseType: true },
    { InternalName: 'Secret', Title: 'Secret', Hidden: true },
    { InternalName: 'Empty', Title: 'Empty' },
  ];
  assert.deepEqual(itemFields({ Title: 'RITM1', Customer_x005f_x0020_Name: 'Acme', ContentType: 'Item', Secret: 's', Empty: ' ' }, fields), { Title: 'RITM1', 'Customer Name': 'Acme' });
});

test('the tool renders columns, comments and attachments and saves attachments without overwriting', async () => {
  let handler;
  const lists = {
    getItem: async () => ({ success: true, data: { siteUrl: 'https://t.sharepoint.com/sites/a', id: 1, fields: { Title: 'RFQ', Description: 'line 1\nline 2' },
      comments: [{ author: 'Lena Sample', created: '2026-12-16T12:02:00Z', text: '@Brad can you look?', replies: 0 }],
      attachments: [{ name: 'spec.docx', serverRelativeUrl: '/sites/a/Lists/R/Attachments/1/spec.docx' }], errors: {} } }),
    getAttachment: async () => ({ success: true, data: Buffer.from('bytes') }),
  };
  registerListTools({ registerTool: (n, s, h) => { handler = h; } }, lists);
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'list-test-'));
  const text = (await handler({ list: RFQ, download: true, saveDir: dir })).content[0].text;
  assert.match(text, /- Title: RFQ/);
  assert.match(text, /Lena Sample: @Brad can you look\?/);
  assert.equal(fs.readFileSync(path.join(dir, 'spec.docx'), 'utf8'), 'bytes');
  const again = (await handler({ list: RFQ, download: true, saveDir: dir })).content[0].text;
  assert.match(again, /not overwritten/);
  lists.getItem = async (where) => require('../../app/sharePoint/listItems').locateItem(where);
  const bad = await handler({ list: 'https://evil.example/Lists/R/DispForm.aspx?ID=1' });
  assert.equal(bad.isError, true);
});

test('@[Name](email) mentions become placeholders, and a literal placeholder is refused', () => {
  assert.deepEqual(parseMentions('@[Grace Example](g@a.co) @[Lena Sample](l@a.co) 1 day'), {
    text: '@mention{0} @mention{1} 1 day', mentions: [{ name: 'Grace Example', email: 'g@a.co' }, { name: 'Lena Sample', email: 'l@a.co' }],
  });
  assert.deepEqual(parseMentions('no mentions'), { text: 'no mentions', mentions: [] });
  assert.match(parseMentions('@mention{0} hi').error, /reserved/);
});
