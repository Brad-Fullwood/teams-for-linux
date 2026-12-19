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
