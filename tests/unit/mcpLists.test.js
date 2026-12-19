const { test } = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { locateItem, commentText, commentRecord, itemFields, parseMentions } = require('../../app/sharePoint/listItems');
const { registerListTools } = require('../../app/mcp/tools/lists');
const { ListItemClient } = require('../../app/sharePoint/listItems');
const { SharePointTokens } = require('../../app/sharePoint/token');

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
