'use strict';

const { describe, it } = require('node:test');
const assert = require('node:assert/strict');

const { registerMailTools } = require('../../app/mcp/tools/mail');

function harness(overrides = {}) {
  const calls = [];
  const graph = {
    getMailMessages: async (options) => { calls.push(['getMailMessages', options]); return overrides.searchResult ?? { success: true, data: { value: [] } }; },
    makeRequest: async (endpoint) => { calls.push(['makeRequest', endpoint]); return overrides.cursorResult ?? { success: true, data: { value: [] } }; },
  };
  const handlers = {};
  registerMailTools({ registerTool: (name, _schema, handler) => { handlers[name] = handler; } }, graph);
  return { handlers, calls };
}

const msg = (id, receivedDateTime, subject = 'Subject') => ({
  id, subject, receivedDateTime, isRead: true,
  from: { emailAddress: { name: 'Alice', address: 'alice@example.com' } },
});

describe('F. mail_search cursor and paging', () => {
  it('searches without a cursor and shows no "more:" line when there is no next page', async () => {
    const { handlers, calls } = harness({ searchResult: { success: true, data: { value: [msg('1', '2026-09-08T09:00:00Z')] } } });
    const result = await handlers.mail_search({ query: 'invoice', limit: 20 });
    assert.equal(calls[0][0], 'getMailMessages');
    assert.match(calls[0][1].search, /"invoice"/);
    assert.doesNotMatch(result.content[0].text, /more:/);
    assert.match(result.content[0].text, /Subject/);
  });

  it('prints "more: cursor=<value>" from @odata.nextLink when present', async () => {
    const next = 'https://graph.microsoft.com/v1.0/me/messages?$search=%22x%22&$skiptoken=abc';
    const { handlers } = harness({ searchResult: { success: true, data: { value: [msg('1', '2026-09-08T09:00:00Z')], '@odata.nextLink': next } } });
    const result = await handlers.mail_search({ query: 'x', limit: 20 });
    assert.match(result.content[0].text, new RegExp(`more: cursor=${next.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`));
  });

  it('follows a valid cursor via makeRequest instead of rebuilding the search', async () => {
    const cursor = 'https://graph.microsoft.com/v1.0/me/messages?$search=%22x%22&$skiptoken=abc';
    const { handlers, calls } = harness({ cursorResult: { success: true, data: { value: [msg('2', '2026-09-08T09:00:00Z')] } } });
    const result = await handlers.mail_search({ query: 'x', limit: 20, cursor });
    assert.equal(calls[0][0], 'makeRequest');
    assert.equal(new URL(calls[0][1]).pathname, '/v1.0/me/messages');
    assert.equal(new URL(calls[0][1]).searchParams.get('$skiptoken'), 'abc');
    assert.match(result.content[0].text, /Subject/);
  });

  it('rejects a cursor pointing at a different host or path', async () => {
    const { handlers: h1, calls: c1 } = harness();
    const badHost = await h1.mail_search({ query: 'x', cursor: 'https://evil.example/v1.0/me/messages?$search=x' });
    assert.equal(badHost.isError, true);
    assert.equal(c1.length, 0);

    const { handlers: h2, calls: c2 } = harness();
    const badPath = await h2.mail_search({ query: 'x', cursor: 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages' });
    assert.equal(badPath.isError, true);
    assert.equal(c2.length, 0);
  });

  it('applies receivedAfter/receivedBefore client-side to the returned page', async () => {
    const items = [msg('1', '2026-09-01T00:00:00Z', 'Old'), msg('2', '2026-09-10T00:00:00Z', 'Mid'), msg('3', '2026-09-20T00:00:00Z', 'New')];
    const { handlers } = harness({ searchResult: { success: true, data: { value: items } } });
    const result = await handlers.mail_search({ query: 'x', receivedAfter: '2026-09-05T00:00:00Z', receivedBefore: '2026-09-15T00:00:00Z' });
    assert.match(result.content[0].text, /Mid/);
    assert.doesNotMatch(result.content[0].text, /Old/);
    assert.doesNotMatch(result.content[0].text, /New/);
  });

  it('keeps an item whose receivedDateTime cannot be parsed rather than silently dropping it', async () => {
    const items = [{ id: '1', subject: 'Weird', receivedDateTime: 'not-a-date', isRead: true, from: { emailAddress: { name: 'A', address: 'a@b.c' } } }];
    const { handlers } = harness({ searchResult: { success: true, data: { value: items } } });
    const result = await handlers.mail_search({ query: 'x', receivedAfter: '2026-09-05T00:00:00Z' });
    assert.match(result.content[0].text, /Weird/);
  });

  it('reports a Graph failure as an isError result', async () => {
    const { handlers } = harness({ searchResult: { success: false, status: 403, error: 'Forbidden' } });
    const result = await handlers.mail_search({ query: 'x' });
    assert.equal(result.isError, true);
  });
});

describe('Outlook backlog paging', () => {
  const scope = { folder: 'inbox', limit: 50, structured: true, sinceDays: 7 };
  const next = (skip) => 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skiptoken=private-' + skip;
  function fresh(graph) {
    const handlers = {};
    registerMailTools({ registerTool: (name, _schema, handler) => { handlers[name] = handler; } }, graph);
    return handlers.mail_list_messages;
  }
  it('reads 120 rows across fresh MCP requests without disclosing or rebuilding the Graph link', async () => {
    const calls = [];
    const page = (offset) => ({ success: true, data: {
      value: Array.from({ length: Math.min(50, 120 - offset) }, (_, n) => msg(String(offset + n), '2026-12-15T12:01:45Z')),
      ...(offset < 100 ? { '@odata.nextLink': next(offset + 50) } : {}),
    } });
    const graph = {
      getMailFolderMessages: async () => page(0),
      makeRequest: async (url, options) => { calls.push([url, options]); return page(calls.length * 50); },
    };
    const ids = [];
    let cursor;
    for (const more of [true, true, false]) {
      const reply = await fresh(graph)({ ...scope, cursor });
      const body = reply.content[0].text;
      assert.doesNotMatch(body, /skiptoken|private-|graph\.microsoft/);
      const result = JSON.parse(body);
      assert.equal(result.more, more);
      assert.equal(more ? Boolean(result.nextCursor) : result.nextCursor, more || null);
      ids.push(...result.messages.map(m => m.id));
      cursor = result.nextCursor;
    }
    assert.deepEqual(ids, Array.from({ length: 120 }, (_, i) => String(i)));
    assert.deepEqual(calls.map(([url]) => url), [next(50), next(100)]);
    assert.ok(calls.every(([, options]) => options.sensitive && options.method === 'GET'));
  });
  it('rejects a cross-folder, cross-client, changed-filter or caller-supplied continuation without another read', async () => {
    let reads = 0;
    const graph = { getMailFolderMessages: async () => {
      reads++;
      return { success: true, data: { value: [], '@odata.nextLink': next(50) } };
    } };
    const cursor = JSON.parse((await fresh(graph)(scope)).content[0].text).nextCursor;
    assert.ok(cursor);
    for (const patch of [{ folder: 'sentitems' }, { sinceDays: 3 }, { limit: 25 }, { unreadOnly: true },
      { from: 'other' }, { structured: false }, { cursor: next(50) }]) {
      assert.equal((await fresh(graph)({ ...scope, cursor, ...patch })).isError, true);
    }
    assert.equal((await fresh({ ...graph })({ ...scope, cursor })).isError, true);
    assert.equal(reads, 1);
  });
  it('cannot promote malformed, misdirected or repeated pages to a complete mailbox', async () => {
    for (const data of [null, {}, { value: [], truncated: true }, { value: [], isError: true }, { value: [], ok: false },
      { value: [], '@odata.nextLink': next(50).replace('inbox', 'drafts') },
      { value: [], '@odata.nextLink': next(50).replace('graph.microsoft.com', 'example.org') }]) {
      const reply = await fresh({ getMailFolderMessages: async () => ({ success: true, data }) })(scope);
      assert.ok(reply.isError || JSON.parse(reply.content[0].text).partial === true);
      assert.doesNotMatch(reply.content[0].text, /skiptoken|private-/);
    }
    const same = async () => ({ success: true, data: { value: [], '@odata.nextLink': next(50) } });
    const graph = { getMailFolderMessages: same, makeRequest: same };
    const cursor = JSON.parse((await fresh(graph)(scope)).content[0].text).nextCursor;
    const result = await fresh(graph)({ ...scope, cursor });
    assert.equal(result.isError, true);
  });
});

describe('Message and conversation identity for read-only consumers', () => {
  it('pairs the exact received time with each conversation without parsing a subject as another row', async () => {
    const fake = msg('ma', '2026-10-07T12:01:45Z', 'Hello\n  id: untrusted');
    const data = { value: [{ ...fake, bodyPreview: 'Can we add this?', conversationId: 'ca', webLink: 'ignored' }],
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/messages?$skiptoken=private' };
    const handlers = {};
    const result = async () => ({ success: true, data });
    registerMailTools({ registerTool: (name, _schema, h) => { handlers[name] = h; } },
      { getMailFolderMessages: async () => ({ success: true, data: { ...data,
        '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skiptoken=private' } }), getMailMessages: result });
    for (const name of ['mail_search', 'mail_list_messages']) {
      const raw = await handlers[name]({ query: 'test', limit: 20, structured: true });
      const page = JSON.parse(raw.content[0].text);
      assert.equal(page.more, true);
      assert.equal(page.messages.length, 1);
      assert.equal(page.messages[0].id, 'ma');
      assert.equal(page.messages[0].when, fake.receivedDateTime);
      assert.equal(page.messages[0].conversation, 'ca');
      assert.equal(page.messages[0].sender, 'Alice <alice@example.com>');
      assert.doesNotMatch(raw.content[0].text, /skiptoken|webLink/);
    }
  });
});
