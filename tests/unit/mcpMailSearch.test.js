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

describe('Structured mail search', () => {
  const scope = { query: 'assignment', limit: 2, structured: true, receivedAfter: '2026-12-01T00:00:00Z', receivedBefore: '2026-12-31T00:00:00Z' };
  const next = n => 'https://graph.microsoft.com/v1.0/me/messages?$search=%22assignment%22&$top=2&$skiptoken=private-' + n;
  const page = (value, link) => ({ success: true, data: { value, '@odata.nextLink': link } });
  function fresh(graph, patch = {}) {
    const handlers = {};
    registerMailTools({ registerTool: (name, _schema, handler) => { handlers[name] = handler; } }, graph);
    return handlers.mail_search({ ...scope, ...patch });
  }
  function body(reply) {
    assert.doesNotMatch(reply.content[0].text, /skiptoken|private-|graph\.microsoft/);
    return JSON.parse(reply.content[0].text);
  }
  it('keeps a search at the Graph ceiling partial even when local date filters hide every row', async () => {
    for (const count of [999, 1000]) {
      let read = 0;
      const fetchPage = async () => {
        const size = Math.min(count - read, 50);
        const rows = Array.from({ length: size }, () => msg(String(++read), '2026-01-01T00:00:00Z'));
        return page(rows, read < count ? next(read).replace('$top=2', '$top=50') : undefined);
      };
      const graph = { getMailMessages: fetchPage, makeRequest: fetchPage };
      let result;
      do {
        result = body(await fresh(graph, { limit: 50, cursor: result?.nextCursor }));
        assert.deepEqual(result.messages, []);
      } while (result.nextCursor);
      assert.equal(read, count);
      assert.equal(result.more, count === 1000);
      assert.equal(result.nextCursor, null);
    }
  });
  it('pages filtered mail search through an empty page and reapplies both bounds on the next request', async () => {
    const calls = [];
    const graph = {
      getMailMessages: async options => {
        assert.equal(options.search, '"assignment"');
        assert.equal(options.top, 2);
        return page([msg('old', '2026-11-30T23:59:59Z')], next(1));
      },
      makeRequest: async (url, options) => {
        calls.push([url, options]);
        return calls.length === 1
          ? page([msg('start', scope.receivedAfter), msg('end', scope.receivedBefore)], next(2))
          : page([msg('last', '2026-12-15T12:30:00Z')]);
      },
    };
    let cursor;
    for (const [expected, more] of [[[], true], [['start'], true], [['last'], false]]) {
      const result = body(await fresh(graph, { cursor }));
      assert.deepEqual(result.messages.map(m => m.id), expected);
      assert.equal(result.more, more);
      if (more) assert.match(result.nextCursor, /^page-/);
      else assert.equal(result.nextCursor, null);
      cursor = result.nextCursor;
    }
    assert.deepEqual(calls.map(([url]) => url), [next(1), next(2)]);
    assert.ok(calls.every(([, options]) => options.sensitive && options.method === 'GET'));
  });
  it('binds single-use cursors to the client, query, limit and both bounds before any read', async () => {
    let reads = 0;
    const graph = {
      getMailMessages: async () => { reads++; return page([], next(1)); },
      makeRequest: async () => { reads++; return page([]); },
    };
    const cursor = body(await fresh(graph)).nextCursor;
    assert.ok(cursor);
    for (const patch of [{ query: 'other' }, { limit: 3 }, { receivedAfter: undefined }, { receivedBefore: '2026-12-21' },
      { structured: false }, { cursor: '' }, { cursor: next(1) }, { cursor: 'page-forged' }]) {
      assert.equal((await fresh(graph, { cursor, ...patch })).isError, true);
    }
    assert.equal((await fresh({ ...graph }, { cursor })).isError, true);
    assert.equal(reads, 1);
    const replies = await Promise.all([fresh(graph, { cursor }), fresh(graph, { cursor })]);
    assert.equal(replies.filter(r => r.isError).length, 1);
    assert.equal((await fresh(graph, { cursor })).isError, true);
    assert.equal(reads, 2);
  });
  it('keeps a quoted assignment phrase intact across encoded Graph pages and separate tool requests', async () => {
    const query = '"You have been assigned to Activity"';
    const args = { query, limit: 50, receivedAfter: undefined, receivedBefore: undefined };
    const search = '"\\"You have been assigned to Activity\\""';
    const link = 'https://graph.microsoft.com/v1.0/me/messages?' + new URLSearchParams({ $top: 50, $search: search, $skiptoken: 'a+b/c=' });
    const graph = {
      getMailMessages: async options => {
        assert.equal(options.search, search);
        assert.equal(options.top, 50);
        return page([], link);
      },
      makeRequest: async url => {
        assert.equal(url, link);
        return page([msg('notice', '2026-12-08T14:00:00Z')]);
      },
    };
    const { nextCursor } = body(await fresh(graph, args));
    const result = body(await fresh(graph, { ...args, cursor: nextCursor }));
    assert.equal(result.messages[0].id, 'notice');
    assert.equal(result.nextCursor, null);
  });
  it('rejects malformed pages and unsafe search links without disclosing or requesting them', async () => {
    const malformed = [null, {}, { value: [], more: true }, { value: [], partial: true }, { value: [], truncated: true },
      { value: [null] }, { value: Array(3).fill(msg('old', '2026-11-30')) }];
    for (const link of [next(1).replace('graph.microsoft.com', 'example.org'), next(1).replace('me/messages', 'me/events'),
      next(1).replace('assignment', 'other'), next(1).replace('$top=2', '$top=3'), next(1) + '&$search=other',
      next(1).split('&$skiptoken')[0], next(1).replace('private-1', ''), next(1).replace('https://', 'https://user@')]) {
      malformed.push({ value: [], '@odata.nextLink': link });
    }
    for (const data of malformed) {
      const reply = await fresh({ getMailMessages: async () => ({ success: true, data }) });
      assert.equal(reply.isError, true);
      assert.doesNotMatch(reply.content[0].text, /skiptoken|private-|graph\.microsoft/);
    }
  });
  it('ends a cycle before any link can be followed twice', async () => {
    const calls = [];
    const graph = {
      getMailMessages: async () => page([], next(1)),
      makeRequest: async url => { calls.push(url); return page([], calls.length === 1 ? next(2) : next(1)); },
    };
    const first = body(await fresh(graph));
    const second = body(await fresh(graph, { cursor: first.nextCursor }));
    assert.equal((await fresh(graph, { cursor: second.nextCursor })).isError, true);
    assert.deepEqual(calls, [next(1), next(2)]);
  });
  it('recognises a repeated position even if the service re-encodes or omits the query', async () => {
    for (const [first, repeated] of [[next(1), '%24skiptoken=private%2D1'], [next(1).replace('$skiptoken=private-1', '$skip=2'), '%24skip=2']]) {
      let reads = 0;
      const graph = {
        getMailMessages: async () => page([], first),
        makeRequest: async () => { reads++; return page([], 'https://graph.microsoft.com/v1.0/me/messages?' + repeated); },
      };
      const cursor = body(await fresh(graph)).nextCursor;
      assert.equal((await fresh(graph, { cursor })).isError, true);
      assert.equal(reads, 1);
    }
  });
  it('expires the entire chain from its first page without reading again', async t => {
    t.mock.timers.enable({ apis: ['Date'] });
    let reads = 0;
    const graph = {
      getMailMessages: async () => page([], next(1)),
      makeRequest: async () => { reads++; return page([], next(2)); },
    };
    const first = body(await fresh(graph));
    t.mock.timers.tick(29 * 60 * 1000);
    const second = body(await fresh(graph, { cursor: first.nextCursor }));
    assert.ok(second.nextCursor);
    t.mock.timers.tick(60 * 1000);
    assert.equal((await fresh(graph, { cursor: second.nextCursor })).isError, true);
    assert.equal(reads, 1);
  });
  it('rejects invalid date bounds before reading, and retains authentication failures', async () => {
    const { handlers, calls } = harness({ searchResult: { success: false, error: 'Failed to acquire token' } });
    for (const patch of [{ receivedAfter: 'invalid' }, { receivedBefore: 'invalid' }, { receivedBefore: scope.receivedAfter }]) {
      assert.equal((await handlers.mail_search({ ...scope, ...patch })).isError, true);
    }
    assert.equal(calls.length, 0);
    assert.match((await handlers.mail_search(scope)).content[0].text, /Failed to acquire token/);
  });
  it('refuses foreign and changed links in text mode on both receipt and use', async () => {
    for (const link of [next(1).replace('graph.microsoft.com', 'example.org'), next(1).replace('assignment', 'other'), next(1) + '&$top=3']) {
      const { handlers, calls } = harness({ searchResult: page([], link) });
      const args = { ...scope, structured: false };
      const first = await handlers.mail_search(args);
      assert.equal(first.isError, true);
      assert.doesNotMatch(first.content[0].text, /skiptoken|private-/);
      assert.equal((await handlers.mail_search({ ...args, cursor: link })).isError, true);
      assert.equal(calls.length, 1);
    }
  });
  it('redacts an upstream error and requires a restart after a failed continuation', async () => {
    for (const fail of [async url => ({ success: false, status: 400, error: url }), async url => { throw new Error(url); }]) {
      let reads = 0;
      const graph = { getMailMessages: async () => page([], next(1)), makeRequest: async url => { reads++; return fail(url); } };
      const cursor = body(await fresh(graph)).nextCursor;
      for (let attempt = 0; attempt < 2; attempt++) {
        const reply = await fresh(graph, { cursor });
        assert.equal(reply.isError, true);
        assert.doesNotMatch(reply.content[0].text, /skiptoken|private-|graph\.microsoft/);
      }
      assert.equal(reads, 1);
    }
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
  const me = '00000000-0000-4000-8000-000000000001';
  const inboxId = 'AAMkSampleInbox_-Id=';
  // The first page carries a link with the given path. Lookups answer for the signed-in user.
  function linked(pathname, { lookup = true } = {}) {
    const calls = [];
    const url = 'https://graph.microsoft.com' + pathname + '?$skiptoken=private-50';
    const graph = {
      getMailFolderMessages: async () => ({ success: true, data: { value: [msg('1', '2026-12-15T12:01:45Z')], '@odata.nextLink': url } }),
      makeRequest: async (target, options) => {
        calls.push([target, options]);
        if (target === url) return { success: true, data: { value: [msg('2', '2026-12-14T12:01:45Z')] } };
        if (!lookup) return { success: false, status: 403 };
        if (target.startsWith('/me?')) return { success: true, data: { id: me, userPrincipalName: 'alice@example.com' } };
        if (target.startsWith('/me/mailFolders/inbox?')) return { success: true, data: { id: inboxId } };
        return { success: false, status: 404 };
      },
    };
    return { graph, calls, url };
  }
  it('follows a link that names the same folder of the signed-in user in another Graph form', async () => {
    const id = encodeURIComponent(inboxId);
    for (const [pathname, folder = 'inbox'] of [
      ["/v1.0/me/mailFolders('inbox')/messages"], ['/v1.0/me/mailFolders(%27inbox%27)/messages'], ["/v1.0/me/mailFolders('Inbox')/messages"],
      [`/v1.0/me/mailFolders/${id}/messages`], [`/v1.0/me/mailFolders('${inboxId}')/messages`],
      [`/v1.0/me/mailFolders/${inboxId}/messages`, inboxId], [`/v1.0/me/mailFolders('${id}')/messages`, inboxId],
      [`/v1.0/users('${me}')/mailFolders('inbox')/messages`], [`/v1.0/users/${me}/mailFolders/inbox/messages`],
      ["/v1.0/users('Alice%40example.com')/mailFolders('inbox')/messages"],
    ]) {
      const { graph, calls, url } = linked(pathname);
      const first = await fresh(graph)({ ...scope, folder });
      assert.notEqual(first.isError, true, pathname);
      assert.doesNotMatch(first.content[0].text, /skiptoken|private-|graph\.microsoft/);
      const { nextCursor } = JSON.parse(first.content[0].text);
      const last = JSON.parse((await fresh(graph)({ ...scope, folder, cursor: nextCursor })).content[0].text);
      assert.deepEqual([last.more, last.messages.map(m => m.id)], [false, ['2']]);
      assert.equal(calls.at(-1)[0], url);
      assert.ok(calls.every(([, options]) => options.method === 'GET' && options.sensitive));
    }
  });
  it('refuses a link to another mailbox, another folder or another resource', async () => {
    const other = '00000000-0000-4000-8000-000000000002';
    for (const pathname of [
      `/v1.0/users('${other}')/mailFolders('inbox')/messages`, `/v1.0/users/${other}/mailFolders/inbox/messages`,
      "/v1.0/users('bob@example.com')/mailFolders('inbox')/messages", '/v1.0/users/me/mailFolders/inbox/messages',
      "/v1.0/me/mailFolders('drafts')/messages", '/v1.0/me/mailFolders/AAMkOtherFolder/messages',
      `/v1.0/users('${me}')/mailFolders('drafts')/messages`, `/v1.0/me/mailFolders/${inboxId.toLowerCase()}/messages`,
      "/v1.0/me/mailFolders('inbox')/childFolders", "/v1.0/me/mailFolders('inbox')/messages/1", '/v1.0/me/messages',
      "/beta/me/mailFolders('inbox')/messages", "/v1.0/groups('inbox')/mailFolders('inbox')/messages",
      '/v1.0/me/mailFolders/inbox%2Fmessages', "/v1.0/me/mailFolders('%E0')/messages",
    ]) {
      const { graph, calls, url } = linked(pathname);
      const reply = await fresh(graph)(scope);
      assert.equal(reply.isError, true, pathname);
      assert.doesNotMatch(reply.content[0].text, /skiptoken|private-/);
      assert.ok(calls.every(([target]) => target !== url));
    }
    for (const pathname of [`/v1.0/users('${me}')/mailFolders('inbox')/messages`, `/v1.0/me/mailFolders('${inboxId}')/messages`]) {
      assert.equal((await fresh(linked(pathname, { lookup: false }).graph)(scope)).isError, true, 'unconfirmed ' + pathname);
    }
    for (const bad of ["http://graph.microsoft.com/v1.0/me/mailFolders('inbox')/messages", "https://u:p@graph.microsoft.com/v1.0/me/mailFolders('inbox')/messages",
      "https://graph.microsoft.com/v1.0/me/mailFolders('inbox')/messages#x", "https://example.org/v1.0/me/mailFolders('inbox')/messages"]) {
      const graph = { getMailFolderMessages: async () => ({ success: true, data: { value: [], '@odata.nextLink': bad } }) };
      assert.equal((await fresh(graph)(scope)).isError, true, bad);
    }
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
