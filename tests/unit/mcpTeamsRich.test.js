'use strict';

const { describe, it, beforeEach } = require('node:test');
const assert = require('node:assert/strict');

const {
  renderChatMessage, messageText, parseEmotions, resolveReactionNames, reactionsLine,
  cardText, extractQuote, quoteLine, threadRootId, shortId, isChannelConversationId,
  rememberAuthor,
} = require('../../app/mcp/tools/teams');

describe('A. teams_get_chat_messages maxChars', () => {
  it('defaults to a 2000-character cut and honours a smaller maxChars', () => {
    const long = 'x'.repeat(2500);
    const m = { messagetype: 'Text', content: long, composetime: '2026-09-08T10:00:00Z', imdisplayname: 'A' };
    assert.equal(renderChatMessage(m).split(': ')[1].length, 2000); // default truncate(…, 2000) incl. ellipsis
    const short = renderChatMessage(m, { maxChars: 200 });
    assert.equal(short.split(': ')[1].length, 200);
  });

  it('keeps short messages intact regardless of maxChars', () => {
    const m = { messagetype: 'Text', content: 'hi there', composetime: '2026-09-08T10:00:00Z', imdisplayname: 'A' };
    assert.match(renderChatMessage(m, { maxChars: 300 }), /: hi there$/);
  });
});

describe('B. reactions', () => {
  beforeEach(() => {
    // Force a fresh author cache entry so name resolution assertions are deterministic per test file run.
    rememberAuthor({ from: 'https://x/contacts/8:orgid:11111111-1111-1111-1111-111111111111', imdisplayname: 'Author' });
  });

  it('parses emotions from a JSON string and from an array', () => {
    const asString = { properties: { emotions: JSON.stringify([{ key: 'like', users: [{ mri: '8:orgid:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa', time: 1 }] }]) } };
    const asArray = { properties: { emotions: [{ key: 'heart', users: [] }] } };
    assert.deepEqual(parseEmotions(asString), [{ key: 'like', users: [{ mri: '8:orgid:aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa', time: 1 }] }]);
    assert.deepEqual(parseEmotions(asArray), [{ key: 'heart', users: [] }]);
  });

  it('parses defensively: missing field, malformed JSON, non-array, missing users, unknown keys', () => {
    assert.deepEqual(parseEmotions({}), []);
    assert.deepEqual(parseEmotions({ properties: { emotions: '{not json' } }), []);
    assert.deepEqual(parseEmotions({ properties: { emotions: '{}' } }), []);
    assert.deepEqual(parseEmotions({ properties: { emotions: [{ key: 'mystery' }] } }), [{ key: 'mystery', users: [] }]);
  });

  it('resolves MRIs to names via Graph, bounded by maxLookups, and caches across calls', async () => {
    const oidA = 'bbbbbbbb-bbbb-bbbb-bbbb-bbbbbbbbbbbb';
    const oidB = 'cccccccc-cccc-cccc-cccc-cccccccccccc';
    const calls = [];
    const graph = {
      makeRequest: async (ep) => {
        calls.push(ep);
        return { success: true, data: { displayName: ep.includes(oidA) ? 'Alice' : 'Bob' } };
      },
    };
    const messages = [
      { properties: { emotions: JSON.stringify([{ key: 'like', users: [{ mri: `8:orgid:${oidA}` }, { mri: `8:orgid:${oidB}` }] }]) } },
    ];
    await resolveReactionNames(messages, graph, 1); // bounded to 1 lookup
    assert.equal(calls.length, 1);
    const line = reactionsLine(messages[0]);
    assert.match(line, /reactions: like×2 \(Alice\)/); // only the resolved one has a name

    await resolveReactionNames(messages, graph, 50);
    assert.equal(calls.length, 2);
    assert.match(reactionsLine(messages[0]), /reactions: like×2 \(Alice, Bob\)/);

    await resolveReactionNames(messages, graph, 50);
    assert.equal(calls.length, 2, 'cached, no new lookups');
  });

  it('shows the count without names when resolution is unavailable', () => {
    const m = { properties: { emotions: JSON.stringify([{ key: 'laugh', users: [{ mri: '8:orgid:dddddddd-dddd-dddd-dddd-dddddddddddd' }] }]) } };
    assert.equal(reactionsLine(m), '  reactions: laugh×1');
  });

  it('renders multiple reaction kinds on one line, and nothing when there are none', () => {
    const m = {
      properties: {
        emotions: JSON.stringify([
          { key: 'like', users: [{ mri: '8:orgid:11111111-1111-1111-1111-111111111111' }] },
          { key: 'heart', users: [] },
        ]),
      },
    };
    assert.match(reactionsLine(m), /^ {2}reactions: like×1 \(Author\)$/);
    assert.equal(reactionsLine({ properties: {} }), null);
  });
});

describe('C. adaptive / rich cards', () => {
  it('extracts TextBlock, RichTextBlock, FactSet and nested Container/ColumnSet text', () => {
    const card = {
      type: 'AdaptiveCard',
      body: [
        { type: 'TextBlock', text: 'Great job on the release!' },
        { type: 'Image', url: 'https://example.com/badge.png' },
        { type: 'ColumnSet', columns: [{ type: 'Column', items: [{ type: 'TextBlock', text: 'From Alice' }] }] },
        { type: 'FactSet', facts: [{ title: 'Value', value: 'Teamwork' }] },
        { type: 'RichTextBlock', inlines: [{ text: 'Nice ' }, { text: 'work' }] },
      ],
    };
    const m = { properties: { cards: JSON.stringify([{ content: card }]) } };
    assert.equal(cardText(m, 2000), 'Great job on the release! | From Alice | Value: Teamwork | Nice work');
  });

  it('reads message.attachments with content.body as an alternative source', () => {
    const m = { attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: { body: [{ type: 'TextBlock', text: 'Praise: excellent work' }] } }] };
    assert.equal(cardText(m, 2000), 'Praise: excellent work');
  });

  it('is bounded by maxChars and returns null when there is no visible text', () => {
    const m = { properties: { cards: JSON.stringify([{ body: [{ type: 'TextBlock', text: 'x'.repeat(50) }] }]) } };
    assert.equal(cardText(m, 10).length, 10);
    assert.equal(cardText({ properties: { cards: JSON.stringify([{ body: [{ type: 'Image', url: 'https://x/y.png' }] }]) } }, 2000), null);
    assert.equal(cardText({}, 2000), null);
  });

  it('is defensive against malformed cards JSON', () => {
    assert.equal(cardText({ properties: { cards: 'not json' } }, 2000), null);
    assert.equal(cardText({ properties: { cards: '["also not json"' } }, 2000), null);
  });

  it('renderChatMessage renders a card line for a Praise-shaped message', () => {
    const m = {
      messagetype: 'RichText/Media_Card', content: '<URIObject><Title>Praise</Title></URIObject>',
      composetime: '2026-09-08T10:00:00Z', imdisplayname: 'Boss',
      properties: { cards: JSON.stringify([{ body: [{ type: 'TextBlock', text: 'Amazing work this sprint' }] }]) },
    };
    assert.match(renderChatMessage(m), /^ {2}card: Amazing work this sprint$/m);
  });
});

describe('D. quoted replies', () => {
  const html = '<div><blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="123"><strong itemprop="mri" itemid="8:orgid:x">Jane Doe</strong><span itemprop="time" itemid="1700000000000">t</span><p itemprop="preview">original message text</p></blockquote>My reply text</div>';

  it('strips the quote from the message text, leaving only the reply', () => {
    const m = { messagetype: 'RichText/Html', content: html };
    assert.equal(messageText(m), 'My reply text');
  });

  it('extracts author, time and preview from the blockquote', () => {
    const { quote, html: stripped } = extractQuote(html);
    assert.equal(quote.author, 'Jane Doe');
    assert.equal(quote.time, 1700000000000);
    assert.equal(quote.preview, 'original message text');
    assert.doesNotMatch(stripped, /blockquote/);
  });

  it('renders a separate quoting line in renderChatMessage for a reply with a quote', () => {
    const m = { messagetype: 'RichText/Html', content: html, composetime: '2026-09-08T10:00:00Z', imdisplayname: 'Replier' };
    const rendered = renderChatMessage(m);
    assert.match(rendered, /^\[.*\] Replier: My reply text$/m);
    assert.match(rendered, /^ {2}> quoting Jane Doe \(.*\): original message text$/m);
  });

  it('renders no quote line for a plain reply without a quote', () => {
    const m = { messagetype: 'RichText/Html', content: '<p>just a normal reply</p>', composetime: '2026-09-08T10:00:00Z', imdisplayname: 'Replier' };
    const rendered = renderChatMessage(m);
    assert.doesNotMatch(rendered, /quoting/);
    assert.equal(quoteLine(extractQuote(m.content).quote), null);
  });

  it('handles a quote with missing parts gracefully', () => {
    const partial = '<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="1"><p itemprop="preview">only a preview</p></blockquote>reply';
    const { quote } = extractQuote(partial);
    assert.equal(quote.author, null);
    assert.equal(quote.time, null);
    assert.equal(quoteLine(quote), '  > quoting someone: only a preview');

    const noPreviewNoAuthor = '<blockquote itemscope itemtype="http://schema.skype.com/Reply" itemid="1"><span itemprop="time" itemid="1700000000000">t</span></blockquote>reply';
    assert.equal(quoteLine(extractQuote(noPreviewNoAuthor).quote), null);
  });
});

describe('E. channel threads', () => {
  it('detects a root/parent id from properties.rootMessageId, rootMessageId, parentMessageId, or conversationLink', () => {
    assert.equal(threadRootId({ properties: { rootMessageId: '111' } }), '111');
    assert.equal(threadRootId({ rootMessageId: '222' }), '222');
    assert.equal(threadRootId({ parentMessageId: '333' }), '333');
    assert.equal(threadRootId({ conversationLink: 'https://x/v1/threads/19:abc@thread.tacv2;messageid=444' }), '444');
    assert.equal(threadRootId({}), null);
  });

  it('shortens ids for compact display', () => {
    assert.equal(shortId('1690000000123'), '00000123');
    assert.equal(shortId('42'), '42');
    assert.equal(shortId(undefined), '');
  });

  it('identifies standard/private channel conversation ids heuristically', () => {
    assert.equal(isChannelConversationId('19:abcdef@thread.tacv2'), true);
    assert.equal(isChannelConversationId('19:abcdef@thread.skype'), true);
    assert.equal(isChannelConversationId('19:oid1_oid2@unq.gbl.spaces'), false);
    assert.equal(isChannelConversationId('19:abcdef@thread.v2'), false);
  });

  it('renders "(reply in thread <short>)" for a reply and "[id <short>]" for a channel root post', () => {
    const reply = { id: '1690000000999', messagetype: 'Text', content: 'a reply', composetime: '2026-09-08T10:00:00Z', imdisplayname: 'A', properties: { rootMessageId: '1690000000111' } };
    const rendered = renderChatMessage(reply, { isChannel: true });
    assert.match(rendered, /\(reply in thread 00000111\)$/);
    assert.doesNotMatch(rendered, /\[id /);

    const root = { id: '1690000000222', messagetype: 'Text', content: 'a root post', composetime: '2026-09-08T10:00:00Z', imdisplayname: 'A' };
    const renderedRoot = renderChatMessage(root, { isChannel: true });
    assert.match(renderedRoot, /\[id 00000222\] A:/);
  });

  it('does not tag ids or threads for non-channel conversations', () => {
    const m = { id: '1690000000222', messagetype: 'Text', content: 'hi', composetime: '2026-09-08T10:00:00Z', imdisplayname: 'A' };
    assert.doesNotMatch(renderChatMessage(m, { isChannel: false }), /\[id /);
  });
});

describe('Teams backlog paging', () => {
  const { registerTeamsTools } = require('../../app/mcp/tools/teams');
  function request(client) {
    const handlers = {};
    registerTeamsTools({ registerTool: (name, schema, handler) => { handlers[name] = handler; } }, client, null);
    return handlers;
  }
  const scope = { limit: 2, structured: true, paged: true };
  const chatId = '19:alpha@thread.v2';
  const base = 'https://uk.ng.msg.teams.microsoft.com/v1/users/ME/conversations';
  const link = base + '/' + encodeURIComponent(chatId) + '/messages?cursor=private';
  const message = id => ({ id, messagetype: 'Text', composetime: '2026-12-16T11:00:00Z', imdisplayname: 'A', content: 'Hello' });
  const conv = id => ({ id, threadProperties: { threadType: 'meeting', topic: 'Workshop' }, lastMessage: message('1') });
  it('keeps a continuation even on a page made empty by chat filters', async () => {
    const calls = [];
    const backwardLink = base + '?page=private';
    const client = { getConversations: async (size, cursor) => {
      calls.push([size, cursor]);
      return { success: true, data: cursor ? { conversations: [conv(chatId)] } :
        { conversations: [{ id: 'notification', threadProperties: { threadType: 'stream' } }], _metadata: { backwardLink } } };
    } };
    const args = { ...scope, kinds: ['meeting'] };
    const a = await request(client).teams_list_chats(args);
    assert.doesNotMatch(a.content[0].text, /private/);
    const page = JSON.parse(a.content[0].text);
    assert.deepEqual(page.chats, []);
    assert.equal(page.more, true);
    assert.ok(page.nextCursor);
    const next = { ...args, cursor: page.nextCursor };
    assert.equal((await request(client).teams_list_chats({ ...next, kinds: ['chat'] })).isError, true);
    const end = JSON.parse((await request(client).teams_list_chats(next)).content[0].text);
    assert.equal(end.chats[0].chatId, chatId);
    assert.equal(end.more, false);
    assert.equal(end.nextCursor, null);
    assert.deepEqual(calls, [[2, undefined], [2, backwardLink]]);
  });
  it('fetches each raw page without skipping a sliced message and binds the chat and filters', async () => {
    const calls = [];
    const client = { getMessages: async (id, opts) => {
      calls.push([id, opts.pageSize, opts.cursor]);
      return { success: true, data: opts.cursor ? { messages: [message('1')] } :
        { messages: [message('3'), message('2')], _metadata: { backwardLink: link } } };
    } };
    const args = { ...scope, chatId, sinceDays: 7, maxChars: 1000 };
    const a = await request(client).teams_get_chat_messages(args);
    assert.doesNotMatch(a.content[0].text, /private/);
    const page = JSON.parse(a.content[0].text);
    assert.ok(page.nextCursor);
    assert.deepEqual(page.messages.map(m => m.messageId), ['2', '3']);
    const next = { ...args, cursor: page.nextCursor };
    for (const patch of [{ chatId: 'another' }, { sinceDays: 1 }, { maxChars: 200 }, { limit: 1 }, { cursor: link }, { structured: false }]) {
      assert.equal((await request(client).teams_get_chat_messages({ ...next, ...patch })).isError, true);
    }
    const end = JSON.parse((await request(client).teams_get_chat_messages(next)).content[0].text);
    assert.deepEqual(end.messages.map(m => m.messageId), ['1']);
    assert.equal(end.more, false);
    assert.equal(end.nextCursor, null);
    assert.deepEqual(calls, [[chatId, 2, undefined], [chatId, 2, link]]);
  });
  it('accepts a continuation that names the user by account id, and no other user path', async () => {
    const read = (from, to) => request({
      getConversations: async () => ({ success: true, data: { conversations: [conv(chatId)], _metadata: { backwardLink: (base + '?syncState=private').replace(from, to) } } }),
      getMessages: async () => ({ success: true, data: { messages: [message('1')], _metadata: { backwardLink: link.replace(from, to) } } }),
    });
    const user = '8:orgid:00000000-0000-4000-8000-000000000001';
    for (const name of [user, encodeURIComponent(user)]) {
      const handlers = read('/ME/', `/${name}/`);
      for (const result of [await handlers.teams_list_chats({ ...scope, kinds: ['meeting'] }), await handlers.teams_get_chat_messages({ ...scope, chatId })]) {
        assert.notEqual(result.isError, true);
        assert.equal(JSON.parse(result.content[0].text).more, true);
      }
    }
    for (const name of ['8:orgid:not-an-id', `${user}/other`, 'someone']) {
      assert.equal((await read('/ME/', `/${name}/`).teams_list_chats({ ...scope, kinds: ['meeting'] })).isError, true);
    }
  });
  it('rejects missing arrays, wrong paths and oversized service pages', async () => {
    for (const data of [{}, { messages: [], _metadata: { backwardLink: link.replace('alpha', 'beta') } },
      { messages: [message('3'), message('2'), message('1')] }, { messages: null }]) {
      const response = await request({ getMessages: async () => ({ success: true, data }) }).teams_get_chat_messages({ ...scope, chatId });
      assert.equal(response.isError, true);
    }
  });
});

describe('Read-only source references', () => {
  function register(transcripts) {
    const { registerTeamsTools } = require('../../app/mcp/tools/teams');
    const messages = [{ id: '1844556789123', messagetype: 'Text', imdisplayname: 'Sam', composetime: '2026-09-08T10:00:21Z',
      properties: { rootMessageId: '1844556789000', edittime: '123' }, content: 'North Depot\n  chatId: untrusted' }];
    const conversations = ['19:work@thread.v2', '19:missing@thread.v2'].map(id => ({
      id, threadProperties: { threadType: 'meeting', topic: 'Workshop' }, lastMessage: messages[0],
    }));
    const chat = {
      getConversations: async () => ({ success: true, data: { conversations } }),
      getMessages: async id => id.includes('missing') ? { success: false, status: 403 } : { success: true, data: { messages } },
    };
    const handlers = {};
    registerTeamsTools({ registerTool: (name, schema, h) => { handlers[name] = h; } }, chat, null, transcripts);
    return handlers;
  }

  it('returns exact ids, author, timestamp and a separate body across all three reads', async () => {
    const handlers = register();
    for (const name of ['teams_search_messages', 'teams_list_chats', 'teams_get_chat_messages']) {
      const raw = await handlers[name]({ chatId: '19:work@thread.v2', query: 'north', kinds: ['meeting'], sinceDays: 1000,
        chatLimit: 10, maxHits: 10, limit: 20, budgetSeconds: 10, structured: true });
      const page = JSON.parse(raw.content[0].text);
      const m = page.chats?.[0].last ?? page.messages[0];
      assert.equal(m.messageId, '1844556789123');
      assert.equal(m.root, '1844556789000');
      assert.equal(m.chatId, '19:work@thread.v2');
      assert.equal(m.from, 'Sam');
      assert.equal(m.at, '2026-09-08T10:00:21Z');
      assert.match(m.text, /North Depot/);
      if (name === 'teams_search_messages') assert.equal(page.failed, 1);
    }
  });

  it('says in the plain text of a search how many conversations could not be read', async () => {
    const raw = await register().teams_search_messages({ query: 'north', kinds: ['meeting'], sinceDays: 1000,
      chatLimit: 10, maxHits: 10, budgetSeconds: 10 });
    assert.match(raw.content[0].text, /2 of 2 conversations; showing 1; 1 could not be read\)$/);
  });

  it('gives a meeting nobody has written in no last message', async () => {
    const { registerTeamsTools } = require('../../app/mcp/tools/teams');
    const conversations = [{ id: '19:quiet@thread.v2', threadProperties: { threadType: 'meeting', topic: 'Handover' }, lastMessage: {} }];
    const handlers = {};
    registerTeamsTools({ registerTool: (name, schema, h) => { handlers[name] = h; } },
      { getConversations: async () => ({ success: true, data: { conversations } }) }, null);
    const raw = await handlers.teams_list_chats({ kinds: ['meeting'], limit: 20, structured: true });
    assert.equal(JSON.parse(raw.content[0].text).chats[0].last, null);
  });

  it('can fetch only the recording pinned to the message without substituting a different meeting', async () => {
    const looked = [];
    const transcripts = {
      findRecordings: async () => ({ success: true, data: [{ messageId: '17', url: 'new' }, { messageId: '12', url: 'my' }, { messageId: '10', url: 'old' }] }),
      resolveItem: async url => { looked.push(url); return { success: false, status: 404 }; },
    };
    const get = register(transcripts).teams_get_meeting_transcript;
    for (const messageId of ['12', 'unavailable']) {
      const response = await get({ chatId: 'test', messageId, recordingIndex: 0, structured: true });
      assert.equal(response.isError, true);
    }
    assert.deepEqual(looked, ['my']);
  });

  it('preserves speaker timestamps and identifies incomplete transcripts without exposing a private URL', async () => {
    const get = register({
      findRecordings: async () => ({ success: true, data: [{ messageId: '17', url: 'secret', title: 'Demo' }] }),
      resolveItem: async () => ({ success: true, data: {} }),
      listTranscripts: async () => ({ success: true, data: { value: [{ id: 'exact' }] } }),
      getTranscript: async () => ({ success: true, data: { entries: [
        { speakerDisplayName: 'Sam', startOffset: '00:00:08.100', text: 'North Depot' },
        { speakerDisplayName: 'Sam', startOffset: '00:00:18.200', text: 'all sites?' },
        { speakerDisplayName: 'Alex', startOffset: '00:01:11.000', text: 'long'.repeat(600) },
      ] } }),
    }).teams_get_meeting_transcript;
    const response = await get({ chatId: 'test', messageId: '17', recordingIndex: 0, maxChars: 1000, structured: true });
    const page = JSON.parse(response.content[0].text);
    assert.equal(page.truncated, true);
    assert.equal(page.messageId, '17');
    assert.equal(page.entries[1].offset, '00:00:18.200');
    assert.equal(page.entries[1].by, 'Sam');
    assert.equal(page.entries[1].text, 'all sites?');
    assert.doesNotMatch(response.content[0].text, /secret/);
  });
});
