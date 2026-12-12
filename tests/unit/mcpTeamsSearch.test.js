const { describe, it } = require('node:test');
const assert = require('node:assert');
const { scanConversations, encodeResume, decodeResume } = require('../../app/mcp/tools/teams');

const DAY = 86_400_000;
const now = Date.now();
const msg = (id, daysAgo, content) => ({
  id, messagetype: 'RichText/Html', content, imdisplayname: 'Alice',
  composetime: new Date(now - daysAgo * DAY).toISOString(),
});

// Two pages per conversation: page 1 newest, page 2 older, then no backwardLink.
function fakeChat(calls) {
  return {
    async getMessages(id, { cursor }) {
      calls.push({ id, cursor });
      if (!cursor) return { success: true, data: { messages: [msg(`${id}-1`, 1, 'great job'), msg(`${id}-2`, 2, 'other')], _metadata: { backwardLink: `${id}/page2` } } };
      return { success: true, data: { messages: [msg(`${id}-3`, 3, 'great work'), msg(`${id}-4`, 4, 'x')], _metadata: {} } };
    },
  };
}
const convs = ['a', 'b', 'c'].map((id) => ({ id, lastMessage: { composetime: new Date(now).toISOString() } }));
const opts = (extra) => ({ needles: ['great'], since: now - 30 * DAY, deadline: now + 60_000, ...extra });

describe('scanConversations', () => {
  it('scans every page of every conversation within the budget', async () => {
    const calls = [];
    const r = await scanConversations(fakeChat(calls), convs, opts());
    assert.strictEqual(r.hits.length, 6);
    assert.strictEqual(r.scanned, 12);
    assert.strictEqual(r.next, null);
    assert.strictEqual(r.chatsDone, 3);
  });

  it('stops at the deadline and returns a resume position', async () => {
    const calls = [];
    const r = await scanConversations(fakeChat(calls), convs, opts({ deadline: Date.now() - 1 }));
    assert.strictEqual(calls.length, 0);
    assert.deepStrictEqual(r.next, { index: 0, chatId: 'a', cursor: undefined });
  });

  it('resumes mid-conversation from the cursor and finishes the rest', async () => {
    const calls = [];
    const start = decodeResume(encodeResume({ index: 1, chatId: 'b', cursor: 'b/page2' }));
    const r = await scanConversations(fakeChat(calls), convs, opts({ start }));
    assert.deepStrictEqual(calls.map((c) => c.cursor ?? c.id), ['b/page2', 'c', 'c/page2']);
    assert.strictEqual(r.hits.length, 3);
    assert.strictEqual(r.next, null);
  });

  it('finds the conversation by id when the order changed', async () => {
    const calls = [];
    const r = await scanConversations(fakeChat(calls), convs, opts({ start: { index: 0, chatId: 'c', cursor: 'c/page2' } }));
    assert.deepStrictEqual(calls.map((c) => c.cursor), ['c/page2']);
    assert.strictEqual(r.hits.length, 1);
  });

  it('stops without a resume value when the client cancels', async () => {
    const controller = new AbortController();
    const calls = [];
    const chat = fakeChat(calls);
    const wrapped = { async getMessages(...a) { const res = await chat.getMessages(...a); controller.abort(); return res; } };
    const r = await scanConversations(wrapped, convs, opts({ signal: controller.signal }));
    assert.strictEqual(calls.length, 1);
    assert.strictEqual(r.next, null);
  });

  it('ignores a malformed resume value', () => {
    assert.strictEqual(decodeResume('not-json'), null);
    assert.strictEqual(decodeResume(undefined), null);
  });

  it('matches any of several terms in one pass', async () => {
    const r = await scanConversations(fakeChat([]), convs.slice(0, 1), opts({ needles: ['nothing here', 'other'] }));
    assert.strictEqual(r.hits.length, 1);
    assert.strictEqual(r.hits[0].text, 'other');
  });
});
