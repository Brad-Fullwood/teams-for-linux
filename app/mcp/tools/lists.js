const { z } = require('zod');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { htmlToText } = require('./format');

const errorResult = (text) => ({ isError: true, content: [{ type: 'text', text }] });

/**
 * Register the read-only SharePoint list item tool.
 * @param {import('@modelcontextprotocol/sdk/server/mcp.js').McpServer} server
 * @param {object} lists - ListItemClient
 */
function registerListTools(server, lists) {
  if (!lists) return;
  server.registerTool('sharepoint_list_items', {
    title: 'Read a page of SharePoint list items',
    annotations: { readOnlyHint: true, destructiveHint: false },
    description: 'JSON list items and signed-in site user. Default is newest Id first, with next as before. For RFQ field changes use modifiedSince, oldest first, then pass both fields from next. Adding a comment does not change Modified.',
    inputSchema: {
      list: z.string().url().max(2000),
      before: z.number().int().positive().optional().describe('Exclusive Id for descending pages. Omit with modifiedSince.'),
      modifiedSince: z.iso.datetime().min(20).optional().describe('Inclusive UTC RFC3339 timestamp ending in Z. Keep the exact value from next.'),
      afterId: z.number().int().positive().optional().describe('Only with modifiedSince. Skip through this Id at that timestamp.'),
      limit: z.number().int().min(1).max(200).default(50),
    },
  }, async (where) => {
    try {
      const page = await lists.getPage(where);
      return page.success ? { content: [{ type: 'text', text: JSON.stringify(page.data) }] } : errorResult(page.error);
    } catch (error) { return errorResult(error.message); }
  });
  server.registerTool('sharepoint_list_item', {
    title: 'Read a SharePoint list item',
    annotations: { readOnlyHint: true, destructiveHint: false },
    description: 'One SharePoint list item (an RFQ, a request): its columns as text, its comments oldest first with @mentions named, and its attachments, saved to saveDir when download is true. list is a list form URL such as .../Lists/RFQs/DispForm.aspx?ID=1193, or a list title with siteUrl. Read-only.',
    inputSchema: {
      list: z.string().min(1).max(2000).describe('DispForm.aspx URL (or any page under /Lists/<name>/), or the list title'),
      id: z.number().int().min(1).optional().describe('Item id; taken from ?ID= in the URL when left out'),
      siteUrl: z.string().url().optional().describe('Site URL, needed only when list is a title'),
      download: z.boolean().default(false).describe('Save the attachments'),
      structured: z.boolean().default(false).describe('Return JSON with revision, comment and reply ids, mention identities, gaps and attachment URLs'),
      saveDir: z.string().optional().describe('Where attachments go; defaults to a new temporary directory'),
    },
  }, async ({ list, id, siteUrl, download = false, saveDir, structured = false }) => {
    let result;
    try {
      result = await lists.getItem({ list, id, siteUrl });
    } catch (error) {
      return errorResult(error.message);
    }
    if (!result.success) return errorResult(`SharePoint request failed${result.status ? ` (HTTP ${result.status})` : ''}: ${result.error ?? 'unknown error'}`);
    const item = result.data;
    if (download && item.attachments.length > 0) {
      let dir;
      try {
        dir = saveDir ? path.resolve(saveDir) : fs.mkdtempSync(path.join(os.tmpdir(), 'o365-list-item-'));
        fs.mkdirSync(dir, { recursive: true });
      } catch (error) {
        return errorResult(`Could not create saveDir (${error.code ?? 'local filesystem error'}).`);
      }
      for (const a of item.attachments) {
        if (a.error) continue;
        const bytes = await lists.getAttachment(item.siteUrl, a.serverRelativeUrl, a.etag);
        if (!bytes.success) { a.error = bytes.error; continue; }
        // eslint-disable-next-line no-control-regex -- stripping control characters from the file name is the point
        const name = String(a.name).replaceAll(/[\\/:*?"<>|\x00-\x1f]/g, '_').replace(/[. ]+$/, '') || 'attachment';
        try {
          a.savedTo = path.join(dir, name);
          fs.writeFileSync(a.savedTo, bytes.data, { flag: 'wx', mode: 0o600 });
        } catch (error) {
          delete a.savedTo;
          a.error = error.code === 'EEXIST' ? 'already exists in saveDir, not overwritten' : `could not save (${error.code ?? 'local filesystem error'})`;
        }
      }
    }
    if (structured) return { content: [{ type: 'text', text: JSON.stringify(item) }] };
    const lines = [`Item ${item.id} on ${item.siteUrl}`, '', '## Columns'];
    for (const [k, v] of Object.entries(item.fields)) lines.push(`- ${k}: ${v.includes('\n') ? `\n  ${v.trim().replaceAll('\n', '\n  ')}` : v}`);
    lines.push('', `## Comments (${item.comments.length})`);
    for (const c of item.comments) lines.push(`- [${c.created}] ${c.author}: ${htmlToText(c.text)}${c.replies ? ` (${c.replies} replies)` : ''}`);
    lines.push('', `## Attachments (${item.attachments.length})`);
    for (const a of item.attachments) lines.push(`- ${a.name}${a.savedTo ? ` saved to ${a.savedTo}` : ''}${a.error ? ` (${a.error})` : ''}`);
    const errors = Object.entries(item.errors);
    if (errors.length) lines.push('', '## Not read', ...errors.map(([k, v]) => `- ${k}: ${v}`));
    return { content: [{ type: 'text', text: lines.join('\n') }] };
  });
}

module.exports = { registerListTools };
