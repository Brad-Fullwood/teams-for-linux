# SharePoint

SharePoint REST access with tokens from the Teams web client, for what Graph does not serve
with the Teams token.

- `token.js`: `SharePointTokens`, one bearer token per SharePoint origin from
  `teamsForLinuxReactHandler.acquireToken(origin)`, cached until five minutes before expiry.
  Meeting transcripts, list items and files share the same read path. On HTTP 401,
  concurrent reads share a silent renewal for that origin and can retry once.
  A rejected comment is never retried. HTTP 403 leaves the permission decision in place.
- `listItems.js`: `ListItemClient.getItem({ list, id, siteUrl })` reads one list item's columns
  (`FieldValuesAsText`), comments and attachment names. `getAttachment` returns an attachment's
  bytes (25 MB limit). Every call is a GET. The MCP tool is `sharepoint_list_item`
  (`app/mcp/tools/lists.js`).
- `ListItemClient.postComment(where, text)` adds one comment, mentions written `@[Name](email)`. Only
  the gated send service calls it (`sharepoint_review_comment` in `app/sendService/`), so the MCP stays
  read-only.

Use `sharepoint_list_items` for descending site list IDs. Continue with the returned
`next` value as `before`. The structured form of `sharepoint_list_item` includes a
revision, reply parents, identity objects, unresolved markers and direct file links.
Treat a partial result as an evidence gap. The only write path for list comments
requires [a local review](../../docs-site/docs/development/adr/035-personal-list-review.md).
