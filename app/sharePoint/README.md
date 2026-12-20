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

## Paging list items

`sharepoint_list_items` uses `ListItemClient.getPage` with an HTTPS SharePoint list URL.
Both modes use the existing Teams sign-in and return `currentUser` with `id`, `email` and
`name`. The default page size is 50 and the maximum is 200.

- For a descending scan, pass the numeric `next` value as `before`. Keep this scan for
  comment reconciliation because a new comment leaves `Modified` unchanged.
- For RFQ field changes, pass `modifiedSince` as a UTC RFC3339 timestamp ending in `Z`.
  The first page includes that instant. Rows are ordered by `Modified` then `Id`, both
  ascending. The reply echoes the exact `modifiedSince` and includes `rows` and `next`.
  Pass both `next.modifiedSince` and `next.afterId` to the next call. This skips the
  IDs already read at the boundary. Keep the same list URL and omit `before`.

Change pages request only `Id`, `Title`, `Client`, `State`, `Progress`, `Description`,
`AssignedTo0Id`, `EditorId`, `Editor/Title`, `Created` and `Modified`. A full page can
lead to one final empty page. Stop at `next: null`. If a read fails or the signed-in
user changes, keep the previous checkpoint and retry the window with the original user.

The structured form of `sharepoint_list_item` includes a
revision, reply parents, identity objects, unresolved markers and direct file links.
Treat a partial result as an evidence gap. The only write path for list comments
requires [a local review](../../docs-site/docs/development/adr/035-personal-list-review.md).
