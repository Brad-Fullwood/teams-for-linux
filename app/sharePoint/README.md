# SharePoint

SharePoint REST access with tokens from the Teams web client, for what Graph does not serve
with the Teams token.

- `token.js`: `SharePointTokens`, one bearer token per SharePoint origin from
  `teamsForLinuxReactHandler.acquireToken(origin)`, cached until five minutes before expiry.
  Used by meeting transcripts and list items.
- `listItems.js`: `ListItemClient.getItem({ list, id, siteUrl })` reads one list item's columns
  (`FieldValuesAsText`), comments and attachment names. `getAttachment` returns an attachment's
  bytes (25 MB limit). Every call is a GET. The MCP tool is `sharepoint_list_item`
  (`app/mcp/tools/lists.js`).
- `ListItemClient.postComment(where, text)` adds one comment, mentions written `@[Name](email)`. Only
  the gated send service calls it (`sharepoint_post_comment` in `app/sendService/`), so the MCP stays
  read-only.
