---
id: 035-personal-list-review
---

# ADR 035. Require personal approval for list comments

## Decision

The desktop user must see the destination and complete comment before a signed
request can make a write. An automated worker could previously supply a string as
evidence of consent. Retire that request name. Keep the existing signed service,
single-use nonce, rate limit and read-only MCP boundary.

The new request includes the list item revision in the signed target. The main
process displays a native dialog with Cancel as the default. Only an explicit
affirmative response can reach the writer. Reread the item after that response.
Refuse incomplete or different evidence and expired requests. No renderer IPC
implements confirmation.

## Consequences

Both client and service must be upgraded together. Old clients and old services
reject the other version. The caller must reconcile a lost response against
SharePoint instead of retrying the comment.
