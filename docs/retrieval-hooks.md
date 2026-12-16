# Retrieval: what this server offers an index, and what it keeps out

Status: proposal. Nothing here is built.

This server keeps no tenant content. Every Graph call uses the signed-in
user's delegated token, and nothing a tool returns is stored
([what an agent can never do](what-an-agent-can-never-do.md), item 1). A
retrieval index, a store of embeddings over a tenant's mail and files, is a
copy of that content. So this server does not contain one, and this note
records why and what it offers instead.

## Why no index in the core

An index here would change the answer to "what does this server keep?" for
every deployment, including those that never want retrieval. It would also be
a second read path that has to repeat every control the live path enforces:
the site allow-list, the folder deny-list, agent-key narrowing,
[sensitivity-label blocking](sensitivity-labels.md), and access the user has
lost since the item was indexed. Search has already shown how a second path
goes wrong ([SharePoint search access controls](sharepoint-search-access-controls.md)):
`search_sharepoint` once returned file names from sites the allow-list
excluded, because the check lived on a different code path. An index would be
a much larger version of that path.

Most questions don't need one. An agent running a few KQL searches through
`search_mail` and `search_sharepoint` and reading the hits answers "find the
message where X asked for Y" as well as embeddings do, with nothing stored.

Where an index does help (questions whose words don't match the answer's,
recall across months of mail and a whole library at once) it belongs in a
separate service, run by a deployment that has decided it wants one. The rest
of this note is what this server would offer that service, and one tool that
needs no index at all.

## 1. An optional `retrieve` tool on Microsoft's Retrieval API

Microsoft 365 Copilot's Retrieval API does semantic retrieval with Microsoft
doing the permission trimming. It stores nothing on our side. As of December
2026 it covers SharePoint, OneDrive and Copilot connectors, not mail. A user
with a Copilot license calls it at no extra cost; users without one can call
it through pay-as-you-go consumption (preview, per call) for tenant-level
sources such as SharePoint, provided the tenant holds at least one Copilot
license.

The proposal is one tool, `retrieve`, that:

- is off by default and switched on by an administrator per instance, like
  any other service in the admin console;
- runs every result through the same post-filter `search_sharepoint` uses,
  the site allow-list on the resolved site and the folder deny-list, plus the
  caller's agent-key narrowing, so it can never return more than a search
  would;
- returns item ids, titles and the API's extracts, and leaves full content
  to `read_file`, which applies label blocking on the read;
- adds no scope to `GRAPH_SCOPES`. The API's documented delegated
  permissions are `Files.Read.All` and `Sites.Read.All`, which the instance
  already requests in their `ReadWrite` forms. Confirm that against the API's
  permission table before building, because a new scope breaks every
  deployment that has not consented to it (`AGENTS.md`).

A deployment without Copilot licensing simply leaves it off.

## 2. A change feed for an outside index

An index has to learn what changed without re-reading the tenant. Graph delta
queries do that for mail folders and drives. The proposal is a read-only tool,
`list_changes`, that:

- takes a source (a mail folder or a drive) and an opaque cursor, and returns
  item ids, the change type (created, updated, deleted) and the next cursor;
- returns ids only, never content or subjects, so the feed itself carries
  nothing sensitive;
- reports no changes inside a deny-listed folder or outside the allowed
  sites, so an index fed by it never learns those items exist;
- is its own service on agent keys, so a user can mint a key for an indexer
  that can read the feed and read items and do nothing else.

The indexer calls it with the user's own agent key. No application
permissions, no service account. If the user's session lapses, the feed stops
for that user, which is the correct failure.

## 3. Stable ids, read back live

Every search and list result already carries the Graph id that `read_message`
and `read_file` accept. Keep that an invariant: any new tool that returns
items returns ids the read tools take.

That is what lets an outside index keep to one rule: it returns candidates,
and nothing reaches the agent until the item has been read again through this
server with the caller's own key. A hit that read refuses (access revoked,
folder deny-listed, label now blocked) is dropped. The index can be stale;
the answer can't be, because this server decides what comes back at the
moment it comes back.

## What does not change

Nothing in [what an agent can never do](what-an-agent-can-never-do.md)
changes. Both proposed tools are read-only, both run under the caller's
delegated session and agent-key narrowing, and neither stores anything.

## Open questions

1. Build `retrieve` now, or wait until a deployment with Copilot licensing
   asks for it.
2. Whether `list_changes` should also cover calendars and OneNote, or only
   mail and files to start.
3. How the admin console shows that an instance has issued change-feed keys,
   since a deployment's reviewers will want to know an outside index exists.
