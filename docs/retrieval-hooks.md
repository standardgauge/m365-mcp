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
- queries SharePoint and OneDrive only (`dataSource` `sharePoint` and
  `oneDriveBusiness`) and never `externalItem`. Copilot connector retrieval
  needs `ExternalItem.Read.All`, a scope this instance does not request, and
  connector items have no Graph drive identity for the controls below to act
  on. Adding connectors is a separate proposal with its own consent path;
- resolves every hit to a Graph identity before anything else. The API
  returns a `webUrl`, not an item id, and `read_file` needs `siteId`, `itemId`
  and, outside the default library, `driveId`. The tool resolves the URL
  through the shares endpoint (`GET /shares/{encoded webUrl}/driveItem`,
  selecting `id` and `parentReference`), under the caller's token, and drops a
  hit that does not resolve to exactly one drive item. A hit with no Graph
  identity cannot be checked against the allow-list or deny-list, so it never
  comes back;
- enforces each source with that source's own controls, never one for both.
  The two sources are separate services on this server, with separate deny
  lists, separate agent-key service policy and separate read tools, and a hit
  is checked as what it is:
  - a `sharePoint` hit goes through the post-filter `search_sharepoint` uses:
    the `sharepoint` service enabled for the tenant and the caller's agent
    key, the site allow-list on the resolved site, and the `sharepoint`
    deny-list. It is read back with `read_file`;
  - a `oneDriveBusiness` hit is kept only if it resolves into the caller's own
    drive (the resolved `driveId` equals `/me/drive`'s id), because
    `read_onedrive_file` reads `/me/drive` and nothing else. A hit in someone
    else's OneDrive that was shared with the caller has no read tool on this
    server that would serve it under the OneDrive controls, so it is dropped.
    A kept hit goes through what `list_onedrive` and `read_onedrive_file`
    enforce: the `onedrive` service enabled for the tenant and the caller's
    agent key, and the `onedrive` deny-list on the resolved path. It is read
    back with `read_onedrive_file`;
  - a source whose service is off for the tenant or the key is not queried at
    all, so a key narrowed to `sharepoint` gets no OneDrive extracts and the
    reverse.

  The result can never be more than the matching live path would return:
  `search_sharepoint` for SharePoint, `list_onedrive` for OneDrive;
- treats the API's extracts as content, as `search_sharepoint` treats its
  summary. Each hit goes through the same `LabelGate` drive-item filter before
  the tool returns it, and a hit whose label is blocked or unreadable is
  dropped whole, title and extracts both. The `sensitivityLabel` the API
  returns on a hit is not trusted in place of that check: the gate reads the
  label from the item itself, fail-closed, exactly as the search path does
  ([sensitivity labels](sensitivity-labels.md));
- returns, for each hit that survives, its source, the ids that source's read
  tool takes (`siteId`, `driveId` and `itemId` for `read_file`; `itemId` for
  `read_onedrive_file`), the title and the extracts, and leaves full content
  to the read tool;
- adds no scope to `GRAPH_SCOPES`. For SharePoint and OneDrive the API's
  documented delegated permissions are `Files.Read.All` and `Sites.Read.All`,
  which the instance already requests in their `ReadWrite` forms. Confirm that
  against the API's permission table before building, because a new scope
  breaks every deployment that has not consented to it (`AGENTS.md`).

A deployment without Copilot licensing simply leaves it off.

## 2. A change feed for an outside index

An index has to learn what changed without re-reading the tenant. Graph delta
queries do that for mail folders and drives. The proposal is a read-only tool,
`list_changes`, that:

- takes a source (a mail folder or a drive) and an opaque cursor, and returns
  item ids, the change type and the next cursor. The change type is `upsert`
  or `deleted`, nothing finer. Delta marks a removed item (the `deleted` facet
  on a drive item, `@removed` on a message) and reports everything else only
  as added or modified, so a stateless wrapper cannot tell created from
  updated. The index tells them apart from its own state, if it cares;
- returns ids only, never content or subjects. That is less, not nothing: an
  id, the fact that an item exists, and when and how often it changes are
  metadata, and a key that reads the feed learns them. The other controls
  below and the agent-key service exist because the feed is not harmless;
- reports no changes inside a folder deny-listed for the source's own
  service (`sharepoint` for a site drive, `onedrive` for the caller's drive,
  `mail` for a mail folder) or outside the allowed sites, so an index fed by
  it never learns those items exist;
- is its own service on agent keys, so a user can mint a key for an indexer
  that can read the feed and read items and do nothing else.

The indexer calls it with the user's own agent key. No application
permissions, no service account. If the user's session lapses, the feed stops
for that user, which is the correct failure.

## 3. Stable ids, read back live

Every search and list result already carries the Graph id that `read_message`,
`read_file` and `read_onedrive_file` accept. Keep that an invariant: any new tool that returns
items returns ids the read tools take. Where the upstream API does not return
one, as the Retrieval API returns only a `webUrl`, the tool resolves it to the
ids of the read tool for that source itself and drops whatever does not
resolve, or resolves to an item no read tool on this server serves under that
source's controls (section 1). It
never hands back a URL and leaves the caller to turn it into an id.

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
