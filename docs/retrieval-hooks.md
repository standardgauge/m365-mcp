# Retrieval: what this server offers an index, and what it keeps out

Status: proposal. Nothing here is built, with two exceptions. One: the batch read
and batch check an index's sync needs now exist as internal functions, off by
default, rather than as the `reconcile` tool section 2 proposes. They are not
tools and have no route ([index batch read and check](index-batch.md)).
The other: a `search_by_meaning` tool that asks an outside index for candidates and reads
every hit live, as section 3 describes, is built too, off by default
([search by meaning](search-by-meaning.md)).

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

> What was built differs from this proposal: the feed is an internal function
> of the server for its own index sync, not a tool, and reports refused items
> as removed. See [index change feed](index-change-feed.md).

An index has to learn what changed without re-reading the tenant. Graph delta
queries do that for mail folders and drives, but they do not carry what this
server's controls check. The folder deny-lists are path-based, and drive delta
never returns `parentReference.path`. On OneDrive for Business a deleted item
can come back with neither its name nor its path. A server that keeps no state
cannot tell, from a deletion alone, whether the item lived under a denied
folder. So the proposal splits the feed in two, and the server only ever says
something about an item it can check live at that moment.

- `list_changes` reports items that exist now and pass every control now.
- `reconcile` tells the index which of the ids it already holds have gone,
  whatever the reason: deleted, moved under a denied folder, newly labelled,
  access lost, or a deny entry added since.

Delta's own removal signals (the `deleted` facet on a drive item, `@removed` on
a message) are never passed through. A removal for an item the index never
held would name an item it was never shown, and the server cannot prove the
item was ever allowed.

### What each control can check, and where

Every row is a control the live path enforces today. The columns say where
the field that control needs comes from at each step.

| Control | Live list path | `list_changes`, item exists | `reconcile`, an id the index holds |
|---|---|---|---|
| Service on for tenant and agent key | Checked per call | Checked per call, against the source's own service and the `changes` service (below) | Same |
| Site allow-list (SharePoint drives) | Site id on the call | The drive's site, checked before delta is called. A site outside the list is refused whole. | Same, from the site id the index passed |
| SharePoint folder deny-list | `parentReference.path` on each item | Not in delta. One extra read per changed item (`GET /drives/{driveId}/items/{itemId}`, selecting `parentReference` and `name`), batched through `$batch`. An item that does not resolve, or resolves under a denied folder, is dropped. | The same read. Not found, or now under a denied folder: reported gone. |
| OneDrive folder deny-list | Same, on `/me/drive` | Same extra read, against the `onedrive` deny-list. Only the caller's own drive is offered, as in section 1. | Same |
| Mail folder deny-list | Folder name on the call | Delta runs per folder, so the folder is checked by name before delta is called, and a denied folder is refused whole. Messages carry their folder, so nothing per item is needed. | The message is read (`id`, `parentFolderId` only). Not found, or now in a denied folder: reported gone. |
| Sensitivity-label block | `LabelGate` drops the item, name and all | `LabelGate` on each surviving item, fail-closed. A blocked or unreadable label drops it. | Same gate. Blocked or unreadable now: reported gone. |
| Access the user has lost | Graph refuses the read | Graph does not return it | The read fails: reported gone |
| Key permission surface | The key's `services` and `readOnlyServices`, checked per tool | The call is refused unless it comes on an agent key that holds `changes`, and every service on that key, the source's included, is read-only (below). | Same |
| Source continuity across pages | One call, one source, no cursor | The cursor is bound to the caller, the agent key and the exact source, and the stored Graph link is checked against that source before it is followed (below). A mismatch is refused before any Graph call. | No cursor: each call names its source and ids |

A changed item the server cannot check is dropped, never reported with less
checking. The cost is one Graph read per changed drive item, twenty to a
`$batch` request, on top of the delta page.

### `list_changes`

- takes a source (a mail folder, a SharePoint drive on an allowed site, or the
  caller's own OneDrive) and, after the first call, the cursor the previous
  call returned. It returns ids and the next cursor. Every id it returns is an
  upsert: the item exists and passed every row above when the call was made.
  Delta reports no difference between created and updated, so neither does
  the feed; the index tells them apart from its own state if it cares;
- returns ids only, never names, paths, content or subjects. The path the
  server read to check the deny-list is used and discarded. That is less, not
  nothing: an id, the fact that an item exists, and when and how often it
  changes are metadata, and a key that reads the feed learns them. That
  exposure matches what the live list tools already give the same key, which
  return names as well.

### `reconcile`

- takes a source and a batch of ids the index holds, and returns the ones that
  are gone. It reads each one live under the caller's token, exactly as the
  matching read tool would, and an id that read would refuse is gone;
- tells the caller nothing about an id beyond "you may no longer keep this".
  Gone and denied look the same, so a deny entry added later is not revealed
  as a deny entry;
- is how removals reach the index, so how fresh the index is about removals
  depends on how often the indexer runs it. Between runs the index still holds
  content for items that have been deleted or denied since. That copy is the
  deployment's, outside this server. It never reaches an agent through this
  server, because section 3 reads every hit back live first.

### Both tools

- are one service on agent keys, `changes`. A key without `changes` gets
  neither. A key with `changes` still needs the source's own service (`mail`,
  `sharepoint` or `onedrive`), so a key narrowed to mail learns nothing about
  drives;
- run only on a key that cannot write to the sources it reads. Agent keys
  narrow by service, not by tool (`services` and `readOnlyServices` in
  [agent API keys](agent-api-keys.md)), so holding `mail` would otherwise
  bring `send_mail`, `delete_message` and the rest of the mail family with it.
  Both tools therefore refuse a call, before any Graph request, unless every
  service the key holds is in the key's effective `readOnlyServices`, the
  sources and any other service alike. That is checked per call against
  `effectiveAgentKeyPolicy`, so a key edited to writable after minting stops
  working as a feed key at once. Minting a key with `changes` and any writable
  service is refused too, but the call-time check is the guarantee;
- do not narrow a key below service granularity. A read-only `mail` key also
  calls `list_mailboxes`, `list_folders_mail`, `search_mail`,
  `list_messages`, `read_message` and `get_attachments`; a read-only
  `sharepoint` key calls `list_sites`, `list_folders`, `search_sharepoint`,
  `read_file` and the list-item reads; a read-only `onedrive` key calls
  `list_onedrive` and `read_onedrive_file`. So an indexer key reads
  everything the same user could read through the services it holds, under
  every control in the matrix, and writes nothing. It is not limited to the feed,
  `reconcile` and the read-back. Tool-level narrowing for keys would close
  that gap and is a separate proposal (open question 4);
- keep nothing between calls. What has to survive between pages travels in
  the cursor, and the index's own state is the index's.

### The cursor

Graph hands back each page's continuation as an absolute URL
(`@odata.nextLink` or `@odata.deltaLink`) for one collection, and the client is
meant to replay it unchanged. If `list_changes` took that URL from the caller
and followed it, the source the policy checks ran against and the collection
actually read could differ: a caller could check a permitted folder and then
supply the delta link of a denied folder, another drive, or another user's
mailbox, and an absolute URL the server follows is also a request-forgery
boundary. So the caller never supplies a Graph URL.

- The cursor is issued by the server. It wraps Graph's link together with the
  caller (tenant and user object id), the agent key it was issued to, and the
  exact source (mailbox and folder id, or site id and drive id, or the caller's
  own drive id). The server encrypts and authenticates it with a key it holds,
  so a cursor that was edited, forged, or built by hand fails verification, and
  the Graph link inside is never shown to the caller.
- On every call, before anything reaches Graph, the server checks the cursor's
  authentication, then that its caller and agent key are the ones making this
  call, then that its source is the source the call names. Any mismatch is
  refused. A cursor issued to one key cannot be replayed by another key of the
  same user, and a cursor for one folder or drive cannot continue another.
- The source-level rows in the matrix (service, site allow-list, folder
  deny-list by name) are then checked against that bound source, on every page,
  not only on the first. A folder denied after the cursor was issued is refused
  on the next page.
- Before following the stored link, the server parses it and requires the
  `https` scheme, the configured Graph host exactly, and the delta path of the
  bound source: `/me/mailFolders/{folderId}/messages/delta`,
  `/drives/{driveId}/root/delta`, or `/me/drive/root/delta`. Anything else is
  refused, and the link is called with the caller's own token only.
- A refused cursor is refused whole. The tool returns an error and no ids, and
  the indexer starts that source again with no cursor and runs `reconcile` on
  what it holds. The same happens when the server's cursor key rotates, or when
  Graph reports the delta token expired: outstanding cursors stop working, and
  the recovery path is the one the index already has.

The cursor key is server configuration, not tenant content, so carrying page
state in the cursor does not change what this server keeps.

The indexer calls them with the user's own agent key. No application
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
changes. All three proposed tools are read-only, all run under the caller's delegated
session and agent-key narrowing, and none stores anything.

## Open questions

1. Build `retrieve` now, or wait until a deployment with Copilot licensing
   asks for it.
2. Whether `list_changes` should also cover calendars and OneNote, or only
   mail and files to start.
3. How the admin console shows that an instance has issued change-feed keys,
   since a deployment's reviewers will want to know an outside index exists.
4. Whether agent keys should gain tool-level narrowing, so an indexer key can
   be held to `list_changes`, `reconcile` and the read tools, or whether the
   read-only service surface described under "Both tools" is enough.
