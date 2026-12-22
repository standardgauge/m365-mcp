# Index change feed

Status: built, off by default. Turn it on with `MCP_CHANGE_FEED_ENABLED=true`.

The change feed tells a retrieval index, run by this server's own sync loop,
what changed in one mail folder or one SharePoint drive since it last asked.
It is an internal function of the server. It is not an MCP tool and not an
HTTP route, so nothing outside the server process can call it: no agent, no
agent key, no browser and no script. A test
(`src/__tests__/changeFeedNoSurface.test.ts`) fails if any function module
reaches it through its imports, or if turning it on changes the registered
routes or the tools `tools/list` advertises.

With the setting off, nothing changes: no tool, no route, no table, no Graph
call. The feed refuses every call with `disabled`.

Code: [`src/services/changeFeed/`](../src/services/changeFeed/).

## What a call returns

`readChanges(grant, source, cursor?)` reads one Graph delta page for the
source, as the grant's owner, and returns:

| Field | Meaning |
|---|---|
| `changes` | One entry per changed item: `upsert` or `removed`, with its id. An upsert also carries when the item last changed and, for mail, when it was received, so the sync loop can apply its own window. |
| `cursor` | An opaque handle for the next page. |
| `complete` | True when the handle stands for Graph's delta link: the source is caught up, and the next call returns only new changes. |
| `policyRevision` | The policy revision current when this page's rules were read. |

A *grant* is a person's opt-in that the sync loop reads through
([index grants](index-grants.md)). The feed takes its id, its owner's object id
and email, a Graph client holding the owner's own delegated token, and the
grant's own bounds. No application permission is used. With bounds, a folder
the grant never reads (Junk Email, Deleted Items, Drafts) is refused as
`source-refused`, and a message received before the grant's window is reported
`removed`, without its label being read.

A *source* is a mail folder in the grant owner's own mailbox, or a SharePoint
drive in a site. There is no mailbox parameter. Every mail request is to
`/me`, so the feed can't be pointed at another person's mail.

Pass no cursor to walk a source from the beginning. An optional `pageSize`,
1 to 200, asks Graph for fewer items a page than the default 50; the sync loop
asks for 20, one index write's worth. Writes are the caller's
to make idempotent: Graph can repeat a change, and a mail move arrives as a
removal from one folder and an addition to another, in either order.

## Every rule before an id leaves

An id and the time it changed are information about an item, so the feed
applies the same rules the live read tools apply before it returns any id.

**Whole-source rules, on every page.** A source that fails one is refused, and
no id comes back:

- the `mail` or `sharepoint` service is on for the tenant and not turned off
  for the owner;
- for mail, the owner's mail indexing switch is not off, and the folder's
  current display name is not on the mail deny list (default, global, or the
  owner's own). The name is read fresh on each page, so a folder renamed into
  a denied name is refused from its next page;
- for a drive, its site is on the site allow-list, and the drive is in that
  site. An empty allow-list lets the live tools see every site; it lets the
  feed see none, because a site is indexed only when an administrator picked
  it.

**Per-item rules.** A changed item that a rule refuses is reported as
`removed`, the same as a deletion, so the index drops it and the feed never
says which rule applied:

- a mail message whose sensitivity label is blocked, or whose label can't be
  read when label blocking is on (the same label gate `read_message` uses);
- a drive file under a deny-listed folder. Delta returns no path, so each
  changed file is read once for its place in the drive, and matched with the
  ancestor-folder rule `search_sharepoint` uses;
- a drive file whose label is blocked or unreadable;
- a drive file the owner can no longer read.

Folders and the drive root are not reported. Deletions are passed on as
`removed`.

**When a rule can't be read.** The deny lists, the label policy, the service
settings and the revision are read before the page is judged. If any of them
can't be read the page is refused (`policy-unavailable`) rather than judged
without it, and the cursor doesn't advance. The mail indexing switch is one
of these. Each is read once a page, strictly: the live tools' helpers read an
unreadable deny list or switch as "denied", which here would stop the source
(`source-refused`) instead of retrying it, so the feed doesn't use them. The
label gate is handed the label policy the page read and doesn't read it again.

## Immutable message ids

Every Graph request the feed makes asks for immutable ids
(`Prefer: IdType="ImmutableId"`), so a message keeps its id when it moves
between folders and the index doesn't orphan an entry on every move. The
label checks run on the same ids. Drive ids are already stable.

So the ids an index holds are immutable ids, and every read that takes one
message by id asks Graph for immutable ids too. Graph promises to accept an
immutable id only on a request that carries the header, and a message's
default id changes when it moves, so a read without it could miss a message
the index still holds. These reads take either form:

| Read | Takes | Reports |
|---|---|---|
| `read_message`, and `GET /api/mail/messages/{id}` | A default id or an immutable id | The immutable id, as `id` |
| `get_attachments`, and `GET /api/mail/messages/{id}/attachments` | A default id or an immutable id | Attachment ids, which the same message id form reads back |
| The `search_by_meaning` live read | The index's immutable ids, and the ids its own keyword search reports | The immutable id, as `messageId` |
| The [batch read and check](index-batch.md) | The ids the feed reported | The id it was given, as `itemId` |

An immutable id finds the message in whatever folder it is in now, and every
one of these reads applies the folder deny-list and the label check to that
folder, not to the folder the index saw it in. A default id from before a move
finds nothing, as it always has. An immutable id changes only when a message
leaves the mailbox: moved to an archive mailbox, or exported and imported
again. `search_by_meaning` asks its keyword search for immutable ids as well,
so a message found by both the index and keyword search is one result.

The list and search tools (`list_messages`, `search_mail`) still report
default ids, and the write tools (`move_message`, `update_message`, the reply
verbs) send no id preference. Graph's documentation says an immutable id is
accepted with the header and says nothing either way about a request without
it, so a write given the immutable id `read_message` reports relies on Graph
resolving it there too. The tests here use a scripted Graph; they show what
each read sends and how it judges the folder, not what a live tenant answers.
The tests are
`src/__tests__/mailReadImmutableIds.test.ts` and the "immutable message ids"
cases in `searchByMeaning.test.ts` and `indexBatch.test.ts`.

## Cursors

Graph's place in a feed is an absolute URL. The server keeps it and gives the
index a random handle instead: `cf2_`, 43 base64url characters of random, and
22 of a tag, an HMAC-SHA256 keyed under the grant key over the grant, owner,
source and the random part. The index never sees or supplies a URL.

Each handle is bound to one grant and one source:

- it is stored in table `IndexChangeCursors` under its grant's partition, so a
  handle from another grant is not found;
- its row names its source, and a call naming another source is refused;
- the URL is encrypted with AES-GCM under the grant key
  (`MCP_INDEX_GRANT_KEY`), with the table, grant, handle, source, owner and
  parent handle bound in as additional data, so a row edited or copied in
  storage fails to decrypt. Not the session store's data key: the sync copy
  runs the feed and must not hold that one.

Each of these is refused as `cursor-invalid` before any Graph request: a URL
in place of a handle, a string shaped like a handle that was never issued, a
handle from another grant, and a handle used against another source. The tag
is checked before the table is read, so these are told apart from a handle
this server issued for the grant and source without its row.

**Before following a stored URL**, the server checks it again, and it checks
each URL Graph returns before storing it. It must be `https`, on
`graph.microsoft.com` exactly, with no port, user info or fragment, and its
path must be the v1.0 delta path of the bound source:

- `/me/mailFolders/{folderId}/messages/delta`, or the same under
  `/users/{ownerId}` for the grant's own owner;
- `/drives/{driveId}/root/delta`.

The shapes Graph writes for the same path are accepted: `mailFolders('{id}')`,
`microsoft.graph.delta`, and `delta(token='...')`. Anything else is refused as
`link-refused`. The URL is parsed once and the parsed form is what's followed,
so `..` and encoded separators are resolved before the check, not after.

**How long a handle lasts.** A handle stays valid until 8 days after its
successor is first used. Until then a sync pass that crashed can repeat a
step, and an index restored from a backup can carry on from where the backup
stopped. Using a handle also starts the same clock on the other handles its
predecessor produced, so a step that was repeated doesn't leave a branch
behind forever. A handle used after its clock runs out is refused as
`cursor-expired`, and the index walks that source again. Expired rows are
deleted the next time the grant uses the feed; a handle whose tag says it was
issued for the grant and source and whose row is gone is refused as
`cursor-expired` too, so an index restored from an old backup still walks the
source again. Handles issued before they carried a tag (`cf1_` and 43
characters) are still read; one whose row is gone can't be told from a
forgery, so it is refused as `cursor-invalid`. `deleteGrantCursors` deletes
all of a grant's rows; the sync copy calls it for a grant that has ended the
next time it is asked to read for that person.

When Graph no longer recognises the position (HTTP 410), the call is refused
as `resync-required`. Start the source again with no cursor.

## The policy revision

A rule change is not a change to any item, so Graph's delta feed never reports
one. The policy revision is a counter, one for the instance, in table
`IndexPolicyRevision`. It goes up after every settings write that can narrow
what is readable:

- the global and per-user deny lists, including blocked labels;
- the enabled services and the site allow-list;
- per-user service overrides and the mail indexing switch;
- a settings restore.

The deployment's default deny folders, paths and blocked labels come from the
environment, so the counter also holds a digest of them and goes up when a
restart brings different defaults. The feed runs in the sync copy, so these
are the sync copy's settings; the templates give it the answering app's own
([sync copy: default deny entries](sync-copy.md#default-deny-entries)), so a
grant is held to the same defaults and both copies compute the same digest.
An edit made directly in storage, around
the server, does not raise it. The index's own deadline for rechecking what it
holds covers that case.

Every page carries the revision read *before* that page's rules, so a page
never claims a newer revision than the one it was judged by. A new revision
tells the index to recheck what it holds.

A settings write never fails because the revision couldn't be raised. The
server logs `ALERT policy revision not raised` instead. Alert on that line the
way the [operations runbook](operations-runbook.md) alerts on a settings
change with no snapshot.

## Rate

At most two Graph requests per grant are in flight, however many replicas run,
and Graph is asked for 50 items a page. Two pieces hold that.

**In a process, a limiter on the Graph client.** Every request the feed sends
for a grant (the source checks, the delta page, the drive path reads and the
label gate's reads) takes one of two slots keyed by the grant's id, and every
page read for that grant in the process shares them. Two folders of one
mailbox read at once share two slots between them. A streamed file body read
for its label holds its slot until the body has been read
(`grantLimiter.ts`).

**Across processes, a lease on the grant.** Only the process holding a
grant's lease reads it (`grantLease.ts`). The lease is one row per grant in
table `IndexGrantLeases`. A process takes it for its first page read of a
grant, shares it with its other page reads of that grant, and deletes it when
the last one ends. A second replica that finds it held refuses the read as
`grant-busy` before any Graph request, and its caller tries the same cursor
later. The lease lasts 60 seconds and its holder renews it every 20, each
renewal conditional on the row's ETag from the holder's own last write, so a
renewal that succeeds proves nobody took the lease in between. A replica that
dies stops renewing, and after 60 seconds another can take the lease over.

The lease is also a fence. Each request, once it has a slot and just before it
is sent, checks that the lease's last confirmed expiry is more than 15
seconds away. Nobody else can take the lease over before that expiry, so a
request sent under the check overlaps another holder's only if it is still
running 15 seconds later or the replicas' clocks are 15 seconds apart. A
renewal that fails for any reason, storage down included, never extends the
confirmed expiry, so a holder that can't reach storage stops sending within 45
seconds. Once the fence has held a request back, it holds back every later one
for that lease, and the page checks it once more before it mints a cursor. A
label check the fence held back would otherwise read as a refused item and be
reported `removed`; this way the page is refused instead, and the cursor
doesn't move.

A changed drive file costs one extra read for its path, plus the label gate's
reads when label blocking is on. The gate takes the label Graph reports and
does not read the file's bytes, as on a folder listing: the feed returns ids
only, and the [batch read](index-batch.md) judges the label inside a file
before any of its content reaches the index. A changed message costs one read
for its label when label blocking is on, and none otherwise.

## Refusals

| Reason | What it means | What the caller does |
|---|---|---|
| `disabled` | The feed is off on this instance. | Nothing. |
| `cursor-invalid` | Not a handle this grant was issued for this source. | Don't follow it, and don't walk the source in its place: leave the source until the index sends a cursor this server issued, or none. |
| `cursor-expired` | The handle's clock ran out. | Walk the source again. |
| `link-refused` | A stored or returned URL isn't this source's delta feed on Graph. | Walk the source again; report it, since Graph shouldn't do this. |
| `source-refused` | A whole-source rule refuses it. | Stop syncing the source; the index's recheck drops what it holds. |
| `policy-unavailable` | A rule couldn't be read. | Try the same cursor later. |
| `resync-required` | Graph lost the position. | Walk the source again. |
| `grant-busy` | Another replica is reading the grant, or this one lost its lease mid-page. | Try the same cursor later. |
