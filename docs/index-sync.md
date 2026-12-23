# The index sync loop

Status: built, off by default. It runs only in the [sync-only copy](sync-copy.md),
and only with `MCP_INDEX_SYNC_LOOP_ENABLED=true`. With the setting off nothing
here runs, and the copy that answers people never runs it, whatever its
settings say.

The loop keeps an outside retrieval index current with opted-in people's mail
and the shared sites an administrator chose. This server makes every call and
the index makes none back. The loop asks the index's writer what is due,
checks that it holds a live grant for that person, or that the site is chosen,
with the same opt-in number, reads the changes as the grant's owner or as the
sync copy's [site identity](index-sites.md), cuts them into clean chunks and
sends them. The index decides what is due and this server decides what may be
read.

It is not a tool and not a route. The sync copy has no address, no tools and no
sign-in, so nothing outside the process can reach the loop, and nothing it does
can slow anyone's own request: the copy that answers people never runs it.
`src/__tests__/indexSyncSurface.test.ts` follows every import from every
function and MCP module and fails if one reaches the loop, and checks that the
function loader starts it in the sync copy only.

Code: [`src/services/indexSync/`](../src/services/indexSync/).

## Before each ask

The policy revision rises whenever the allow-list, the deny-list, the blocked
labels or a grant owner's own rules change. Before it asks what is due, the
loop sends the revision as a `policy_revision` call of its own when it has
risen past the last one the index acknowledged from this process, and not
otherwise. It remembers that one in memory only, so after a restart its first
ask sends the revision again. `due` and every message under a work carry the
revision too, so when the call is refused or goes unanswered the loop asks
anyway, and sends the call again before its next ask. An answer naming a
revision below the one sent counts as unanswered: it hasn't acknowledged
that one.

The loop reads the setting and the switch again after the call comes back.
A stop or a switched-off switch that lands while the call is with the writer
means `due` isn't asked: the call is the last thing sent.

The workers of one copy share what the index acknowledged, so only one of
them sends the call at a time. A worker that finds the call already out for
the same revision or a higher one waits for its answer instead of sending its
own, then reads the setting and the switch again like the worker that sent it.

## What one work does

The index hands out one partition at a time and holds it for that caller for
ten minutes. Each handing out comes with a random lease, and every message the
loop sends for the work carries the lease, the partition's epoch, the opt-in
number and the policy revision. The index refuses a message whose lease isn't
its newest for the partition, or whose hold has ended. In order, the loop:

1. **Opens the person's grant** with the opt-in number the index named
   (`openGrantForSync`, [index grants](index-grants.md)). Opening checks this
   server's own stop record, the number, the lifetime and the 14-day rule
   before the refresh token is redeemed. Without a live grant carrying the same
   number, nothing is read and nothing is sent.
2. **Or, for a site, opens the chosen site** in a sync cycle, under the
   opt-in number on its chosen row ([below](#a-chosen-sites-work)). The steps
   after this one work the site's drives where they say folders.
3. **Sends the whole list of folders it walks**, after policy, before anything
   else, in parts of at most 5,000, within the five minutes the index allows.
   A folder is on the list only when every rule the change feed applies to a
   whole folder passes: the `mail` service on for the tenant and the person,
   the person's mail indexing switch, Junk Email, Deleted Items and Drafts left
   out, and the folder's name not on the mail deny list. Nothing inside an
   excluded or denied folder is listed, not even its children. A rule that
   can't be read refuses the list rather than send one short by a folder, and
   so does a Graph answer that can't be read whole: a page with no list of
   folders, a folder with no id, no name or no child count, a next link
   that is there but unusable (null included), or more pages than the list
   can need. A next link is followed only when one check proves it is the
   next page of the listing being paged: the same listing (not another
   folder's children, a folder, or another person), and exactly one of
   Graph's paging positions, a `$skiptoken` that listing hasn't followed or a
   `$skip` equal to the folders that listing has read so far, counting pages
   reached by `$skiptoken` too.
   A link with no paging position, one that repeats, goes back, overlaps
   folders already read or skips ahead, refuses the list. Every page is requested only after the same
   check as any other step (the loop stopping, the switch, the setting and
   the hold), so a hold or stop that lands part way through a long list ends
   it before its next page. A
   mailbox with more than 50,000 folders sends only the marker that says so.
4. **Runs the check pass.** For each item the index asked about, the batch
   check answers allowed, removed or try again, as the grant's owner. An item
   in a folder no longer on the list is removed. A due answer may name up to
   200 items to check. The list is worked in groups of at most 20, in the
   order the index gave it, and each group's answers go back in one
   `check_results` call, carrying the work's partition, epoch, opt-in number
   and lease, before the next group is read, so a hold that runs out part way
   still leaves the earlier groups confirmed. Each item is answered once. Any
   refusal, or no answer, ends the work there and nothing more of the list is
   sent: the items left unanswered stay due and the index names them again on
   a later handing out. A due answer naming more than 200 doesn't fit and
   counts as the index being unavailable.
5. **Follows each folder** from the cursor the index holds for it, folders the
   index already follows first. A folder with no cursor, or whose cursor is
   dead, is walked from the start, which counts against the cap below. A
   cursor the change feed refuses as not issued for that grant and that
   folder (another folder's, another grant's, or a URL) is never followed and
   doesn't lead to a walk: the folder is left for the step and nothing is
   written for it, since a walk in its place would write the folder on the
   index's mistake. Each
   change feed page asks Graph for at most 20 items, one write's worth; the
   changed messages are read through the batch read as clean chunks, and the
   page goes to the index with its new cursor in one write. A page with a
   message the batch read couldn't give a verdict on is not sent, so the
   cursor never moves past a message that was neither sent nor removed; the
   next work tries the page again.

   **A pinned walk.** On the night a tag list change needs every item tagged
   again, the index pins a pass to one list version and hands each mailbox out
   with no cursors, which asks for a walk from the start. A mailbox too large
   to walk inside one hold doesn't start again in the next work: the index
   lists the cursors stored during the walk pinned to the same version, and
   the loop follows them like any other cursor. Only a folder with none is
   walked from the start, so each folder is walked from the start once a pass,
   and the cap below is asked once for it. A walk pinned to a newer version
   starts from the beginning again.
6. **Answers the weekly presence check** when the index marked the work due
   one, after the walk ([below](#the-weekly-presence-check)).

A work ends early on a refusal that means it is over: `epoch_changed` (the
partition was cleared), `lease_lost` (the hold ended or the partition went to
another caller), and `target_stopped`. On `target_stopped` the loop also ends
the matching grant here (`recordIndexStop`), so a stop holds on both sides.

### What a stop guarantees

How far a stop reaches depends on where it was made.

- **A stop made on this server is never read past.** Opting out, an
  administrator, the webhook and the 14-day rule all write this server's stop
  record first. The grant checks that record when it opens, again before
  every operation, and again before every Graph request it sends: each page
  of the folder list, each item of a batch read or check, each page of the
  feed, and the lookups that open it. So a stop that lands after the work was
  handed out still comes before the first Graph request, and one that lands
  part way through an operation comes before its next request. Only a
  request already sent when the stop landed (at most the grant's two in
  flight) is answered. The session then stays refused, and the operation the
  stop cut short is refused whole rather than reported as failed items.
- **A stop the index makes on its own can cost one folder-list read.**
  This server hears of it only as `target_stopped` on its next call to the
  index. The contract has no call that asks whether a target is still live
  before a read, and the source list has to be read before it can be sent.
  So a stop that lands on the index between `due` and `sources` lets the
  folder list be read once. That read is folder ids and names, no message,
  and it is never sent. The refusal ends the work and the grant here, and
  nothing more is read. A stop that lands mid-walk works the same way: at
  most the page already being read, never a page after the refusal.

Closing the second gap entirely would take a pre-read call in the contract.
Even that would only shrink the window, because a stop can still land between
the call and the read.

A work that ran out of hold after the index took its list still counts as a
successful sync for the 14-day rule: a large mailbox takes many works.

## The weekly presence check

Once a week the index marks a partition's work as due a presence check
(`presenceCheck: true`). After the walk, the loop picks up to 20 items that
changed between an hour and 30 days ago, that policy allows and that have
text, and sends them as `presence` under the work's lease. The index answers
which of them it stores, and keeps the date and how many were missing. Left
unanswered for 8 days, or with more than one missing, its presence signal
goes to alert.

How the pick is made:

- **Where it looks.** The folders on the source list, in its order, which is
  breadth first, so the top-level folders where most mail sits come first.
  It looks in at most 25 folders and stops as soon as it has 20 items.
- **What it reads.** For each folder, one listing of the newest messages whose
  last change falls in the window and that were received inside the grant's
  mail window (`MCP_INDEX_MAIL_WINDOW_DAYS`): ids and times, nothing more.
  Mail received before the grant's window is never listed, even when it was
  flagged or moved inside the change window; the query asks Graph for the
  bound and the listing drops any row Graph returns outside it
  (`src/services/changeFeed/recentMail.ts`). It goes through the grant like
  every other read: an operation against the daily cap, an audit row
  (`index.grant_recent`), the grant's lease and its two shared Graph slots,
  and never an excluded folder.
- **What it keeps.** Every candidate goes through the batch read, which
  applies the same policy as the walk: the service switches, the folder deny
  list, blocked labels and the grant's window. Only an item read with text
  is picked. One removed by policy, without text or too large is left out, so
  it never counts as missing.
- **What it sends.** Ids by folder, no content. A mailbox with nothing in the
  window sends an empty pick, which answers the check.

**A pick that couldn't be made whole isn't sent.** A listing or a read that
failed, or an item with no verdict yet, leaves the check unanswered for this
work. The index keeps the work due a check, so the next work makes it. A
short pick would have told the index all was well when it had only been asked
about less.

The check runs after the walk, so it asks about items this work may just have
written. A work that ends before its walk is done, on a hold that runs out or
a refusal, sends no check; the walk carries on in the next work and the check
with it. A refusal of the `presence` call itself ends the work like any other
(`target_stopped` ends the grant here too, and a busy answer makes the loop
back off), and the sync before it still counts as a success for the 14-day
rule.

## Two copies never work one partition

Four things keep two copies, or two workers in one copy, apart:

- **The index's hold.** It hands each partition to one caller at a time.
- **The lease.** A message under a lease the index has since handed out again,
  or whose hold has ended, is refused and stores nothing.
- **The loop's own deadline.** It stops starting reads and writes a minute
  before the hold ends, by its own clock, so it never reads a partition the
  index may already have handed to someone else. The hold's end is the earlier
  of ten minutes from the handing out and the `heldUntil` the index named, and
  the source list's own shorter limit never runs past it.
- **The grant's lease.** Only the process holding a grant's lease reads that
  mailbox ([index change feed](index-change-feed.md#rate)). The folder list,
  the batch read and the batch check now take it too, as the change feed
  always has, so even an overlapping hold can't put two readers on one
  mailbox.

## People come first

At most two Graph requests are in flight per mailbox, across every worker and
every replica: every request the loop sends for a grant takes one of the
grant's two shared slots, under the grant's lease. A throttled read stops
that folder for the rest of the work, and its page isn't sent. The loop runs in the
sync copy alone, a separate app, so its work never queues behind or ahead of
anyone's own request.

Each replica runs `MCP_INDEX_SYNC_WORKERS` workers, one partition each, 1 by
default and at most 4. When nothing is due a worker asks again in about a
minute; when the index can't answer it backs off from 15 seconds to 5 minutes.

## When the index says it is busy

The index can refuse any call as `throttled` or `unavailable`, and any refusal
can name how long to wait in `retryAfterSeconds`. The loop keeps to it on
every call, `due`, `sources`, `write`, `check_results` and `presence` alike:

- **On `due`,** the worker backs off before it asks again, as it does when
  the index can't answer, and for at least the wait named.
- **Part way through a work,** a busy or unavailable answer, no answer at
  all, or a wait named on any refusal ends the work, and the worker backs off
  the same way before it asks for the next one. It never follows a busy
  answer by asking for more work at once.
- **A part of the source list** the index couldn't commit goes again once,
  and a second refusal ends the work: at once when it was unavailable with no wait named, after the wait
  when one was named and still leaves time to finish the list, and not at all
  when it was throttled with no wait named or the wait runs past the list's
  deadline or the hold's. Then the work ends and the worker backs off. Stopping the loop
  during that wait ends the work: the part isn't sent again, and nothing more
  is read or written.
- **A stale tag list refusal on a write** is answered by sending the list
  again, as the tag list section below describes. When the refusal names a
  wait, the replacement goes only after it, and only when the hold still
  leaves time; otherwise the work ends and the worker backs off for the wait.
  The index's newest version is kept either way, so the next work's first
  write replaces it.

A wait is never shorter than the index asked, is spread up to a fifth longer
so workers turned away together don't come back on the same second, and is
never longer than 15 minutes, more than one hold. The protocol allows a wait
of up to a day; one odd answer can't park a worker that long.

Stopping the loop (a shutdown or a restart) ends a work at its next step,
whether or not it is waiting: nothing more is read or sent in that work,
and no new work is asked for. A stop that lands while the switch is being
read counts before the call that read was guarding.
Cursors only move with a write the index accepted, so the next holder picks
the partition up where it was.

## The firm-wide off switch

One row in table `IndexSyncControl` stops the loop for the whole firm. Every
step reads it first: before each ask, and before every read and every call in
a work. Setting it stops the loop at its next step, not at its next restart.
While it says stopped, workers read nothing and call nothing and look again
every ten seconds. No row means running; a row that can't be read, or says
anything but `running`, or a missing table, means stopped.

The switch is the only thing in its table, and the sync copy can only read
it: its storage identity holds Storage Table Data Reader on `IndexSyncControl`,
not Contributor, and in sync mode the code refuses a write to a table it only
reads before the request is built. So the workload the switch stops can't
delete or overwrite it, even if it misbehaves. The counts it does write are in
a separate table (below).

```bash
# Stop the loop now
az storage entity insert --auth-mode login --account-name <storage> --table-name IndexSyncControl \
  --entity PartitionKey=switch RowKey=firm state=stopped by=<you> --if-exists replace
# Let it run again
az storage entity merge --auth-mode login --account-name <storage> --table-name IndexSyncControl \
  --entity PartitionKey=switch RowKey=firm state=running by=<you>
```

The table is not in the [settings snapshots](settings-backup.md), so restoring
settings can't turn the loop back on. The switch stops reading; it ends no
grant. To end every grant at once, disable the grant registration's service
principal ([index grants](index-grants.md#the-grant-registration)).

`MCP_INDEX_SYNC_LOOP_ENABLED` is read on every step too. Changing it restarts
the app, so it is the slower of the two.

## The full-resync cap

The index asks for a full read of a folder by handing it out with no cursor.
One that misbehaves could do that on every handing out and have the loop read
everything again and again. So each folder may be walked from the start at
most once an hour and three times in 24 hours, the way a rebuild is capped. A
fourth inside 24 hours holds the folder and logs
`ALERT index full resync held`. The folder stays held until an operator
releases it by deleting its row in table `IndexSyncResyncCap`, which holds the
counts and nothing else:

```bash
az storage entity query --auth-mode login --account-name <storage> --table-name IndexSyncResyncCap --filter "held eq true"
az storage entity delete --auth-mode login --account-name <storage> --table-name IndexSyncResyncCap \
  --partition-key <PartitionKey> --row-key <RowKey>
```

A walk is counted before it starts. When the count can't be read or written,
the walk waits for the next work: it never starts uncounted. A folder that
already has a cursor, which is most of them most of the time, is followed
without asking. The grant's daily operation cap still applies on top
(`MCP_INDEX_GRANT_DAILY_OPERATIONS`).

A pinned pass asks once for each folder, because the next work carries on from
the cursors stored during the pass. An index that handed every pinned work out
with no cursors at all would meet the cap instead: the folder waits for the
hour and is held on the fourth walk inside 24 hours, so it can't make the loop
read a mailbox again and again.

## Where the index is

The loop calls the index writer with the sync copy's own managed identity, at a
private address only:

- **The image refuses to start** when the loop is on and the writer's URL isn't
  `https`, names a public address, or names a host with any public answer, or
  one that doesn't resolve (`src/startup/checkKeys.ts`).
- **Every connection checks again.** The connection's lookup resolves the name
  and refuses to connect when any answer is public, so a name that changes its
  answer after startup is refused at the next connection.
- **Private** means 10/8, 172.16/12, 192.168/16, the shared range 100.64/10
  and IPv6 unique local fc00::/7. Loopback and link-local, which includes the
  instance metadata endpoint, are refused.
- No redirect is followed, and an answer over 1 MiB is not read.

Every answer is checked field by field before the loop acts on it. One that
doesn't fit, or speaks another major version of the protocol, is the index
being unavailable: a misbehaving index can only make the loop wait. A cursor
the index hands back is an opaque handle the change feed issued for that grant
and that folder; anything else is refused before any Graph request, and the
loop leaves that folder for the step rather than walking it from the start
([index change feed](index-change-feed.md#cursors)).

## Tags

When the firm keeps a tag list ([search by meaning: tags](search-by-meaning-tags.md)),
every write carries the version of the list the index holds, and the loop keeps
the two sides in step. It reads the whole list with the sync copy's Graph
identity after a work is handed out, never before. When the list differs from
the last version the index accepted from it, the first write of the work
carries the list update. A stale refusal names the index's newest version, and
the loop sends the update again as replacing that one. A walk pinned to a
version carries exactly that version. A list that can't be read whole writes
nothing that work; the check pass still runs.

**Re-reading after a stale refusal.** The list may have changed between the
read at the start of the work and the refusal. So the loop reads it again
before it answers, and the replacement, and the page it rides on, describe the
list as it reads now. A list that can't be read whole the second time ends the
work. A refusal that names a wait is answered after the wait, while the hold
leaves time for it; otherwise the work ends and the loop backs off.

**The list kept for a pinned walk.** A walk pinned to a version tags every
item with that version's entries, even after the list has changed. The loop
keeps the entries of the last four versions the index accepted from it, in
memory only. A pinned work whose version isn't among them, after a restart or
once four newer versions have been accepted, is read back from the list only
when the list still reads as that version. When it doesn't, the loop sends
`pinned_list_lost` under the work and writes nothing; the index cuts that
walk short. A list that changed since the version the index last accepted
still rides on the pinned work's first write as an update. The writes go on
carrying the pinned version, and the new version is kept for a later walk
pinned to it.

**A mailbox write carries the whole list.** Each write carries the entries
its items are matched against by name. A mailbox's holder is a person, and the
grant reads only their mail: it can't open the list, so the sync copy can't
tell which entries that person may open. Mail is matched against every entry
on the list, as the sync copy reads it. The index stores only an entry's
number, and a question can filter only by entries the asker can open. The cost
of that choice: the index's database records that a person's mail mentions a
name whose entry they can't open, which an administrator of that database
could read. Nobody's sign-in gets a wider permission for it. A site's write
carries no entries yet ([below](#a-chosen-sites-work)).

## A chosen site's work

A site's work runs the same steps as a mailbox's, on the site's drives instead
of the person's folders, read with the sync copy's own site identity
(`src/services/indexSync/sites.ts`, [chosen sites](index-sites.md)). With
`MCP_SITE_INDEX_ENABLED` off, a site's work is not read and nothing is sent.

- **The cycle.** A site is read only inside a sync cycle (`startSiteCycle`),
  which checks the switch, the copy, the tripwire record, both permission
  alert rules, the tripwire itself and, while a label is blocked, label
  support ([each sync cycle](index-sites.md#each-sync-cycle)). Every worker
  of a copy shares one cycle. A work takes the current one only when it lasts
  past the work's own deadline, so a cycle never ends part way through a work;
  otherwise a new one starts, which runs the tripwire again. A cycle that
  couldn't start isn't tried again for five minutes, and until then every
  site's work is left unread. A refusal about the cycle, not one site (the
  switch, the copy, the tripwire, the label proof, the cycle's age), ends the
  cycle, and the next work starts a new one.
- **The opt-in number.** The console records the number of the site's
  `site_added` entry on its chosen row. The site is opened only while it is
  chosen, within its lifetime, under the number the index named; otherwise
  nothing is read and nothing is sent. The cycle then checks the allow-list
  and that the site is granted, lists its drives in full, and checks all of it
  again before every operation, the number included. A site renewed while a
  work is open refuses that work's next read as `opt-in-mismatch`; only work
  the index names under the new number reads it.
- **Suspend.** While an administrator has suspended the sync copy, or the
  newest switch row can't be read, no cycle starts, no site is opened and
  every operation of a work already open is refused as `suspended`, as a
  mailbox's are. The work is left unread, nothing is sent to the index, the
  tripwire isn't run and the cycle is kept. A cycle refused as suspended isn't
  held off for the retry wait, so after Resume the next work reads the site,
  still chosen.
- **Clears waiting for the index.** While a clear covering the site, or the
  whole firm, waits for the index to record it, the site is opened by nothing
  and every operation of a work already open is refused as `held`, as a
  mailbox's are. The work is left unread and the cycle is kept; the site reads
  again once the console releases the hold. A rebuild keeps the chosen row, so
  the hold is the only thing that stops a rebuilt site's reads meanwhile.
- **The source list** is the site's drives, as Graph lists them to the
  identity. The check pass answers an item named under a mail folder, or a
  drive that isn't the site's own, as removed, unread.
- **Ended sites.** A chosen site whose lifetime has run out is named with the
  ended grants on each `due`. While the chosen list can't be read, the loop
  doesn't ask.
- **A stop the index makes.** `target_stopped` ends the work. The chosen row
  is the console's, which the sync copy can only read, so nothing is recorded
  here; the stop holds on the index's side, and the console clears and stops
  the site on this one.
- **No presence check yet.** There is no listing of a site's recent files, so
  a site's weekly presence check isn't answered and stays due.
- **No tag entries.** A site's write carries none, unlike a mailbox's. So a
  site's pinned walk needs no list kept for it, and never reports one lost.
- **Library column text.** When `INDEX_SYNC_TAG_COLUMNS` names columns, each
  file sent with text carries the text its library holds in them, as read and
  in the order named, for the index to match against tag names. The batch
  read takes it from the file's list item after every control has passed
  ([index batch read](index-batch.md#library-columns)). A file whose library
  holds none in them carries none, and mail never does.

## Settings

| Setting | Meaning |
|---|---|
| `MCP_INDEX_SYNC_LOOP_ENABLED` | `true` turns the loop on in the sync copy. Needs `MCP_INDEX_GRANTS_ENABLED`, `MCP_CHANGE_FEED_ENABLED` and `INDEX_SYNC_ENABLED` on as well; the image refuses to start otherwise |
| `MCP_INDEX_WRITER_URL` | The index writer's base URL: `https`, at a private address |
| `MCP_INDEX_WRITER_AUDIENCE` | The Entra audience the writer checks tokens against |
| `MCP_INDEX_WRITER_IDENTITY_CLIENT_ID` | The client id of the user-assigned identity the sync copy calls the writer with |
| `MCP_INDEX_SYNC_WORKERS` | Partitions one replica works at once, 1 to 4. Default 1 |
| `MCP_SYNC_GRAPH_IDENTITY_CLIENT_ID` | The client id of the sync copy's Graph identity (`<appName>-sync`), which reads the tag list. Only when tags are on |
| `INDEX_SYNC_TAG_COLUMNS` | The library columns that hold a client, deal or subject, by internal name, separated by commas, at most 20. Unset reads none. The image refuses to start on a name that isn't an internal column name |

With `syncCopy`, the templates set the writer's three from two parameters,
each only when given: `mcpIndexWriterUrl` and `mcpIndexWriterAudience` set
`MCP_INDEX_WRITER_URL` and `MCP_INDEX_WRITER_AUDIENCE`, and
`MCP_INDEX_WRITER_IDENTITY_CLIENT_ID` is the sync copy's own identity,
`<appName>-sync`, whose principal id the index lets in. It isn't a
parameter: the sync copy carries only its own two identities and the
image-pull one ([what keeps the two apart](sync-copy.md#what-keeps-the-two-apart)),
so no other client id could get a token. The
deployment refuses one of the two without the other, and a URL the image
would refuse at startup wherever a template can tell: not `https`, user info,
a query or a fragment, anything after the host but a port from 0 to 65535, a
malformed IPv6 address, or an address outside the private ranges
([where the index is](#where-the-index-is)). A template can't resolve a name,
so a name passes and the image resolves it. It is stricter than the image in
four places: an IPv4 address must be four plain decimal numbers, an IPv6 one
must be in `fc00::/7` as written, in hex groups, a port is at most five digits
(so `:008443` is refused), and a name may hold only letters, digits, dots,
hyphens and underscores, with no label beginning `xn--`, so an international
name, punycode or not, is refused, and so is a percent-encoded one. The check is `infra/index-address.bicep`, held to
the image's by `src/__tests__/indexAddress.test.ts`. Set by hand on the
Container App instead, these settings are removed the next time the template
is applied without them.

The templates don't set `MCP_INDEX_SYNC_LOOP_ENABLED`,
`MCP_INDEX_SYNC_WORKERS` or `MCP_SYNC_GRAPH_IDENTITY_CLIENT_ID`. The
templates do create `IndexSyncControl` and `IndexSyncResyncCap`, and give the
sync copy's storage identity Reader on the first and Contributor on the
second, each on that table alone; an existing install gets them by applying
its template again with `syncCopy=true`. Without the switch table the switch
reads as stopped, so the loop does nothing.

## Checking now

Another system the firm runs can ask for items, or a whole mailbox or site,
to be checked now, through the [index changes webhook](index-changes.md). The
webhook lands on the answering copy, which keeps each ask in `IndexCheckAsks`
already split into `check_now` calls: one partition, and up to 200 items or
none for the whole partition.

At the start of each step, before it asks what is due, the loop sends up to
20 waiting asks, only while `MCP_INDEX_CHANGES_ENABLED` and
`MCP_INDEX_GRANTS_ENABLED` are on in the sync copy. Off, it reads no asks and
sends none, and it looks at the settings again before each ask. Each ask is
claimed before it is sent, so of all the workers and replicas that read it one
sends it and only that one settles it; a claim left by a worker that died goes
stale after five minutes and the ask is taken over
([one sender per ask](index-changes.md#check)). One for a partition without a live grant here is settled
`skipped` and nothing is sent. Taken, it is `marked`; refused for good,
`dropped`; refused as try again or unanswered, it stays and goes again, the
same request, at the start of the next step. The table is read every step
while it holds asks, and every 30 seconds while it is empty; a missing table
reads as empty. `check_now` carries no work fields and hides nothing: the
index lists the marked items first the next time it hands the partition out,
and the loop answers them as for any check.

## The contract

Every message between the loop and the index is fixed by the index's
contract, version `8.0.0`. The index publishes it as a kit: the messages and
their ceilings, the refusal codes, and the conformance cases each side has to
pass. The kit is copied in whole into [`src/contract/`](../src/contract/) and
never edited here; its manifest holds a hash of every file, and
`src/__tests__/indexContract.test.ts` fails if the copy differs from it or
from `INDEX_PROTOCOL_VERSION`. To move to a newer contract, copy the folder
in again, set `INDEX_PROTOCOL_VERSION` to its version, and do what the
contract's notes for that version ask of m365-mcp.

The same test runs the kit's m365-mcp conformance cases against this loop:
`SyncLoop`, `processWork` and the writer client as they are, with only what
sits behind a grant (the folder list, change feed, batch read and batch
check, and the presence listing) answered by a double over the kit's
synthetic fixture, and the asks to check now are kept in memory instead of in
`IndexCheckAsks`; a chosen site is answered by the same double, through the
work's site reader. 34 of the 36 cases pass, among them a list of 45 to check
answered in three calls, the weekly presence check, the policy revision sent
before `due`, `check_now` split into calls of 200 and sent again after a
passing refusal, files written under their own drive when two drives of a site
hold the same id, a site's ended grant, the list read again after a stale
refusal, a pinned walk tagged with its kept list that reports the list lost
after a restart, a handle the change feed didn't issue never followed, and a
file's library column text. The other 2 are listed in the test
with the reason each fails, and run as expected failures, so one that starts
passing has to come off the list:

- A mailbox write carries the whole list (see Tags), and a site's none. The
  case on the entries a holder can open expects only the entries the mailbox's
  person can open, which this contract version still says. It changes when the
  index's contract says what was decided for mail.
- The opt-in screen is the answering copy's console, whose own tests cover
  it. It isn't wired to this harness.

What 6.0.0 changed for this loop is the list to check: up to 200 a handing
out, where 5.0.0 allowed 20, so that 200 confirmations a hold keep a
20,000-item mailbox inside the recheck age. 6.1.0 lets pinned work list
cursors, which the loop already followed. 6.1.1 changes the index's side
only. 7.0.0 adds the asker's own mailbox coverage and first-pass state to
`find`, which the loop doesn't make. 7.1.0 adds `check_now` (above). 8.0.0 adds the `sites_loading` refusal on
`find` and `indexLoading` on a site's report on `status`, neither of which
the loop sees.

## What it doesn't do

- **A site's presence check and tag entries.** See
  [a chosen site's work](#a-chosen-sites-work).
- **Confirming pending stops with the index.** Passing a stop on is the
  answering copy's call, not the sync copy's.

The threat analysis is [threat model section 20](threat-model.md#20-the-index-sync-loop).
