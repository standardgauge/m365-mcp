# Search by meaning

Status: built, off by default. With the setting off, nothing below runs, the
tool is not listed, and a call to it is an unknown tool.

`search_by_meaning` finds a person's own mail and the shared SharePoint files
they can open by what they mean, not only by the words they use. "What have we
told this client about identity?" should find the message that says "MFA
rollout", which keyword search misses.

The server still keeps no content. A backend suggests items by id. Nothing it
suggests reaches the caller until this server has read the item again, live,
as the caller, in the same call, with every control the read tools apply. The
passage in each result comes from that read, never from the backend.

## Turning it on

| Setting | Meaning |
|---|---|
| `SEARCH_BY_MEANING_ENABLED` | `true` turns the tool on. Anything else, unset included, is off. Read on every call. |
| `SEARCH_BY_MEANING_BACKEND` | `index` (the default) or `work_iq`. Anything else answers every question by keyword. |
| `SEARCH_BY_MEANING_INDEX_URL` | HTTPS base address of the outside index. Unset, or not `https`, means the index is unavailable. |
| `SEARCH_BY_MEANING_INDEX_AUDIENCE` | The index's Entra audience. The server asks its managed identity for a token for `{audience}/.default`. |
| `SEARCH_BY_MEANING_INDEX_IDENTITY_CLIENT_ID` | Optional. A user-assigned managed identity to call the index with. Unset uses the system-assigned identity. |

The templates set the index's address and audience from
`searchByMeaningIndexUrl` and `searchByMeaningIndexAudience`, only when they
are given, and the app calls the index with its system-assigned identity. The
deployment refuses one without the other, since the server would take that as
no index and answer by keyword, and refuses a URL that isn't `https`, carries
user info, a query or a fragment, or names an address outside the private
ranges the sync copy's writer is held to
([index sync: settings](index-sync.md#settings)). The server itself only
requires `https` here; the template holds the console's and the questions'
index to the same private rule as the writer's.

Tags have settings of their own, off by default: see [tags](search-by-meaning-tags.md).
For a short-lived evaluation of an index, [`eval_search`](eval-search.md) runs
the same path without keyword search, for one marked agent key.

The tool spans two services. It is listed when either mail or SharePoint is on
for the tenant, for the person and for the agent key, and hidden when neither
is. Mail switched off for a person (the per-user mail switch) takes their
mailbox out.

## Backends

A backend answers one question: which items, in which partitions, might match.
It returns ids and a chunk number for each, never text.

- **`index`** is an outside retrieval index this server calls over HTTPS with
  its managed identity. It holds vectors, ids and dates for the mail of people
  who opted in and for sites an administrator picked, and no text.
- **`work_iq`** is a place for Microsoft's Work IQ retrieval. It is not built.
  Choosing it answers every question by keyword with the reason `unavailable`.

A backend can be wrong, stale or compromised without widening what anyone sees,
because the live read decides what comes back.

## What one question does

1. **Partitions from the session.** The server builds the list of places to
   search from the authenticated session, never from the caller:
   - the caller's own mailbox, if mail is open to them and their key and their
     mailbox is enrolled in the index;
   - each enrolled site that is on the tenant's allow-list by id, within the
     key's sites, and opens when the server tries it as the caller. That last
     check is cached for five minutes.

   The caller can narrow the list with `siteIds` and `includeMail: false`. They
   can't add to it. An empty allow-list, which lets a person browse every
   site, adds no site here.

   Until the enrolment record is in place (the opt-in for a person's mail and
   the site picker are separate changes), nothing is enrolled, no partition is
   sent, and every answer is by keyword with the reason `nothing_indexed`.

2. **Limits.** Each person may ask 30 questions in any ten minutes and 300 a
   day, across all their keys. The count is kept in Table Storage
   (`meaningQuestionCounts`, one row per person: the times of the questions
   asked in the last ten minutes, and the day's count), because the server
   runs as several replicas. The ten minutes are exact, not an estimate from
   fixed buckets. Past a limit, or when the count can't be
   read, the answer is by keyword.

3. **Meaning and keyword, side by side.** The backend gets the question, the
   partition list and any dates, and has ten seconds, counted from before the
   managed identity token is fetched. Keyword search runs at
   the same time, as the caller: the question's words, each quoted on its own,
   over their own mail and over SharePoint, limited to the sites they may read.

4. **Merge by rank.** Reciprocal rank fusion. An item both found ranks higher,
   and `foundBy` says which found it.

5. **Live read.** The best 16 are read live as the caller. If fewer than 8
   pass, the next 16 are read, once, four at a time. A read that takes longer
   than eight seconds is given up on and cancelled, every Graph request in it
   with it: the item, its folder name, its label and any download. Anything in
   a read that can't be cancelled keeps that read's place among the four until
   it ends, so a read given up on never runs beside four more. A file is downloaded only up to the size its text could
   be cut from (1,000,000 bytes of plain text, or the extractor's input limit,
   20 MB by default), counted on the bytes as they arrive. A file larger than
   that is judged by its label alone, as a listing judges it, and comes back
   with no passage.

6. **Answer.** Up to 8 results, no more than three from one sender, thread or
   document in the first pass, then filled in order. Each carries the ids the
   read tools take, title, date, author, and the matching passage cut from the
   text just read. A message's id is its immutable id, the form the index
   holds, which `read_message` takes
   ([immutable message ids](index-change-feed.md#immutable-message-ids)). If a file changed after its partition last synced, the
   passage is the chunk sharing most words with the question, marked
   `changedSinceIndexed`.

The answer also says how old the oldest searched partition is (`index.oldestSync`)
and how many partitions were searched. Beside them, `index.mailbox` gives the
caller's own mailbox as the index reported it: whether it was searched, its
last successful sync, its coverage as a whole percent, and whether its first
pass has finished (`firstPass`, `running` or `finished`). The first-pass state
goes everywhere the coverage does, because the figure means little before the
first pass finishes. A mailbox that wasn't searched shows `coverage: null` and
`firstPass: "running"`. While the mailbox's first pass is still running, a note
says search by meaning may miss some of it.

A site gets its age and nothing else. `index.sites` lists each site asked
about, in the order asked, with whether it was searched (`searched`), its last
success (`lastSuccess`) and whether it is stale (`stale`). The index gives a
site's last success rounded down to the hour, and never its coverage: opening a site doesn't mean
opening every file in it, and anything counted over its files would move with
files the caller can't see. This server never asks the index's `status` for a
site's coverage to put in an answer; that figure is the console's, for an
administrator.

A searched partition whose last success is more than three hours before the
question is named as stale: `index.mailbox.stale` for the mailbox, and
`stale` on its entry in `index.sites` for a site. It is still searched and the answer
still goes out, with a note saying recent changes there may be missing.
Staleness is worked out from the last success the index gave, so a site, whose
time is rounded down, can be named stale up to an hour early and never late. A
partition that has never synced has no age to judge and isn't named stale; its
`lastSuccess` is null.

## When the answer is by keyword

The caller always gets an answer unless the call itself is refused. When the
backend can't help, the keyword hits go through the same live read, and the
answer says `answeredBy: "keyword"` with one of these reasons:

| `keywordOnlyReason` | When |
|---|---|
| `unavailable` | The backend is down, unconfigured, answers something malformed or with another protocol version, is `work_iq`, or the limit count can't be read |
| `person_limit` | The person is past their limit, by this server's count or the index's |
| `busy` | The index is at its limit for questions running at once, or throttles |
| `deadline` | The index didn't answer within ten seconds |
| `sites_loading` | The question names a site while the index is still reading a site index into memory, after a restart, a failover or a new build. The note asks the person to ask again in a minute or two and names no site |
| `nothing_indexed` | No partition this caller can search is enrolled |

## Refusals

A call the server won't answer at all is an error that starts
`Refused (<code>)`:

| Code | When |
|---|---|
| `question_empty` | No question |
| `question_too_long` | Over 1,500 characters |
| `too_many_sites` | More than 50 sites would be searched. The caller is told to name sites in `siteIds`. Nothing is dropped silently |
| `no_service` | Neither mail nor SharePoint is open to this caller and key |
| `bad_argument` | A date that doesn't parse, `since` after `until`, or a malformed `siteIds` |

## The live read, and what a refused hit does

Every hit is read the way the matching read tool reads it: a message from the
caller's own mailbox, by its immutable id, with the folder it is in now checked
against the deny-list, a file
through its site and drive with its path checked, and both through the
sensitivity label gate, fail-closed. A refused hit is never returned, never
mentioned and never counted. Each refusal has a code, and the code decides
whether the index is told to forget the item:

| Code | When | Index |
|---|---|---|
| `not_in_own_mailbox` | The message isn't in the caller's mailbox | Forget it now |
| `file_unavailable_to_caller` | The file isn't there, or the caller can't open it | Keep. It says something about the caller and nothing about the file |
| `policy_blocked` | A folder or path denied, or a label blocked, by administrator policy: the deployment default or the global list | Forget it now |
| `key_or_personal_rule` | Refused only by this key's narrowing, or by the person's own deny entries or blocked labels | Keep |
| `read_throttled` | Graph throttled the read | Keep |
| `read_timed_out` | The read took too long | Keep |
| `label_unreadable` | The item's label couldn't be read | Keep |
| `read_failed` | Graph failed for another passing reason | Keep |
| `policy_unavailable` | The deny-list or label store couldn't be read | Keep |

The last five mean the server couldn't decide, so the answer says it may be
incomplete, and gives no number: a count of unchecked items could hint at
something the caller can't open. The first four say nothing to the caller at
all. The caller isn't told that policy refused a hit, because that would
confirm the item exists.

Forgetting is best effort and bounded at three seconds. An index that misses a
forget still drops the item on its own schedule.

Every refusal is in the audit log under `search_by_meaning`, with the item's
ids and the code, and never the question.

## The index protocol

Each call is a JSON `POST` to `{SEARCH_BY_MEANING_INDEX_URL}/{call}` with a
bearer token from the managed identity. Every body carries `contract`, the
protocol version, now `8.0.0`; an answer with another major version is read as
unavailable. Since 7.0.0 the index's report on the asker's own mailbox also
carries its coverage and whether its first pass has finished, and a site's
report carries its last success to the hour and nothing else; the answer shows
them as above. Since 8.0.0 `find` can refuse a question that names a site with
`sites_loading` while a site index is still loading, which is answered by
keyword as above. An answer is read to at most 1 MiB, counted on the bytes as they
arrive and before any of it is parsed; a longer one is cut off there and read
as unavailable. The server makes two calls:

- `find`: `{ contract, person, question, partitions, dates?, boostTags?,
  filterTags? }`. A partition is `{ kind: "mailbox", owner }` or
  `{ kind: "site", site }`. `boostTags` and `filterTags` are tag numbers, sent
  only with tags on and only for entries the caller can open
  ([tags](search-by-meaning-tags.md)). The answer is
  `{ contract, ok: true, candidates, partitions }`, where each candidate names
  its partition, its source (`{ kind: "mail_folder", folderId }` or
  `{ kind: "drive", driveId }`), its item id, chunk number and rank, and, when
  the find filtered by tags, `tagMatch`; each partition report says whether it
  was searched and when it last synced, and a mailbox's also carries
  `coverage` (a whole percent or null) and `firstPass`. A mailbox report
  without both, a site report carrying either, or a site's last success that
  isn't on the hour doesn't fit the contract, and the answer is read as
  unavailable.
- `forget`: `{ contract, partition, items }`, each item its source, id and
  reason, `not_in_own_mailbox` or `policy_blocked`.

A refusal is `{ contract, ok: false, refusal: { code, kind } }`. The answer is
checked field by field. A candidate in a partition the server didn't send is
dropped before anything is read. The index never calls this server.

## What it doesn't do

- It doesn't search anyone else's mailbox, a shared mailbox, OneDrive or Teams.
- It uses tags only when they are turned on ([tags](search-by-meaning-tags.md)).
- It never returns text the backend supplied, and the backend never sees an
  answer.
- It logs no question. A test fails the build if one reaches a console line or
  an audit row.

## The access test

Two people whose access differs ask through the real endpoint, on every change,
against a fake Graph that enforces who may open what and an index that holds
more than either may open. Any trace of an item the asker can't open, in an
answer, an error, a count, a citation or a log line, fails the build, and CI
proves the test fails against a server with the live read removed, with the
wrong person's sign-in, or with a refused item counted. The same cases run
against a real tenant before a firm relies on the tool. See
[the access test](search-by-meaning-access-test.md).

See [threat model section 15](threat-model.md#15-search-by-meaning).
