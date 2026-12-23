# Index batch read and check

Status: built, off by default. These are two internal functions for the
[sync loop](index-sync.md) that keeps an outside retrieval index current,
which calls them through a person's [index grant](index-grants.md). Turning the
setting on changes nothing a caller can see.

An outside index stores vectors for pieces of a person's mail or a site's files.
It never holds the text for long and never returns it: when it answers a
question it names an item and a chunk number, and this server reads the item
again live, as the person asking, before anything goes back. That design needs
two things from this server, and this page describes them.

- **A batch read** that turns up to 20 items into clean text cut into numbered
  chunks, and cuts the same way on the live read, so a chunk number means the
  same words at both ends.
- **A batch check** that says, for up to 20 items the index already holds,
  whether each is still allowed. It returns no content. With a label blocked
  it may read a file's bytes to check its label, as below.

Neither is a tool or an HTTP route. They live in `src/services/indexBatch.ts`,
register nothing with the Functions host, and no route, tool, admin or startup
module imports them. `src/__tests__/indexBatchSurface.test.ts` holds all of
that, including that the advertised tool list is the same with the setting on
and off.

## Turning it on

`INDEX_SYNC_ENABLED=true` on the Container App. Anything else, unset included,
is off, and both functions refuse before reading anything. The setting is read
on every call, so turning it off takes effect at once.

## What a batch covers

One source per batch: one mail folder of the grant owner's own mailbox, or one
drive of a site. The functions take a Graph client holding the owner's
delegated token, so every read is a read the owner could make themselves. No
application permission is involved and no scope is added.

## Controls, before any content

Both functions apply, in this order, before a body or a file is read:

| Control | Mail | Site files |
|---|---|---|
| Service switched on for the tenant, and not off for the owner | `mail` | `sharepoint` |
| Mail switched on for the owner (the per-user mail switch) | Yes | |
| Site allow-list | | The site must be on the list by id |
| Deny-list | The folder's name, as `read_message` checks it | The file's path, as `read_file` checks it |
| Sensitivity labels | The label Exchange stamps on the message | The label Graph reports, and the label inside the file's bytes (below) |
| A grant's own bounds, when an [index grant](index-grants.md) hands them over | Junk Email, Deleted Items and Drafts are refused whole; a message received before the grant's window is `removed` before its label or body is read | |

The allow-list is read more strictly than on the live path. A read tool treats
an empty allow-list as every site. Here a site has to be on the list, so
removing the last site empties the index instead of widening it.

Message ids are the immutable ids the [change feed](index-change-feed.md#immutable-message-ids)
reports, and every message read here asks Graph for immutable ids, so a
message the feed named is found after it moves. A default id works too.

An item also has to be in the source the batch names: a message whose folder
isn't that folder, a file from another drive, a folder rather than a file, or
an item that is gone, is `removed`. A message is checked again after its body
is read, so one moved between the two reads returns nothing.

## Outcomes

| Outcome | Read | Check | Meaning |
|---|---|---|---|
| `changed` | Yes | | Allowed. Carries the chunks, a content version, the item's date and its names for tag matching, and for a file the text of its library columns named for tags |
| `allowed` | | Yes | Allowed. Nothing else |
| `removed` | Yes | Yes | Gone, elsewhere, or refused by a control. The index deletes it |
| `try_again` | Yes | Yes | No verdict now, with a reason code. The index keeps it and asks again |

A refusal and a deletion look the same, so the index never learns that a deny
entry or a label exists.

`try_again` covers Graph throttling or failure, policy storage that can't be
read, a label that can't be read, and a text extraction that may succeed later.
**A label that can't be read is never `allowed`**, and storage that can't be
read is never `removed`: the first would index what policy may refuse, and the
second would empty an index during a storage outage. The index's own deadline
deletes anything that stays unconfirmed.

Once Graph throttles a batch, the items not yet started come back `try_again`
without a call. At most two Graph requests are in flight per batch.

A batch read holds a bounded amount of text. A message body or text file over
1,000,000 characters is never cleaned or cut, and such a text file isn't
downloaded. An item like that, a file over the extraction size limit, one
whose extraction was cut short, or one whose chunks come to over 200,000
characters is `changed` with no chunks and `tooLarge: true`. A whole batch returns at most 2,000,000 characters of
chunks: the item that would pass that is `try_again` with reason
`batch_full`, and so is every item not yet started. Ask for those again in the
next batch.

### A file Graph reports no label for

Graph's label lookup can answer with an empty list for a file that carries a
label, for hours after it was labelled
([sensitivity labels](sensitivity-labels.md#a-label-microsoft-hasnt-registered-yet)).
So with a label blocked, an empty answer is checked against the label inside
the file, read within the same inspection bound as a search hit and never
returned. A read does this on its way to the text. A file it can't check is
`try_again` (`label_unreadable`), never `allowed`.

To spare a check the download, a read returns `labelCheck` on a file whose
own bytes it judged: an opaque token, a MAC under the server's session key
over the file's path, its last-modified time and the blocked-label list.
Keep it with the item and pass it back to `batchCheck` (`labelChecks`, by
item id). A check trusts Graph's empty answer only while the token still
matches. A file changed since that read, or a blocked-label list changed since,
gives a different value, so its bytes are read again. The token says nothing
about which labels are blocked. A read that took Graph's word for an allowed
label, or didn't get the whole file, returns no token, and a later read
replaces it. With no label blocked, a check makes no label call either way.

An allowed file with no text to take (a format the server can't extract, or
an encrypted one the label gate let through) is `changed` with no chunks, so the index keeps it confirmed without
storing anything for it. With label blocking on, an encrypted file whose label
can't be read is `try_again`, as above.

## Clean text

**Mail** keeps the sender's own words
([`indexMailText.ts`](../src/services/indexMailText.ts)). From HTML it drops a
`<blockquote>`, the containers Outlook, Gmail, Yahoo and Thunderbird put round a
quoted message or a signature, and everything after Outlook's reply marker. From
the text, HTML or plain, it drops everything from a reply or forward header on
("On ... wrote:", "-----Original Message-----", a From/Sent block), lines quoted
with `>`, everything from the `-- ` signature delimiter or a mobile sign-off on,
and short paragraphs that are a confidentiality notice, an external-sender
banner or an unsubscribe footer. A signature typed as plain text with no
delimiter is kept, since cutting it would take a guess that sometimes cuts what
the sender wrote. The subject isn't part of the text; it comes back separately,
for tag matching.

**Files** are extracted with the same sandboxed extractor `format: "text"` uses
([threat model section 12](threat-model.md#12-text-extraction-from-untrusted-files)):
Word, PowerPoint, Excel and PDF, and text files as UTF-8.

## Chunks

[`indexChunks.ts`](../src/services/indexChunks.ts) is a pure function of the
text, so the same text gives the same chunks on any replica on any day:

1. Normalise: NFC, `\n` line ends, invisible characters removed, spaces
   collapsed, lines trimmed, at most one blank line in a row.
2. Split into paragraphs at blank lines, and pack whole paragraphs together up
   to 1,600 characters, about 400 tokens.
3. Cut a paragraph over 2,000 characters at sentence ends, and a sentence over
   2,000 at a space. No chunk is longer than 2,000 characters, and chunks don't
   overlap.

Chunks are numbered 0, 1, 2 in reading order. The content version is the rules'
version (`c2`) and a SHA-256 of the chunks, so it changes whenever the text
does and whenever the rules do. Each chunk goes into the hash as its number,
its length and its text, so two different lists of chunks never share a
version, whatever characters the text holds. Change the rules only together with
`CHUNKER_VERSION`, so an index re-embeds instead of mixing chunks cut two ways.

## Audit

A label refusal is audited as it is on a read tool, with source `sync`,
operation `index.batch_read` or `index.batch_check`, the resource path and the
label id. No content reaches the audit log or the application log.

## Library columns

A firm's libraries often record the client, deal or subject of a file in a
column, where the file's own text never names it. `INDEX_SYNC_TAG_COLUMNS`
names those columns by internal name, separated by commas, at most 20. For
each file read with text, the batch read then reads the file's list item with
only those fields (`/listItem?$expand=fields($select=...)`) and returns their
text in `columns`, in the order named: a text or choice value as it is, each
of several choices, and a managed metadata term's label. Empty values, and
values longer than 1,024 characters, which can't equal a tag's name, are left
out, and at most 20 are returned. A file whose columns hold nothing returns
none.

The columns are read after every control has passed and the file's text has
been read, so a file a control refuses has none of its columns read. Mail,
checks, and files sent without text read none. Graph throttling or failing the
read makes the file `try_again`; Graph refusing it (any other 4xx, a column
the library doesn't have among them) sends the file without columns. A name
that isn't an internal column name makes every file of a drive `try_again`
(`policy_unavailable`), and the sync copy refuses to start on one.

## What it doesn't do

- It doesn't decide which folders or drives are synced, or skip Junk, Deleted
  Items or Drafts. That is the sync loop's choice of source.
- It doesn't hold a per-mailbox request budget across batches itself. Two in
  flight per batch is a ceiling for one batch; through a grant, the grant's
  lease and shared slots make it two per mailbox ([index grants](index-grants.md#what-every-read-passes)).
- It doesn't store anything. The server still keeps no tenant content.

The threat analysis is [threat model section 14](threat-model.md#14-index-batch-read-and-check).
