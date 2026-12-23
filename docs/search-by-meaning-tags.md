# Search by meaning: tags

Status: built, off by default. With `SEARCH_BY_MEANING_TAGS_ENABLED` unset,
nothing below runs, `search_by_meaning` takes and lists exactly the parameters
it did before, and a call naming `tags` is refused as an unsupported
parameter, as it always was.

Meaning alone is weak on names. Two deals in one sector read alike, and a
question about one brings back the other. A tag for the deal, client or
subject gives the search a smaller place to start.

## The list

The firm keeps its tags in one SharePoint list. Each entry is a row:

| Column (internal name) | Holds |
|---|---|
| `Title` | The name, such as the deal's code name. Required, at most 256 characters. |
| `OtherNames` | Other names for the same thing, one per line or separated by semicolons. At most 50 different names, each at most 256 characters, and at most 8,192 characters in the field as a whole. |
| `TagType` | What kind of thing it is, such as `deal`, `client` or `subject`. Required, at most 64 characters. |
| `TagDescription` | One line about it. At most 1,024 characters. |
| `TagNumber` | A whole number from 1 to 9,007,199,254,740,991, different for every entry. Pick it at random. |

The number is all that ever leaves the list for an index. The names stay in
SharePoint, because a deal's name can be secret by itself. Pick numbers at
random rather than counting up, so a number says nothing about when an entry
was added or how many there are. Give each entry its number when you add it
and don't change it afterwards: a renamed entry keeps its number, and a number
that disappears reads as the entry deleted. An entry with no number yet is
left out until it has one.

**Walls.** A firm that keeps deal teams apart sets permissions on the entries
themselves, with SharePoint's item-level permissions, so that each entry opens
only for the people allowed to know the name. The server reads the list as the
person asking, so Microsoft 365 decides which entries each person gets. An
entry a person can't open is never matched for them, never filtered by, and
never mentioned. Nothing tells them it exists.

Keep the list short and owned. Fifty good entries do more than five hundred.

**Size limits.** These sit far above a real firm's list, and exist so that a
large or malformed list can't make every question, and every read by the sync
copy, hold a great deal of memory.

| Limit | Past it |
|---|---|
| 5,000 entries | The list isn't read at all. |
| 4,000,000 characters kept across the whole list (names, other names, types and descriptions together) | The list isn't read at all. The read stops there, without fetching more. |
| 8,192 characters in one entry's `OtherNames` as Graph sends it, checked before it is trimmed or split | The entry is malformed. |
| 50 different other names on one entry | The entry is malformed. |

The server asks SharePoint for 200 entries at a time, so it never holds much
of the list before these limits are checked.

## Turning it on

| Setting | Meaning |
|---|---|
| `SEARCH_BY_MEANING_TAGS_ENABLED` | `true` turns tags on. Anything else, unset included, is off. Read on every call. Needs `SEARCH_BY_MEANING_ENABLED` too. |
| `SEARCH_BY_MEANING_TAG_LIST_SITE_ID` | The id of the site that holds the list, as Graph names it (`host,site-guid,web-guid`). |
| `SEARCH_BY_MEANING_TAG_LIST_ID` | The list's id. |
| `SEARCH_BY_MEANING_TAG_DIGEST_KEY` | The sync copy only. At least 32 random bytes, base64. See [describing the list to the index](#describing-the-list-to-the-index). |

With the switch on and the site or list id missing, the tool still takes
`tags`, and every answer says tags could not be read. That way a setting left
out shows up on the first question instead of doing nothing quietly.

People need read access to the list's site to use it at all, and to each entry
they should be able to search by. The list is SharePoint content, so an agent
key reads it only when it could read the site anyway: SharePoint has to be open
to the person and the key, and the list's site has to be in the sites allowed,
the tenant's allow-list narrowed by the key's own picks. A mail-only key, or a
key whose sites leave out the list's site, gets the answer for a list that
can't be read. Put the list on a site every key that should use tags may see. The sync copy needs the list's site among
the sites it is granted, read only, like any other site it reads.

## What a question does with tags

The list is read once per question, as the person asking, with their own
sign-in, alongside building the partition list. The read has three seconds.
Then:

1. **Names in the question.** Any name or other name of an entry the person
   can open that appears in the question, as whole words, ignoring case and
   punctuation, is recognised. Its number goes to the index as a boost, which
   moves items carrying it up the ranking. A tagged item that is also close
   in meaning comes out ahead; a close untagged one still appears.
2. **Names the agent gives.** `tags` takes up to 10 names. A name matches an
   entry when it equals its name or an other name, ignoring case and extra
   spaces. The matched numbers go to the index as a filter: items carrying
   one come first. When too few do, the rest of the answer is filled from
   other items. Every result then carries `tagMatch`: `true` for an item the
   index says carries one of the tags, `false` for the rest. A keyword hit is
   always `false`, since only the index knows an item's tags.
3. **The answer says which names were used.** `tags.recognised` lists the
   entries found in the question, `tags.filteredBy` those filtered by, both by
   their name on the list, and `tags.notRecognised` the names given that match
   no entry the person can open, exactly as they were given.

A name on an entry the person can't open is handled exactly like a name on no
entry at all. It isn't recognised in the question, nothing goes to the index
for it, and when given in `tags` it comes back in `tags.notRecognised` with
the same note, word for word, as a name nobody ever put on the list.

A tag is not a wall. It is a guess about what an item is about, it can be
wrong, and it never decides who sees anything. Every result still goes through
the same live read as the caller, with every control the read tools apply.

### When the list can't be read

When the read fails, takes longer than three seconds, or the list is too long,
or the caller's key may not read the list's site (see
[turning it on](#turning-it-on)), the question goes on without tags. The answer carries the note "Tags could not
be read just now, so none were used." and empty `tags` lists. It says nothing
about which entry or why.

When an entry is malformed (no name, no type, a number that isn't a whole
number in range, a field too long) or shares its number with another entry the
person can see, that entry is left out of the question. The rest are used.

## Arguments and refusals

| Argument | Meaning |
|---|---|
| `tags` | Up to 10 tag names, each at most 256 characters. Listed only while tags are on. |

A `tags` that isn't a list of non-empty strings, has a name over 256
characters, or names more than 10 tags is refused as `bad_argument`. The
refusal is the same whatever is on the list.

## The sync copy's read

The sync copy reads the whole list with its own identity, which the list's own
permissions let see every entry. That read is all or nothing. A failed page,
a list past a [size limit](#the-list), a malformed entry or two entries
sharing a number makes the whole list unreadable, and nothing is sent. A list sent without one
of its entries would read to the index as that entry deleted, so a failed read
must never look like one. An entry with no number yet is left out, since no
version of the list the index holds has it.

Since an unreadable list stops the sync copy's writes, the sync copy logs why
once each time the reason changes, as `[indexSync] tag list unreadable, nothing
is written until it reads whole:` followed by a code. When a size limit is the
reason the code names it: `too_long:entries`, `too_long:list_chars` or
`too_long:pages` for the list, and `malformed:other_names_chars`,
`malformed:other_names_count`, `malformed:other_name_chars`,
`malformed:name_chars`, `malformed:type_chars` or `malformed:description_chars`
for an entry. The line never names the entry.

### Describing the list to the index

A list update carries no names, so the sync copy describes each version of
the list in a form the index can compare without one:

- a digest of the whole list, which names its content and not a version;
- the number and digest of the version it replaces, the last one the index
  accepted, or none when it has never accepted one;
- for every number on the list, its type and a digest of its name and other
  names.

Every digest is an HMAC-SHA256 keyed with `SEARCH_BY_MEANING_TAG_DIGEST_KEY`,
which only this server holds. A plain hash of a short deal name could be
confirmed by hashing guesses, so an unkeyed digest would leak the names. The
names digest ignores case, extra spaces and the order of the names, the same
as matching does, so a change matching can't see doesn't ask the index to
re-read anything. The whole-list digest covers every column, so any edit is a
new version.

The names reach the index another way: each mailbox write carries the whole
list, with every entry's number, name, other names, type and description, so
the index can match the mail against it. The index stores only the numbers
([index sync](index-sync.md#tags), threat model row 20.8).

`describeListUpdate` in [`tagList.ts`](../src/services/tagList.ts) builds this
from a whole read. The [sync loop](index-sync.md#tags) sends it and keeps the
version handshake around it.

## What it doesn't do

- It writes nothing to the list or to any item. Tags are never written back to
  SharePoint columns.
- It doesn't let the agent read the list. An agent learns names from the
  person, and from `tags.recognised` when a question names one.
- It doesn't send a name to the index from a question, only numbers.
- It doesn't log a name. Errors from the list read are reduced to a code.

## Tests

`searchByMeaningTags.test.ts` puts two people on either side of a wall: each
works on a deal whose entry only they can open, and both can open a client
entry. They ask through the real endpoint against a fake Graph that trims list
items by who may open them. Each sees only their own names, in a question, as
a filter and in the answer, including when both ask at once. A name from the
other side gives the same answer, word for word, and the same request to the
index, as a name on no entry at all, and never appears in the answer, a log
line or an audit row. A mail-only key, a key whose sites leave out the list's
site, and a tenant allow-list without it each read nothing and get no tag. CI
runs it against a server that keeps the first person's read of the list and
uses it for everyone, and against one that reads the list whatever the key
allows, and fails unless the test fails against each ([proving the test can fail](search-by-meaning-access-test.md#proving-the-test-can-fail)). `tagList.test.ts` covers the read, matching and digests, and
`searchByMeaningSurface.test.ts` holds the tool list and manifest unchanged
with tags off.

See [search by meaning](search-by-meaning.md) and
[threat model section 15](threat-model.md#15-search-by-meaning).
