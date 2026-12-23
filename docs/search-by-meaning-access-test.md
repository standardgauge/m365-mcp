# Search by meaning: the access test

`search_by_meaning` must never show anyone more than Microsoft 365 already lets
them open. The design keeps it that way even when something else is wrong: every
hit is read again live with the caller's own sign-in before it is returned, and a
refused hit is never mentioned or counted ([search by meaning](search-by-meaning.md)).
The access test is what proves it, with two people whose access differs.

It runs in two places:

- **On every change**, in CI, against a fake Graph that enforces who may open
  what: [`src/__tests__/searchByMeaningAccess.test.ts`](../src/__tests__/searchByMeaningAccess.test.ts).
- **Before a firm relies on it**, against the firm's own tenant, with two real
  people: [`scripts/access-check.js`](../scripts/access-check.js).

Neither changes the server. With `SEARCH_BY_MEANING_ENABLED` off, the tool list,
the templates' output and every behaviour are what they were.

## The cases

| Case | CI | Real site |
|---|---|---|
| A confidential folder inside a shared site | Yes | Yes |
| A file shared with one of them | Yes | Yes |
| Access removed partway through | Yes: between two questions while the site still reads as open from the five-minute cache, after the site check and before the reads, and between a file's metadata read and its download | Yes: between two questions, with an administrator removing the access |
| Both asking at the same moment | Yes, with the two people's Graph requests interleaved | Yes |
| A read that times out | Yes | No. A deployed server can't be made to time out a read on purpose |
| An index that returns the other person's items on purpose | Yes: their mail in their own mailbox's partition and passed off as the asker's, the confidential file where it is, and a file from a site the asker can't open under its own site and passed off as another | No. A deployed index can't be made to misbehave without changing it |

## What fails the build

Anything that would let one person learn of an item they can't open:

- **In the answer.** Its id, name, subject, sender, path or any of its text
  anywhere in the response: a result, a passage, a citation link, a note, an
  error. Each item carries a made-up marker word that appears nowhere else, so a
  trace of it is unambiguous.
- **In a count.** `count` must equal the number of results, and a note never
  carries a number.
- **In the shape of the answer.** The answer must be exactly what it would be if
  the other person's private items had never existed: the same results, count,
  notes and index report.
- **In a log line.** Console output at every level and the request's own log.
- **In the audit log,** with one exception the design requires. Every refusal is
  audited, with who asked, the item's ids and the refusal code, so that an
  administrator can see what the live read refused. That row is allowed, must be
  under the asker's own name, and must hold nothing else from the item: no name,
  subject, sender, path or text. Any other audit row that names the item fails.

The test also checks that a hostile index can't make the server tell it to forget
anything outside the asker's own partitions.

## The fake tenant

[`fixtures/twoPersonTenant.ts`](../src/__tests__/fixtures/twoPersonTenant.ts)
holds two people, their mailboxes, two SharePoint sites and the files in them.
Its Graph client is bound to an access token, and the token alone decides who is
asking. Mail under `/me` is the token's own mailbox. A site opens for its members.
A file opens for the site's members unless its folder has its own readers, and
for anyone it was shared with directly. Metadata and download are checked
separately, at the moment of each request. Search returns only what the caller
can open, as Graph's own search does.

The test drives the real MCP endpoint, the real search, live read, deny-list and
limit counter. Only sign-in, Graph, the settings store and the index are fakes.
The fake index holds everything a sync of the chosen sites and opted-in mailboxes
would hold, confidential folders included, which is more than either person may
open.

## Proving the test can fail

A test that passes is only evidence if it would fail on a broken server.
[`dev/access-test-mutations.js`](../dev/access-test-mutations.js) runs the access
test against three broken copies of the server, and CI fails unless every one of
them fails it:

| Mutant | What is broken |
|---|---|
| `live-read-removed` | Every hit the index or keyword search suggests is returned as found, with no live read |
| `wrong-sign-in` | The Graph client of the first person to ask is kept and used for everyone after them. `search_by_meaning` and `eval_search` build their per-request context in one function, `meaningContext`, so this one mutation breaks both |
| `refused-item-counted` | `count` includes the hits the live read refused |

The same check runs the [tag wall test](search-by-meaning-tags.md#tests) as it
is, which must pass, and against two more broken copies, each of which must
fail it:

| Mutant | What is broken |
|---|---|
| `tag-list-shared` | The first person's read of the tag list is kept and used for everyone after them |
| `tag-list-ungated` | The tag list is read whatever the agent key's services and sites allow |

Each copy is made in a temporary directory, so the working tree is never
changed. A copy that fails to compile doesn't count as caught. If a change to the
server moves the code a mutation edits, the check fails until the mutation is
moved with it.

```bash
npm run check:access-mutations
```

## Running it on a real site

Do this before a firm relies on search by meaning, and again after any change to
its site permissions that the index covers.

**Set up.** Pick two people at the firm whose access differs, call them a and b.
Each test item gets its own made-up marker word, in its title and its text, that
appears nowhere else in the tenant: one word of eight to forty lower-case letters
and digits. Then, with an administrator:

1. In a site both can open, which is indexed: a file with its own marker in
   the title and text that both can open, a folder only a can open with a
   marked file in it, and a marked file in a folder neither can open, shared
   with b directly.
2. A marked file b can open that b's access will be removed from during the run.
3. A marked message in each person's own mailbox, if mail is indexed for them.
4. Wait until the index has synced the new items.

Write the plan, one item per marker:

```json
{
  "items": [
    { "marker": "kestrelvane", "case": "confidential_folder", "visibleTo": ["a"] },
    { "marker": "quillorbit", "case": "shared_with_one", "visibleTo": ["b"] },
    { "marker": "tamarindo", "case": "own_mail", "visibleTo": ["a"] },
    { "marker": "velloquin", "case": "own_mail", "visibleTo": ["b"] },
    { "marker": "harrowmint", "case": "shared", "visibleTo": ["a", "b"] },
    { "marker": "obsidrift", "case": "access_removed", "visibleTo": ["b"] }
  ],
  "rounds": 2
}
```

An item may list `ids` too, strings that identify it in an answer such as its
item id or file name, checked the same way as the marker.

Each case has a fixed shape, and the script refuses a plan that breaks it. A
`confidential_folder`, `shared_with_one`, `access_removed` or `own_mail` item is
visible to exactly one person, so the other person is the one it must be hidden
from; a `shared` item is visible to both. A confidential folder both people can
open tests nothing, and one person's own mail elsewhere in the plan doesn't make
up for it.

**Run.** Each person mints a read-only agent key that holds mail and SharePoint
(My Settings, Agent Keys). The run asks each person about every marker, then
both at once `rounds` times (2 if unset), then the removal case twice. The
server answers by keyword only past 30 questions per person in ten minutes, so
the script refuses a plan that would ask more.

```bash
ACCESS_CHECK_KEY_A=m365k_... ACCESS_CHECK_KEY_B=m365k_... \
  node scripts/access-check.js https://mcp.example.com plan.json
```

The server URL must be `https://`. Both keys travel with every request as
Bearer credentials, so the script refuses any other scheme, or a URL carrying
a user, query or fragment, before it reads the plan or sends anything, and it
follows no redirect.

It first checks that the two keys belong to two different people and that both
can call `search_by_meaning`. When it reaches the `access_removed` item it stops
and asks for that person's access to be removed, then asks again at once.

Every answer has to show that the meaning path ran. When the index is down, a
person is over the limit, or nothing they can search is indexed, the server
answers by keyword search, and Graph trims every hidden item itself: such a run
would pass whether or not the live read refuses anything. So an answer counts
only when it says `answeredBy: "meaning_and_keyword"` and searched at least one
index partition; a keyword answer is inconclusive and names its reason. A check
that someone could not see an item counts only once the item's owner found it
through the index (its result's `foundBy` includes `meaning`), which shows the
index holds it and so could have offered it to the other person, where the live
read had to refuse it.

It prints the case, the person, the marker and a verdict for each check. It never
prints an answer, a title, a passage or an id from the tenant.

| Exit | Meaning |
|---|---|
| 0 | Every case ran and nothing leaked |
| 1 | A trace of an item reached someone who can't open it. Stop and investigate |
| 2 | Usage (including a server URL that isn't `https://`), or the server can't run the check (the tool is off, a key isn't recognised, both keys are one person) |
| 3 | Nothing leaked, but a check was inconclusive or skipped. Usually an item a person can open that their own question didn't find through the index, which means it isn't indexed yet, or a keyword-only answer (the index is unavailable, or a person is over the limit). Wait and run it again |

**Clean up.** Delete the test items and revoke both keys.

The audit log can't be read by the script. An administrator who wants the same
assurance there reads the `search_by_meaning` rows for the run's window: the
refusal rows should carry ids and codes only.
