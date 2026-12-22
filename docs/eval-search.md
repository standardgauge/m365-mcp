# Evaluation search

Status: built, off by default. With the setting off, nothing below runs, the
tool is not listed to anyone, a call to it is an unknown tool, and no
template changes.

**For a short-lived evaluation of a search index only.** It is not a way to
offer search by meaning to people: that is
[`search_by_meaning`](search-by-meaning.md). Turn it on for the evaluation,
mark the participant's key, and turn it off and clear the mark when the
evaluation ends.

## What it is for

A firm trying out an outside index runs a throwaway copy of it on a machine
in its own subscription, one per participant, deleted at the end. The
participant can't reach that machine. Their agent asks questions of it
through this server, and every candidate the copy suggests is read live as
the participant before anything comes back, so the evaluation sees exactly
what the participant could open, and nothing else.

The participant's agent key is not scoped to one tool: it reaches their mail
and files through every tool its policy allows. So the key stops here. The
copy of the index is asked with this server's own managed identity, never
with the key or the participant's Microsoft 365 token, and the copy makes no
calls back to this server.

## Turning it on

| Setting | Meaning |
|---|---|
| `EVAL_SEARCH_ENABLED` | `true` turns the tool on. Anything else, unset included, is off. Read on every call, so turning it off takes effect at once. |
| `SEARCH_BY_MEANING_INDEX_URL`, `SEARCH_BY_MEANING_INDEX_AUDIENCE`, `SEARCH_BY_MEANING_INDEX_IDENTITY_CLIENT_ID` | The index, exactly as for [search by meaning](search-by-meaning.md#turning-it-on): point them at the evaluation's copy. There is no second address. |

`EVAL_SEARCH_ENABLED` is separate from `SEARCH_BY_MEANING_ENABLED`, and
either can be on without the other. The templates don't set it; it goes on
the answering Container App by hand for the evaluation, and comes off with
the next template apply, which is what an evaluation wants. Tags, when they
are used, need their own settings ([tags](search-by-meaning-tags.md)).

Then, in **Admin → Agent Keys**, tick **participant** on the key of the
person taking part. Only a Global Administrator can, the key's owner
included, and the mark is sent on its own, never with a policy change. A key
can be marked only while the setting is on; a mark can be cleared at any
time. The mark is a column on the key row of its own, outside the key's
policy, so nothing the owner edits sets or clears it. Marking and clearing
are audited as `policy.agent_key.eval_participant`, with the owner and the
mark before and after.

## Who is offered it

`eval_search` is listed, and callable, only when all of these hold:

- `EVAL_SEARCH_ENABLED` is `true`;
- the request came with an agent key, and that key carries the mark;
- mail or SharePoint is on for the tenant, for the person and for the key,
  as for `search_by_meaning`.

A signed-in session, an installed client, an unmarked key and anyone at all
with the setting off see the tool list they saw before, and a call is
`Unknown tool`. So is a call from a marked key when neither mail nor
SharePoint is open to it, or when the settings that decide that can't be
read. The static manifest never names it, because it can't say who
is marked.

## What one question does

The same as [search by meaning](search-by-meaning.md#what-one-question-does),
step for step, with keyword search left out:

1. The partitions come from the caller's session: their own mailbox, when
   enrolled and open to them and their key, and the enrolled sites on the
   allow-list, within the key's sites, that open as them. The caller can
   narrow the list and can't add to it.
2. The question counts against the same per-person limits.
3. The index's `find` is asked with the question, the partitions and any
   dates, under this server's managed identity, with ten seconds to answer.
   The index embeds the question; this server sends text and partitions,
   never a token of the caller's.
4. Every candidate is read live as the caller: the best 16, then the next 16
   once if fewer than 8 passed, four at a time, each cancelled after eight
   seconds and bounded in the bytes it downloads, exactly as for
   `search_by_meaning`.
5. Up to 8 that passed come back, with the same fields, `foundBy:
   ["meaning"]` on each, and the same report on the partitions searched.

A candidate the read refuses is never returned, mentioned or counted, and the
index is told to forget it for the same two reasons. That covers what changes
during an evaluation: a folder made restricted, a file whose permissions
changed, or a label added that policy blocks, are each dropped on the next
question that finds them.

### Tags

`useTags` turns tags on for one question, so an evaluation can compare answers
with and without them. With `useTags: true`, names in the question move tagged
items up and `tags` filters, as [tags](search-by-meaning-tags.md) describes.
Without it, no tag list is read and no tag number is sent. Asking for tags
while tags are off on this server, or naming tags without `useTags: true`, is
refused (`bad_argument`), so a run without tags is never mistaken for one
with them.

### When the index can't answer

There is no keyword answer to fall back to. The answer is empty,
`answeredBy: "none"`, with `noAnswerReason` set to one of the
[keyword fallback reasons](search-by-meaning.md#when-the-answer-is-by-keyword)
(`unavailable`, `person_limit`, `busy`, `deadline`, `sites_loading`,
`nothing_indexed`) and a note saying why. For `sites_loading` the note asks
the person to ask again in a minute or two and names no site. Whole-call refusals are those of `search_by_meaning`.

## Why its own tool

It could have been a mode of `search_by_meaning`. It is its own tool because
the two are offered to different people. `search_by_meaning` is listed to
everyone with mail or SharePoint while its setting is on; a mode would mean
either showing an evaluation switch to all of them or changing one tool's
schema by key, and both put evaluation behaviour into the tool people rely
on. As its own tool it is listed per key, its schema and description say
what it is for, its refusals are audited under `eval_search`, and turning it
off removes it without touching `search_by_meaning`. The query path is the
same code (`searchByMeaning` in `meaningSearch.ts`, with `mode:
'eval_search'`), so the two can't drift apart.

## Tests

- `evalSearchSurface.test.ts`: off, nothing changes for anyone; on, the tool
  is listed and callable only for a marked key holding mail or SharePoint;
  the manifest never names it; and, through the real endpoint and the real
  index transport, every request to the index carries the managed identity's
  token and nothing of the caller's: not the agent key the call came with,
  not their Graph token, not their session token.
- `searchByMeaning.test.ts`, `eval_search`: no keyword search; partitions
  from the session; at most 8; a folder made restricted, a permission change
  and a blocked label between two questions each drop the item; a stalled
  download is cancelled; the empty answer and its reason; tags on and off.
- `manageAgentKeys.test.ts`, `agentKeyEvalMark.test.ts`,
  `authAgentKey.test.ts` and the console's `AgentKeyPolicy.test.tsx`: who
  may mark a key, that the mark survives the owner's edits and reaches the
  key's session only when set.

See [threat model rows 15.16 to 15.18](threat-model.md#15-search-by-meaning).
