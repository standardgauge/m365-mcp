# The index contract kit

Everything m365-mcp and the index say to each other, as one folder that both
sides build against. Copy the folder in whole and don't edit the copy.

| File | What it is |
|---|---|
| `version.ts` | `CONTRACT_VERSION`, the compatibility rule, and `expectContractVersion` |
| `schema.ts` | Every request and answer, the ceilings in `LIMITS`, and the two call tables |
| `refusals.ts` | Refusal codes for whole calls, and for a live read of one hit, each with its kind |
| `shape.ts` | The strict run-time checks the schema is written in |
| `envelope.ts` | `takeRequest` and `refuse`, for a side taking requests in |
| `conformance/` | The tests each side has to pass, with the harness a side implements and the synthetic fixture |
| `fakes/` | A fake of each side, which passes those tests |
| `verify.ts`, `manifest.json` | The version and a hash of every file, to check a copy against |

Nothing here imports anything outside this folder except Node's own modules,
and only `verify.ts` and the fakes use those.

## The calls

m365-mcp makes every call, and the index answers every one. The index calls
nothing back. Each call says, in `by`, which copy of m365-mcp makes it, and
`callsBy` lists them.

- From the copy that answers people: `find`, which answers candidates and,
  for each partition searched, its last success, with the asker's own
  mailbox's coverage and first-pass state, and a site's last success rounded
  down to the hour with nothing counted over its files; `forget`, `opt_in`, `stop`,
  `clear` and `clear_status`; `status`, for the console, which shows a person
  their own mailbox and an administrator every partition and the health
  signals, and gives every viewer the newest control record number, which
  the opt-in screen reads when it is shown and the opt-in carries; and `subject_runs` and `approve_subject_run`, for a new subject
  that waits for approval before the model runs over the files already
  indexed.
- From the sync copy: `due` (what to do next, for one partition, held for a
  while under a lease that every later call carries back, naming the
  partitions whose grant has ended), `sources` (the whole list of folders or
  drives m365-mcp walks for the partition, in parts, sent before the first
  write of every work, which tells the index when the first pass has
  finished; at most 50,000 in 10 parts, whole by the hold's halfway point,
  and a partition with more sends one part saying so and stops syncing),
  `write` (what m365-mcp read, with the
  tag list's version, a list update when the list changed, and the new
  cursor), `check_results` (allowed, removed or try again for the items `due`
  handed out), `presence` (which of a few recent items are stored, for the
  weekly check `due` asks for), `pinned_list_lost` (the list a pinned walk
  needs is gone), `policy_revision`, and `check_now` (named items, or a
  whole mailbox or site, are due for checking at once, because another system
  asked; the next `due` lists them first, and only a check result removes
  one).

The tag list never travels by name except as the entries a write is matched
against. A list update describes a version by keyed digests, and the index
numbers each version it accepts and never gives a number twice.

The contract fixes messages, not transport. m365-mcp carries a request to the
index however the deployment does. The index hands the conformance suite a
`Caller` that sends one request and returns the answer as it came back.
m365-mcp hands it a `syncStep` that runs one step of its sync loop against a
`Caller` the suite provides.

Every request and answer carries `contract`. An answer is a result with
`ok: true` or a refusal with `ok: false`:

```json
{ "contract": "7.1.0", "ok": false, "refusal": { "code": "throttled", "kind": "try_again", "retryAfterSeconds": 30 } }
```

`refused` means the same request gets the same answer. `try_again` means send
it again later.

## Checking a copy

```ts
import { expectContractVersion } from './contract/version';
import { verifyKit } from './contract/verify';

it('builds against contract 7.1.0, unmodified', () => {
  expectContractVersion('7.1.0');
  expect(verifyKit(join(__dirname, '..', 'contract'))).toEqual([]);
});
```

## Running the conformance tests

```ts
import { mcpConformance } from './contract/conformance/mcp-side';

describe('contract conformance', () => {
  for (const c of mcpConformance()) {
    it(c.name, async () => c.run(await makeSide(FIXTURE)));
  }
});
```

`makeSide` builds a fresh side for each test, with the fixture loaded and no
grants, and a harness that can set up each situation the tests need: see
`conformance/sides.ts`. The suite runs the side's sync step, its
console's opt-in screen (`showOptIn`), and what it sends when another system
asks it to check something now (`checkNow`), against a scripted index, which fails
the test on any request that doesn't fit the schema. The
fakes show one way to do it. `indexConformance` is the same for the index,
which is called directly.

Assertion messages and schema problems name fields and paths, never values,
because a value may be mail text or a question.
