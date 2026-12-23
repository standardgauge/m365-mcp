# The index changes webhook

Status: built, off by default. It is on when index grants are on
(`MCP_INDEX_GRANTS_ENABLED=true`, [index grants](index-grants.md)) and
`MCP_INDEX_CHANGES_ENABLED=true`. With either off, both webhook routes and the
three credential routes answer 404, nothing is read or written for it, and
the tool list is unchanged. The sync copy reads the same two settings itself:
with either off there, it doesn't read its asks table and sends the index
nothing, even for asks kept while the webhook was on.

This server sees its own rule changes. It doesn't see an offboarding script,
a relabeling run, a permissions cleanup or a folder reorganization. Those can
call this webhook when they finish a change, and this server checks the
request and acts on the index itself. Nothing but this server can send the
index a clear, and the index takes a clear from nothing else.

Code: [`src/services/indexChanges/`](../src/services/indexChanges/), routes in
[`src/functions/index/indexChanges.ts`](../src/functions/index/indexChanges.ts),
the sync copy's half in
[`src/services/indexSync/checkNow.ts`](../src/services/indexSync/checkNow.ts),
and the credentials in the admin console
([`src/admin/components/IndexConsole.tsx`](../src/admin/components/IndexConsole.tsx)).

## The call

```http
POST /api/index/changes
Content-Type: application/json

{ "requestId": "offboard-2026-12-01-0042", "action": "stop", "targets": [{ "kind": "mailbox", "owner": "<object id>" }] }
```

| Action | Targets | What it does | Use it for |
|---|---|---|---|
| `check` | Items, a person or a site | Marks the items, or everything in the mailbox or site, for checking now. The sync copy reads each one live and drops any it refuses | New labels, changed permissions |
| `rebuild` | A person or a site | Clears, then syncs again from the start | A large reorganization, or a tag list that can't wait for the nightly pass |
| `stop` | A person or a site | Clears, and ends the grant | Someone leaving, a site being retired |

A target is a person's mailbox `{ "kind": "mailbox", "owner": "<object id>" }`,
a site `{ "kind": "site", "site": "<site id>" }`, or, for `check` only, an item
named the way the index names it:

```json
{ "kind": "item", "partition": { "kind": "mailbox", "owner": "<object id>" }, "source": { "kind": "mail_folder", "folderId": "<folder id>" }, "itemId": "<message id>" }
{ "kind": "item", "partition": { "kind": "site", "site": "<site id>" }, "source": { "kind": "drive", "driveId": "<drive id>" }, "itemId": "<drive item id>" }
```

No call names the whole firm. A `check` names at most 200 targets, a `rebuild`
or `stop` at most 20; each mailbox or site in a rebuild or stop is a clear of
its own. The body is at most 256 KB.

**The same request id from the same system is the same request.** It does the
work once, and answers what that work's state is now. The same request id
with a different body is refused, `409 request_id_reused`.

One request works on a call at a time. A retry of a call that failed part
way, or that a request started more than two minutes ago and hasn't finished,
first claims the call's record against the version it read. Of two retries
at once, one claims it and carries on from what the failed try noted; the
other answers `503 unavailable` and, retried, finds the same call. A request
whose call was claimed from under it writes nothing more to it, so a call is
never cleared twice or set back from kept. A write that fails may still have
been stored, so nothing is undone on a failure alone: a rebuild slot given
back, a clear's request id forgotten or its hold let go. The request reads
again first and undoes only what that read proves didn't land. Anything it
can't tell stays as it is: the slot counted, the id noted on the call, the
target held. The retry reads the clear again under that id and either finds
it kept or, once its hold has been let go, starts again with a new one. A
hold is let go only after its request id has been voided, on the same row the
request would be kept on (`docs/index-console.md`, "Clearing"), so a retry
keeping the request and the retry loop letting its hold go can't both happen. A call is answered only once it is kept: if reading it
back for the answer fails, the request answers `503 unavailable`, the call
stays kept, and a retry answers it without doing anything again.

### Answers

Every answer carries the call's `changeId`, which `GET
/api/index/changes/{changeId}` looks up, signed the same way, by the same
system. Another system's call is `404`.

| Status | State | Meaning |
|---|---|---|
| `200` | `under_way`, `done` | Rebuild or stop: the index has written every entry and taken the target out of search. `done` once every count is zero. |
| `202` | `joined` | Rebuild: joined to a later slot under the rebuild cap. Not success: nothing has been written yet. Each clear carries `slotAt`. |
| `202` | `queued`, `sent` | Check: kept for the sync copy to send, then sent. Each ask shows `marked`, `skipped` (no live grant here) or `dropped` (the index refused it). |
| `503` | `not_cleared_yet` | Rebuild or stop: the index hasn't written the entry. The target is held, and the request is sent again every minute. Retry with the same request id. |
| `503` | `not_queued_yet` | Check: not every ask the call planned was kept. Some may be sent already; the rest are not. Retry with the same request id, which keeps the rest. |
| `429` | `rebuild_cap` | Rebuild: the partition is held by the cap until an administrator releases it. |
| `400` | | `invalid_request`: the body doesn't fit. |
| `401` | | `unauthenticated` or `secret_expired`. |
| `403` | | `action_not_allowed` or `outside_limits`: nothing was done. |
| `409` | | `replayed` or `request_id_reused`. |
| `503` | | `unavailable`: try again with the same request id. |

A refused or failed call returns an error, so the caller can retry. A call
that never arrives leaves the index's own 24-hour rule exactly as it was: the
webhook is an extra.

## Credentials

An administrator issues one credential per system, in the admin console under
**Search Index → Other systems**. Each names:

- the actions it may ask, any of `check`, `rebuild` and `stop`;
- the mailboxes: any person's, or a list of people by object id;
- the sites, by id. A site is always named.

A credential can't search, read, or opt anyone in: it reaches only the two
webhook routes, and those routes take nothing else, no session, agent key or
console cookie. No credential clears the whole firm. A call naming any target
outside the credential's limits, or an action it may not ask, is refused
whole, and nothing is done.

There are two kinds:

- **An Entra identity**, for Microsoft workloads. The system sends its own
  app-only token: `Authorization: Bearer <token>`, for this server's client id
  (or `api://<client id>`, or an audience listed in
  `MCP_INDEX_CHANGES_AUDIENCES`). The token must be signed by a key the tenant
  publishes, carry this tenant as issuer and `tid`, not be expired, and be
  app-only: no `scp`, and `oid` equal to `sub`. Its `oid` names the
  credential. One live credential per identity: the table holds it, not a
  check before the write. Each identity has a reservation row,
  `entra_<object id>`, written in one transaction with the credential, so two
  administrators issuing for the same identity at once get one credential and
  the other is refused. Once that credential is revoked, the next issue takes
  the reservation over. An issue is also refused while any live credential
  from before reservations names the identity, one or several: two such rows
  stay ambiguous, and authentication refuses them, until an administrator
  revokes them. Once an identity has a reservation, only the credential it
  names authenticates, and only while that credential is live: revoking it
  refuses the identity from the next call, even if some other row still names
  it. Issuing Entra credentials is off until the operator turns on
  `MCP_INDEX_CHANGES_ENTRA_ISSUE`, after an upgrade has finished
  ([turning on Entra credentials](#turning-on-entra-credentials)).
- **A signing secret that expires**, for anything else. Issued for 1 to 365
  days (90 by default) and shown once. Nothing stores it: it is derived from
  `MCP_SESSION_HMAC_KEY`, the credential's id and a salt on its row, so
  rotating that key invalidates every secret, and the systems need new ones.

Revoking a credential refuses its next call. To rotate a secret, issue a new
credential and revoke the old one once the system uses the new one.

### Turning on Entra credentials

A revision from before reservations writes an Entra credential with no
reservation, and nothing the newer revision does can stop that write landing
after its own check. So the upgrade is staged: a revision with reservations
refuses to issue an Entra credential (`400`, saying why) until
`MCP_INDEX_CHANGES_ENTRA_ISSUE=true`. Signing secrets are issued either way,
and credentials already issued keep working.

1. Deploy a release whose CHANGELOG lists `MCP_INDEX_CHANGES_ENTRA_ISSUE`, or
   later, and wait for the deployment to finish.
2. Confirm no older revision is running. Every active revision must run an
   image of that release or later:

   ```bash
   az containerapp revision list -n m365-mcp -g rg-m365-mcp \
     --query "[?properties.active].{name:name, image:properties.template.containers[0].image, replicas:properties.replicas}" -o table
   ```

   A revision still listed with an older image is still serving or draining.
   Wait until it is gone (or deactivate it with `az containerapp revision
   deactivate`) and list again.
3. Turn issuing on:

   ```bash
   az containerapp update -n m365-mcp -g rg-m365-mcp --set-env-vars MCP_INDEX_CHANGES_ENTRA_ISSUE=true
   ```

   That rolls a new revision, but the one it replaces already uses
   reservations and refuses Entra issues, so nothing writes without one.

Before rolling back to a version from before reservations, turn it off
(`--remove-env-vars MCP_INDEX_CHANGES_ENTRA_ISSUE`) and repeat these steps
after rolling forward again.

### Who can reach it

Both routes answer anyone, so a request costs the caller something before it
costs the server anything:

- **A per-address limit.** Both routes share one window per client address,
  60 requests a minute by default (`RATE_LIMIT_INDEX_CHANGES_PER_MINUTE`, the
  same limiter as sign-in, [runbook](operations-runbook.md#rate-limiting-and-ingress-restriction)).
  Over it, the route answers `429` with `Retry-After` and reads nothing, a
  signed call included. While the webhook is off the limiter doesn't count, so
  the routes answer `404` and never `429`. A system that makes a call and
  polls it stays well inside the limit; several systems behind one address
  share it.
- **Nothing recorded before a credential is proved.** A request refused as
  `unauthenticated` writes no audit row and no nonce, like any anonymous
  request ([threat model row 8.2](threat-model.md#8-audit-log)).
  That includes a matching signature with a timestamp outside five minutes,
  which is what a captured request looks like sent again by anyone. Every
  other refusal after the signature or token matched is the system's, and is
  audited with it.
- **One key-set fetch at a time.** Entra's published keys are fetched once an
  hour, and again when a token names a key the set lacks, at most every five
  minutes. Calls that find the keys stale while a fetch is under way wait for
  it, so a burst of bearer tokens on a cold cache sends Entra one request. A
  failed fetch is not kept; the next call tries again.

### Signing a request

```
X-Index-System:    sys_...                      the credential's id
X-Index-Timestamp: 1796083200                   seconds since 1970, UTC
X-Index-Nonce:     6f1c0e8e2b9a4d7f9d3a...      16 to 128 of A-Z a-z 0-9 _ -, new every request
X-Index-Signature: v1=<base64url HMAC-SHA256>

signed string = "v1\n" + METHOD + "\n" + path + "\n" + timestamp + "\n" + nonce + "\n" + hex(SHA-256(body))
```

The path is the request's own, without the query: `/api/index/changes`, or
`/api/index/changes/{changeId}` for a lookup, whose body is empty. The
timestamp must be within five minutes of the server's clock either way. A
nonce is taken once per credential, so the same signed request sent again is
refused, `409 replayed`; nonces are swept ten minutes later, when their
timestamps can no longer pass. To retry, sign again, with a new nonce and the
same request id. A secret past its expiry is refused, `401 secret_expired`,
but only after the signature matched, so the answer tells nobody else
anything.

```bash
body='{"requestId":"offboard-0042","action":"stop","targets":[{"kind":"mailbox","owner":"<object id>"}]}'
ts=$(date +%s); nonce=$(openssl rand -hex 16)
digest=$(printf '%s' "$body" | openssl dgst -sha256 -hex | awk '{print $2}')
sig=$(printf 'v1\nPOST\n/api/index/changes\n%s\n%s\n%s' "$ts" "$nonce" "$digest" \
  | openssl dgst -sha256 -hmac "$SECRET" -binary | basenc --base64url | tr -d '=')
curl -sS https://<host>/api/index/changes -H 'content-type: application/json' \
  -H "x-index-system: $SYSTEM_ID" -H "x-index-timestamp: $ts" -H "x-index-nonce: $nonce" \
  -H "x-index-signature: v1=$sig" --data "$body"
```

## Rebuild and stop

Both go through the console's own clear path ([index
console](index-console.md#clearing)): a hold on the target first, so the sync
copy reads nothing it covers; the request kept before anything is ended or
sent; for a stop, the grants and sites it covers ended here (with the reason
`webhook`); then the clear sent to the index. **The call succeeds only once
the index has written the entry and taken the target out of search.**
Otherwise it answers `503 not_cleared_yet`, and the request stays waiting:
held, left out of search, sent again every minute with the same request id,
and alerted on after five tries, exactly as a clear from the console. The
console lists webhook clears with the others, and the index's control record
names the credential that asked (`requestedBy: { kind: 'system', id }`).

## The rebuild cap

Clears aren't rationed; rebuilds are. A partition is rebuilt through the
webhook at most once an hour and three times in 24 hours. This server keeps
the count, in `IndexRebuildCap`, because it is the only thing that sends the
index a clear; the index counts nothing.

- No webhook rebuild of the partition in the last hour: it is rebuilt now.
- One in the last hour: the call joins the next slot, an hour after the last,
  and answers `202 joined` with `slotAt`. The target is held meanwhile, so
  search leaves it out and the sync copy reads nothing for it. Every call
  before that slot joins the same rebuild, and at the slot this server sends
  the index one clear for all of them. The call's id shows it as joined until
  the index has written that entry, and under way after. Calls that join at
  the same moment all keep the one clear under the slot's id: whichever keeps
  it first, the others find it kept and answer it as theirs, and none of them
  lets go of its hold or gives back its slot.
- A call that would make a fourth rebuild in 24 hours answers `429
  rebuild_cap`, and so does every later call for that partition, however long
  after, until an administrator releases it. The log carries `ALERT index
  rebuild cap reached`.
- An administrator's rebuild from the console doesn't count, and it is the
  release: the partition's count starts again from nothing. The console lists
  held partitions under **Other systems**, each with a rebuild button. A
  retry of a capped call with the same request id goes through after the
  release.
- A row the cap can't read holds the partition. A slot is counted before
  anything is kept or sent, and given back only when reading again shows no
  clear was kept or noted for it. A call
  joining a later slot counts itself in on the row first, and a later slot
  another call has joined is never given back, since that call may already
  have kept the clear; it stays counted.

Someone who steals a credential can't see anything. They can force keyword
answers for what it names, and rebuild cost up to these caps.

## Check

`check` hides nothing: the live read of every hit already refuses anything
newly blocked. It asks the index to check the items now rather than when
their turn comes.

The webhook lands on the copy that answers people, and the index takes
`check_now` only from the sync copy, so the ask is passed across in
`IndexCheckAsks`. The answering copy splits it into `check_now` calls, one
partition and at most 200 items each, or one call naming no items for a whole
mailbox or site, and keeps each as a row. At the start of each step, before it
asks the index what is due, the sync copy sends the waiting rows:

- for a partition with no live grant here (no grant, run out or stopped; a
  site not chosen or run out), nothing is sent and the row is `skipped`;
- taken: `marked`, with the count the index answered;
- refused for good: `dropped`;
- refused as try again, or no answer: still waiting, and sent again, the same
  request, at the start of the next step.

The index lists the marked items first the next time it hands the partition
out, and the sync loop checks them as for any check: a refused item leaves
the index only as a `removed` check result under that work's lease. Nothing
covers the whole firm, and nothing raises the policy revision.

A check is `queued` or `sent` only once every ask it was split into is kept.
The call's record notes how many asks it planned before any is kept, and is
marked kept only after the last one is. A status lookup that finds fewer asks,
or a call not marked kept, answers `not_queued_yet` rather than reporting the
part that happened to be kept as the whole. Asks already kept are sent as
usual; a retry with the same request id keeps the rest and keeps none twice.

Each ask is sent by one sender. Every sync worker in every replica of the
sync copy reads the same waiting asks, so a sender claims an ask first: it
writes its own token and a claim expiry, five minutes on, against the version
of the row it read. Of two senders that read the same ask, one claim lands and
the other sends nothing. Only the sender holding the claim settles the ask, so
two senders' answers never overwrite each other. A claim older than five
minutes was left by a sender that died, and the next sender takes the ask over.
A check_now call gives up after 30 seconds, so a live sender never loses its
claim.

An ask still waiting 15 minutes after it was kept alerts the operator once,
`ALERT index check not sent`, from the answering copy's minute round: the sync
copy isn't sending them, or the index keeps answering try again.

## Unusual volume

Each system's accepted calls are counted by the hour. When a system goes past
`MCP_INDEX_CHANGES_ALERT_PER_HOUR` (60 by default), `ALERT index changes
unusual volume` is logged with the credential's id and name, once that hour.
Every accepted call, and every refused call that proved its credential, is in
the audit log ([who can reach it](#who-can-reach-it)).

The count holds up under the burst it is there to catch. Each accepted call
writes its own row, keyed by its change id, into a partition for its system
and hour, so concurrent calls never contend for one counter and none is lost
to a race. Each then counts the hour's rows, and a call that sees more than
the threshold creates the hour's alert row; that create succeeds once, and
only the call that made it logs. The call whose row landed last always sees
every row, so a burst over the threshold alerts however it interleaves. A
row that can't be written after three tries logs `call volume could not be
counted`.

Every lookup of a call, answered or refused, is in the audit log too
(`index.change_status`), `unavailable` included. A row names the system once
its credential is proved, including a refusal that comes after the proof: an
expired secret, a replayed nonce or a nonce that couldn't be kept. A request
that proves none, or whose timestamp is outside five minutes, writes nothing
([who can reach it](#who-can-reach-it)). Audit writes
fail open, so a refusal is still answered when the audit store is down too.

## Settings

| Setting | Copy | Default | |
|---|---|---|---|
| `MCP_INDEX_CHANGES_ENABLED` | Both | off | Turns the webhook on, together with `MCP_INDEX_GRANTS_ENABLED`. In the sync copy, turns on sending `check` asks. |
| `MCP_INDEX_CHANGES_ALERT_PER_HOUR` | Answering | 60 | Calls from one system in an hour above which the operator is alerted. |
| `MCP_INDEX_CHANGES_AUDIENCES` | Answering | none | Extra audiences an Entra token may carry, comma separated. |
| `MCP_INDEX_CHANGES_ENTRA_ISSUE` | Answering | off | Lets an administrator issue Entra credentials. Turn it on only once no revision from before reservations is running ([turning on Entra credentials](#turning-on-entra-credentials)). |
| `RATE_LIMIT_INDEX_CHANGES_PER_MINUTE` | Answering | 60 | Requests per client address per minute, both routes together. `0` turns the limit off. |

Set `MCP_INDEX_CHANGES_ENABLED` on the sync copy as well as the answering
copy; the template sets it on neither. The sync copy reads it before it reads
`IndexCheckAsks` and again before each ask it sends, so turning it off there
stops a batch part way through. Off, asks already waiting are neither read,
settled nor sent: they stay waiting until it is turned on again, and with the
answering copy off as well nothing alerts on them. To turn the webhook off,
turn it off on both copies; off on the answering copy alone stops new calls
but not asks already kept. Its storage identity holds Storage Table Data Contributor on `IndexCheckAsks`,
which the template creates with `syncCopy` on. An install whose template
predates this table reapplies it; until then the sync copy reads the missing
table as empty, and asks wait and alert.

## Tables

| Table | Holds | Written by |
|---|---|---|
| `IndexChangeSystems` | Each credential: name, limits, kind, expiry or Entra object id, the salt its secret is derived from, who issued it, when it was revoked. Beside them, one reservation row per Entra identity naming the credential that holds it | Answering copy |
| `IndexChangeNonces` | Each signed request's nonce, for ten minutes | Answering copy |
| `IndexChangeRequests` | Each call: system, request id, a digest of the body, the clear each target came to; and a row per accepted call under its system and hour, with that hour's alert | Answering copy |
| `IndexRebuildCap` | Per partition: its webhook rebuilds in the last 24 hours, the slot waiting, whether it is held | Answering copy |
| `IndexCheckAsks` | Each `check_now` call to make: partition, item ids, state, count marked, the sender's claim | Answering copy keeps; sync copy settles |

All of them hold ids, times and counts only, never content.

## Routes

| Route | Who | Does |
|---|---|---|
| `POST /api/index/changes` | A system, by its credential | Checks, rebuilds or stops |
| `GET /api/index/changes/{changeId}` | The same system | One of its calls, with counts |
| `GET /api/manage/index/admin/systems` | Global Administrator | The credentials, and partitions the cap holds |
| `POST /api/manage/index/admin/systems` | Global Administrator | `{ name, limits: { actions, mailboxes, sites }, auth: { kind: 'secret', days } \| { kind: 'entra', objectId } }` issues one |
| `POST /api/manage/index/admin/systems/{systemId}/revoke` | Global Administrator | Revokes one |

The threat analysis is [threat model section 22](threat-model.md#22-the-index-changes-webhook).
