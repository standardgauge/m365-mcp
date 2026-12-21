# Index grants

Status: built, off by default. Turn it on with `MCP_INDEX_GRANTS_ENABLED=true`
and the settings below. People opt in from the [search index
console](index-console.md), which creates, renews and ends grants. The [sync
loop](index-sync.md) opens grants in the sync copy, when it is turned on there.

An index grant lets the [sync-only copy](sync-copy.md) of this server read one
person's mail for a retrieval index while that person isn't present. The
person opts in, picks how long it lasts, and consents to a separate app
registration that carries delegated `Mail.Read` and nothing else. The server
keeps that registration's refresh token in a grant store of its own. That is
the whole grant.

A grant is not a session and not a key. Nobody is handed a bearer for it, it
has no route and no tool, and nothing a request can reach can use one. Only
the sync copy's own loop opens a grant, through one function,
`openGrantForSync`, and that function refuses to run anywhere else. The design
and its risks are reviewed in [threat review: index grants](index-grants-threat-review.md);
this page describes what was built.

Code: [`src/services/indexGrants/`](../src/services/indexGrants/).

## What a grant can reach

| | |
|---|---|
| Identity Graph sees | The person, delegated, through the separate grant registration |
| Graph permission on the token | Delegated `Mail.Read` only. Entra won't issue that registration anything else, and the server refuses any token response that names more |
| What the server lets it read | Folders of the person's own mailbox, through the change feed, the batch read, the batch check and the presence check's listing of recently changed messages (ids only) |
| Never | Junk Email, Deleted Items, Drafts, or mail received before the window |
| Write, send, move, delete | No. Graph won't allow it with `Mail.Read`, and the grant's Graph client refuses every method but GET before anything is sent |
| Anything but the person's own mail | No. Files, calendar, contacts, the directory, `$batch` and other people's mailboxes are refused before anything is sent |

Read-only is Entra's limit. The window, the excluded folders and the deny
lists are this server's. Code running in the sync copy that isn't this
server's skips them and reads all of each opted-in person's mail. It still
can't send, write or delete anything, and it can't reach anyone who didn't
opt in. That is the residual the threat review records.

## Settings

| Setting | Meaning |
|---|---|
| `MCP_INDEX_GRANTS_ENABLED` | `true` turns grants on. Read on every call. With it unset, every entry point refuses with `disabled` and nothing is read or written |
| `MCP_INDEX_GRANT_KEY` | 32 random bytes as 64 hex characters (`openssl rand -hex 32`). Encrypts the grant store and the change feed's cursors. Refused if it equals `MCP_DATA_ENCRYPTION_KEY` or `MCP_SESSION_HMAC_KEY` |
| `MCP_INDEX_GRANT_CLIENT_ID`, `MCP_INDEX_GRANT_CLIENT_SECRET` | The separate grant registration. Refused if the client id is the one people sign in through (`AZURE_CLIENT_ID`) |
| `MCP_INDEX_GRANT_REDIRECT_URI` | Where Entra returns a person after they consent: `https://<host>/api/index/consent/callback`, registered on the grant registration |
| `MCP_INDEX_MAIL_WINDOW_DAYS` | How many days of mail a grant may read, 1 to 3650. Required: there is no default, because the right length depends on how fast the deployment's sync can keep the window checked |
| `MCP_INDEX_GRANT_DAILY_OPERATIONS` | Sync operations one grant may run in a UTC day: change feed pages, batch reads, batch checks and the presence check's listings. Default 10,000, enough for a full resync of a large mailbox in a day |

The answering copy, where people opt in, needs all of them except the window
and the daily cap. The sync copy needs all of them and must hold neither
`MCP_DATA_ENCRYPTION_KEY` nor `MCP_SESSION_HMAC_KEY`.

With `syncCopy` on, the templates give the sync copy every setting above but
the redirect URI, which only the consent flow reads, and turn grants on there
([sync-only copy](sync-copy.md#deploying-it)):

| Template parameter | Setting | How it reaches the sync copy |
|---|---|---|
| `mcpIndexGrantKey` | `MCP_INDEX_GRANT_KEY` | Key Vault secret `mcp-index-grant-key` |
| `mcpIndexGrantClientSecret` | `MCP_INDEX_GRANT_CLIENT_SECRET` | Key Vault secret `mcp-index-grant-client-secret` |
| `mcpIndexGrantClientId` | `MCP_INDEX_GRANT_CLIENT_ID` | Plain setting |
| `azureTenantId` | `AZURE_TENANT_ID` | Plain setting |
| `mcpIndexMailWindowDays` | `MCP_INDEX_MAIL_WINDOW_DAYS` | Plain setting |
| `mcpIndexGrantDailyOperations` (optional, `0` for the default) | `MCP_INDEX_GRANT_DAILY_OPERATIONS` | Plain setting, only when set |

Only the sync copy's storage identity may read the two secrets. The deployment
refuses a grant key that isn't 64 hex characters or that decodes to either
session store key, a missing client id or client secret, a grant client id
equal to `azureClientId`, and a window outside 1 to 3650 days. The sync copy
refuses to start with any of them missing or unusable, so it never becomes
ready unable to open a grant. The templates don't yet give the answering copy
the grant key or the registration; it needs them once the console page lands
(below).

### The grant registration

Register a second app in Entra for grants, beside the one people sign in
through:

1. **App registrations → New registration.** Single tenant. Add the redirect
   URI above, `https://<host>/api/index/consent/callback`, as a **Web**
   redirect.
2. **API permissions.** Remove `User.Read`. Add **Microsoft Graph → Delegated
   → `Mail.Read`**, and nothing else. Add no application permission, ever.
3. **Certificates & secrets.** Create a client secret and keep it in Key
   Vault, as you keep the main registration's.
4. Grant admin consent for `Mail.Read` only if the firm wants people to skip
   the consent prompt; otherwise each person consents for themselves at
   opt-in.

The registration is a second lever for ending every grant at once: disabling
its service principal in Entra (**Enterprise applications → Properties →
Enabled for users to sign in: No**) stops every grant's next refresh, whatever
the grant store holds.

The threat review requires alerts on any change to this registration's
permissions before the index is turned on. Those are deployment rules, set up
with the rest of the index.

## The lifetime

The person picks 14, 30, 90, 180 or 365 days, or `always`. The menu starts on
90. The lifetime counts from the moment they chose it: at opt-in, and again
when they renew or change it.

- **Only the person, signed in to the console, can renew.** `renewGrant` takes
  their console session and refuses anyone else and any agent key. A renewal
  carries a newer opt-in number, because it is a new entry in the index's
  record. A sync session opened for the older number before the renewal is
  refused at its next request and ends nothing: the renewed grant stays, with
  no stop written for it, and opens with its own number.
- **Renewing is consenting again.** The answering copy never decrypts a stored
  grant, so it can't carry the old refresh token over. The person consents to
  the grant registration again, as at opt-in, and `renewGrant` seals the new
  refresh token from that consent in place of the old one, which it replaces
  without opening. A consent by anyone else, or one this server didn't redeem,
  is refused.
- **Use never extends it.** Nothing the sync copy does moves the anchor. The
  sync copy only records when a sync last succeeded, which the 14-day rule
  counts from, and that is a separate field.
- **A shorter choice takes effect at once,** because the new lifetime counts
  from now.
- **An expired grant can't be renewed.** The person opts in again.
- **`always` has no end date** and still ends in every other way below.

The lifetime, the anchor, the opt-in number and the owner are bound into the
encrypted token's additional data, so editing any of them in storage makes the
row fail to decrypt rather than live longer.

**What "the person's own live session" means here.** A grant needs the
refresh token behind it to keep working, and nothing more. It does not need an
interactive session under the 30-day sign-in cap, so a grant runs to the
lifetime the person chose. The console should say so at opt-in.

## How a grant ends

| Event | What happens | Kind of stop |
|---|---|---|
| The person opts out | `endGrant(…, 'opted-out')` | `stop`, passed to the index |
| An administrator or the webhook stops it | `endGrant(…, 'admin' or 'webhook')` | `stop`, passed to the index |
| 14 days without a successful sync | The sync copy ends it when it next tries to open it | `stop`, passed to the index |
| The index reports the target stopped | `recordIndexStop(owner, recordNumber)`, written here at once | `ended`, covering every opt-in before that record number |
| The opt-in numbers don't match | The sync copy ends it when the index names a newer number than the grant carries. When the grant carries the newer one, the person renewed after the number was named: the open or the session is refused as `renewed` and the grant is left alone | `ended` |
| The person signs out everywhere | The logout route ends it before it deletes the sessions. If it can't, logout answers 503 and the person stays signed in to retry | `ended` |
| The person leaves, or Entra revokes their sessions, resets their password or disables the account | The next refresh fails with `invalid_grant`, and the sync copy ends the grant | `ended` |
| The chosen lifetime runs out | The sync copy ends it, before the refresh | `ended` |
| The grant registration issues more than `Mail.Read` | The token is never used, the grant is ended, and the server logs `ALERT grant registration issued more than Mail.Read` | `ended` |
| A newer opt-in from the same person | The older grant is ended first | `ended` |
| `MCP_INDEX_GRANTS_ENABLED` is turned off | The answering copy ends every grant when it starts with the setting off ([turning it off](index-console.md#suspend-and-end-all)) | `ended`, `feature-off` |

Ending a grant writes a row to the stop record first and then deletes the
grant row. A failure part way leaves a stop with nothing to stop, never a
grant without one.

The sync copy ends only the grant it judged. A renewal keeps the grant id and
advances the opt-in number, so the sync copy passes both to `endGrant`
(`only`), which writes nothing and deletes nothing when the row has moved on
since it was read. An ending judged on the old row, Entra refusing the token
the renewal replaced for one, never deletes the renewed grant.

## The stop record

The index keeps a record of its own and checks it on every write. That check
runs after the text has reached the index, so it can't be what stops a read.
This server keeps its own record, `IndexGrantStops`, and the sync copy checks
it before every read.

- **Append-only.** Rows are created and never updated or deleted by this
  server. A test fails if any other operation reaches the table.
- **Each row covers opt-in numbers up to a value.** A grant whose number a row
  covers is refused and ended, whatever the grant table says. A copy of a
  grant row restored from a backup taken before the stop is refused the same
  way.
- **A pending stop is a stop.** A `stop` row counts from the moment it is
  written. It is confirmed with a separate row once the index has recorded it
  (`confirmStop`), and until then no new opt-in is accepted for that person.
- **A new opt-in needs a newer number.** `createGrant` refuses a number any
  row covers, so a person comes back only by opting in again.
- **A row this build can't read covers everything.**
- **When the record can't be read, nothing is read through any grant.**

## What every read passes

`openGrantForSync(owner, optInNumber)` checks, in this order, before the
refresh token is redeemed:

1. Grants are on.
2. This is the sync copy (`MCP_RUN_MODE=sync`) and it holds neither session
   store key.
3. Every grant setting is present and safe.
4. An administrator hasn't suspended the sync copy ([suspend and end
   all](index-console.md#suspend-and-end-all)). Suspended, the grant is refused
   with `suspended` and kept.
5. No clear covering the mailbox is waiting for the index ([clearing](index-console.md#clearing)).
   Held, the grant is refused with `held` and kept.
6. The stop record covers no part of the grant.
7. The opt-in number matches the one the index named. A grant carrying a
   newer number was renewed since, and is refused as `renewed`, not ended.
8. The lifetime hasn't run out.
9. A sync has succeeded in the last 14 days, counted from this server's own
   record.
10. An audit row for the open is written.

Then the token is redeemed for `Mail.Read`, the rotated refresh token is
stored, and the ids of the mailbox's Junk Email, Deleted Items and Drafts are
looked up. That lookup is an operation like the others: it is reserved
against the day's cap first, and its three requests hold the grant's lease
and take its two shared Graph slots, so opening a grant while an earlier
session is still reading never puts more than two requests in flight.
Another replica holding the grant refuses the open as `try-again`.

The session it returns offers four operations: `listFolders`, the list of the
owner's folders after policy that the sync loop sends the index, and three on
one folder each, `readChanges`, `batchRead` and `batchCheck`. Before each one it reads the
grant and the stop record again and repeats checks 4 to 9, reserves the
operation against the day's cap, and writes an audit row naming the grant and
the folder. Any of those failing refuses the operation before Graph is called.
A grant ended while a session is open stops that session at its next
operation. So does a renewal: the session was opened for the old opt-in
number, so it is refused as `renewed` at its next operation or Graph request,
and the renewed grant stays. The next work, naming the new number, reads
through it.

Each operation then runs with the grant's own bounds, not with anything the
index sent:

- an excluded folder is refused whole, by Graph's well-known name or by the
  mailbox's own id for it;
- the change feed reports a message received before the window as `removed`,
  without reading its label;
- the batch read and check report it `removed` before reading its label or
  body;
- every request goes through a Graph client that refuses any method but GET,
  and any path outside the owner's own folder list, mail folders, their child
  folders and messages, before it is sent;
- the opening lookups, the folder list, the batch read, the batch check and the presence check's listing hold the grant's lease
  and share its two Graph slots with the change feed, so at most two requests
  are in flight per mailbox across replicas
  ([index change feed](index-change-feed.md#rate)).

### Fails closed

| What can't be done | Result |
|---|---|
| Read the stop record | `record-unavailable`, nothing read |
| Read or authenticate the grant row | `record-unavailable` |
| Write the audit row | `audit-unavailable`, nothing read. Audit writes for people's own calls fail open; a grant's don't |
| Write the day's count | `record-unavailable` |
| Reach Entra | `try-again`, the grant is kept |
| Look up the excluded folders, or hold the grant to do it | `try-again` |

Each person sees their count of today's operations on their console page
(`grantOperationsToday`, read-only, in `usageCount.ts`).

## What the sync copy holds

The sync copy holds the grant store and its key, and the change feed's cursors,
which are now encrypted under the grant key too. It holds no person's session
and neither key to the session store:

- the grant functions refuse to run in a process that has
  `MCP_DATA_ENCRYPTION_KEY` or `MCP_SESSION_HMAC_KEY` set;
- the [sync identity check](sync-copy.md#what-keeps-the-two-apart) fails CI if
  the sync app's template or its evaluated snapshot names either key;
- the code that uses a grant never imports the session store, its MSAL cache
  or the sign-in registration's client (`src/__tests__/indexGrantsNoSurface.test.ts`).

The answering copy creates, renews and ends grants, and never decrypts one:
creating and renewing seal a refresh token from a fresh consent. The one
function that decrypts a grant, `loadGrantSecret`, refuses to run outside the
sync copy, and a test fails if a decrypt appears anywhere else in the grant
code.

## With grants off

Every exported grant function that reaches storage or Entra refuses with
`disabled` before it does anything, so no grant table is created or read and
no token request is sent. That includes the console's calls (`createGrant`,
`renewGrant`, `endGrant`, `describeGrant`, `grantOperationsToday`), the stop
record, the daily count and the sync copy's own calls. A test calls each one
with grants off and checks that no table appeared and nothing was sent.

The image also refuses to start as the sync copy (`MCP_RUN_MODE=sync`) while
`MCP_INDEX_GRANTS_ENABLED` is not `true`: the startup check exits before the
Functions host starts, and the function loader throws as a backstop. The sync
copy exists only to read through grants, and the sync app's template sets the
switch on, so deploying that app is what turns grants on there.

## Tables

| Table | Holds | Written by |
|---|---|---|
| `IndexGrants` | One row per opted-in person: grant id, lifetime, anchor, opt-in number, last sync, and the refresh token encrypted under the grant key with those fields bound in | Answering copy (create, renew, end); sync copy (rotated token, last sync, end) |
| `IndexGrantStops` | Append-only stop and ended rows, confirmations, the suspend switch's rows, and clear holds and their releases | Both copies (the switch: answering copy) |
| `IndexGrantUsage` | Operations per person per UTC day | Sync copy |

No table is created until grants are on and something is done with one.

## What isn't here

- **Confirming pending stops with the index.** The [sync loop](index-sync.md)
  only reads; passing a stop on is the answering copy's call.
- **The grant settings on the answering copy** in the templates. The grant
  key and the grant registration's client secret are written to Key Vault by
  the sync module, readable by the sync copy's storage identity alone; the
  answering copy needs both, the client id and the redirect URI for the
  console's opt-in.
- **Sync reads without matching index writes.** The alert that compares the
  two needs the index's half.
