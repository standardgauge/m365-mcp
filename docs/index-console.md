# The search index console

Status: built, off by default. It is on when index grants are on
(`MCP_INDEX_GRANTS_ENABLED=true`, [index grants](index-grants.md)), and it
talks to the retrieval index that `search_by_meaning` uses
([search by meaning](search-by-meaning.md)). With the setting off, every route
below answers 404, the console shows nothing new, nothing is read or written,
and the tool list is unchanged.

The console is where people decide what goes into the index, and where it is
taken out again. A person opts their own mailbox in or out and clears it. An
administrator picks shared sites, clears any person, any site or the whole
firm, and holds two switches for incidents. None of it is a tool: an agent key
can't opt anyone in, clear anything or touch a switch, because these routes
take only the browser's console session (threat model row 7.3).

Code: [`src/services/indexConsole/`](../src/services/indexConsole/), routes in
[`src/functions/index/indexConsole.ts`](../src/functions/index/indexConsole.ts)
and [`src/functions/admin/manageIndex.ts`](../src/functions/admin/manageIndex.ts),
page in [`src/admin/components/IndexConsole.tsx`](../src/admin/components/IndexConsole.tsx).

## The index's record

The index keeps a write-once record of everything that turns a mailbox or a
site on or off: opt-ins, renewals, sites added, stops and clears. Each entry has
a number, and the order of the numbers is the only order that counts. The index
refuses an opt-in that was agreed to before a stop covering it was recorded.
This server never decides what is on; it asks, and it believes the index only
once the index has answered with an entry's number.

## Opting in

1. **The screen.** When a person opens the opt-in screen, the console asks the
   index for the newest entry number it has applied (`status`) and keeps it on
   the screen, with a request id of its own. If the index can't answer, there
   is no screen.
2. **The length.** The person picks 14, 30, 90, 180 or 365 days, or always.
   The menu starts on 90. The console says plainly what a grant does and how it
   ends.
3. **Consent.** They consent to the separate grant registration, which carries
   delegated `Mail.Read` and nothing else. Before sending them there, the
   console checks that no clear of their mailbox is waiting (below).
4. **The opt-in.** Back from Microsoft, the console sends the opt-in with the
   screen's request id and the number read in step 1, and nothing else. The
   number is never read again after the person agrees: a number read later
   could be newer than what they saw, and an opt-in carrying it could get past
   a stop they never saw.
5. **The grant.** Accepted, the grant is recorded with the entry number the
   index gave the opt-in, which every later read carries.

What can go wrong, and what happens:

| The index answers | What the console does |
|---|---|
| Refused for good, `stopped_since_seen` above all: something stopped the mailbox after the screen was shown | The screen is marked refused. Nothing is recorded, and nothing is ever sent again for that screen, by the person or by anything here. The console shows the screen again, which reads the number again, and agreeing there is a new request. |
| Try again (`unavailable`, `throttled`, `firm_clearing`, or no answer) | Nothing is recorded and the screen stays open. Agreeing again sends the same request id and the same number, which the index answers with its first answer. Nothing retries by itself. |
| Accepted | The grant is recorded, then the screen is marked accepted, and a reminder goes on the person's calendar. |
| Accepted, and the grant or site can't be recorded here | The screen is marked refused with `not_recorded`, never accepted, and nothing is read: there is no grant. The consent's code is already spent, so the console shows the screen again and the person consents again. |

**Held while a clear waits.** While a clear covering the mailbox is still
waiting for the index, no opt-in for it is sent, so a clear that lands late
can't undo a newer choice. The console says so, and the person tries again once
the clear shows as recorded.

**Renewing** is the same flow with the kind `renewal`: a new entry, a new
consent, and the length counted again from now, so a shorter choice takes
effect at once. Syncing never extends it.

**The consent redirect decides nothing.** Microsoft sends the person back to
`/api/index/consent/callback`, a request from another site that carries no
console cookie this server can trust. That route only hands the code and the
screen id to the console in the URL fragment, which the browser never sends to
a server. The console posts them to `/api/manage/index/me/agree` under the
person's own console session. The code is single use and bound to the screen's
PKCE verifier, which is sealed under the data key on the screen and never
leaves this server, and the consent's ID token must name the person the screen
was shown to. A screen lasts 30 minutes. Register
`https://<host>/api/index/consent/callback` as the grant registration's
redirect URI and set `MCP_INDEX_GRANT_REDIRECT_URI` to it.

## Shared sites

An administrator picks sites from the allow-list, and how long the reading
lasts from the same menu, starting on 90 days. Before adding one, the console
tells them that everything in the site will be indexed, including folders most
people there can't open, and asks them to confirm it. A site goes in through
the same screen and the same rules as a mailbox, with the kind `site_added`;
renewing it is `renewal`. A site is in `IndexChosenSites` only once the index
has answered with its entry number, and the reminder goes on the calendar of
the administrator who picked it.

The allow-list is checked when the screen is shown and again when the
administrator agrees, before anything is sent. A site taken off the list in
between is refused (`not_allowed`), the screen is marked refused, and nothing
is sent or stored.

## Clearing

| Who | What they can clear |
|---|---|
| A person | Their own mailbox |
| An administrator | Any person, any site, or the whole firm |

Every clear asks which kind:

- **Clear and rebuild** empties the target and syncs it again from the start.
- **Clear and stop** also ends the reading, so nothing returns until someone
  opts in again or picks the site again. Opting out is a clear and stop. An
  administrator clearing after a leak should choose stop.

**A clear counts once the index has recorded it, and not before.** What
happens:

1. A hold on the target is added to this server's stop record. The sync copy
   reads that record before every open and every operation, and reads nothing
   a hold covers, a rebuild included, until the hold is released, for a
   mailbox and a chosen site alike. A hold refuses with `held` and keeps the
   grant or the chosen row.
2. The request is written to `IndexRequests` before anything is ended or
   sent, so a crash, a restart or a failure part way doesn't lose it. If a
   read shows it wasn't written, nothing has been ended or asked, the console
   says so, and the hold is let go as below. If whether it was written can't
   be told, the hold stays.
3. A stop is this server's next. The grants it covers are ended in this
   server's own stop record and the sites it covers are removed, so the sync
   copy stops reading for good, whatever the index does. If that fails part
   way, the request stays waiting and the next try finishes it before sending
   anything.
4. It is sent. If the index answers with the entry's number, the request is
   accepted, the stops in step 3 are confirmed, the hold is released, and the
   console says the clear is under way. The console then asks the index for
   the counts each time it shows the clear, and reads its page again every 15
   seconds while one is under way. Only a count of zero makes it done. An
   answer about another clear or another request is ignored.
5. Otherwise, because the index can't be reached or can't write the entry, the
   console says **not cleared yet**, and:
   - nothing here uses the target: the sync copy reads nothing the hold
     covers, search leaves it out and no opt-in covering it is sent;
   - the request is sent again every minute, with the same request id;
   - after five tries the operator is alerted, once, by a log line carrying
     `ALERT clear not recorded by the index` with the request id and the kind
     of target.

A hold left without a waiting request behind it, because its release or its
request couldn't be written, is released by the minute's retry round once it
is two minutes old. A hold is never let go while a request might still be
kept under its id: first a void row is created in `IndexRequests` under the
request's own key, and only then is the release written. A row is created
there only where none is, so the void and the request exclude each other.
If the request lands first, the void is refused and the hold stays with the
request. If the void lands first, a later try of that request id is refused
`released` and starts again under a new id.

The console shows each clear with the count before, the count after, and when
the last backup still holding the data expires.

**Clears from other systems.** Another system the firm runs can ask for a
rebuild or a stop through the [index changes webhook](index-changes.md). Its
clears take the same path and are listed with the others. A webhook rebuild
can be **waiting for its slot**: rebuilds through the webhook are capped at
one an hour per mailbox or site, and the target is held until the slot. An
administrator's rebuild from the console never counts against that cap, and
releases a partition the cap holds.

**If this server is restored** from a backup taken while a clear was waiting,
that request can be lost. The person who asked was told it hadn't happened.
The alert names the request, so the operator restoring this server asks the
administrator to repeat any clear that was waiting.

## What the console shows

For a person, their own mailbox: when it last synced, its coverage and whether
the first pass has finished, the last error, the length they picked and its
end, the date of their reminder, how many times the sync copy read their mail
today, and their clears.

For an administrator: every site in full (age, coverage, first pass, last
error, length and end), every opted-in mailbox by age and last error only, the
index's health signals, every clear, and the switches. An administrator never
sees a mailbox's coverage: that would say how much mail someone has. A site
whose index the index hasn't read into memory yet, after a restart, a failover
or a new build, shows "index loading" beside its age, from the `indexLoading`
the index puts on that site's report on `status`. Until every site's index is
loaded, a question over sites is answered by keyword (see [search by
meaning](search-by-meaning.md#when-the-answer-is-by-keyword)).

When the index can't be asked, the console says so instead of showing old
figures.

## Reminders

When a person opts in or renews, or an administrator picks or renews a site,
the console puts a short event on that person's own calendar ahead of the end
date, written with their own sign-in, as agent key reminders are. Nobody else
is invited, so nothing is sent.

| Length | Reminder |
|---|---|
| 90, 180 or 365 days | 14 days before the end |
| 30 days | 7 days before |
| 14 days | 3 days before |
| Always | None |

A reminder that can't be written doesn't undo the opt-in; the console reports
it.

## Suspend and end all

Two switches, in the admin console and in the [incident
response](incident-response.md#the-search-index) steps:

- **Suspend** stops the sync copy reading anything, mail and chosen sites
  alike, and keeps every grant and every chosen site, so a suspected
  compromise can be contained without making everyone opt in again or
  choosing the sites again. It is kept as append-only rows in the stop record,
  which the sync copy reads before every read: before a grant or a site is
  opened, before every operation on one already open, and before a site sync
  cycle starts, so neither the tripwire nor the label proof reads anything
  while it is on. The newest row decides, and a row it can't read counts as
  suspended. A row written in the same millisecond as the newest one is keyed
  one millisecond after it, so a resume straight after a suspend always wins.
  Refused reads say `suspended`. After Resume the next work reads again, the
  sites included.
- **End all** is a clear and stop of the whole firm: every grant is ended in
  this server's record, every site is removed, and the index is asked to
  empty and stop everything.

**Turning `MCP_INDEX_GRANTS_ENABLED` off ends every grant.** The sync copy
won't start with it off. The answering copy, when it starts with the setting
off, ends every grant it finds, each with an `ended` row (`feature-off`) in the
stop record, and removes every chosen site. It does that again every minute
for as long as the setting stays off, so a grant or site written after the
first sweep by a copy still running with the setting on, during a rollout, is
ended too. It logs `ALERT grants not ended with the feature off` each time it
can't. Turning the setting back on brings nothing back: each
person opts in again and an administrator picks sites again. The index isn't
told, so use end all first when the index should also empty everything. A
deployment that never turned the setting on has none of these tables, and
nothing is created or written. A site the sync copy's identity was granted
stays granted at the site until someone removes it there.

## Routes

| Route | Who | Does |
|---|---|---|
| `GET /api/manage/index/me` | The person | Their page |
| `POST /api/manage/index/me/screen` | The person | Shows the opt-in or renewal screen |
| `POST /api/manage/index/me/consent` | The person | Keeps the length and returns the consent URL, or says the opt-in is held |
| `POST /api/manage/index/me/agree` | The person | Sends the opt-in and records the grant |
| `POST /api/manage/index/me/clear` | The person | Clears their mailbox |
| `GET /api/manage/index/me/clears/{id}` | The person | One of their clears |
| `GET /api/index/consent/callback` | Anyone | Hands the consent back to the console; decides nothing |
| `GET /api/manage/index/admin` | Global Administrator | The administrator's page |
| `POST /api/manage/index/admin/site-screen` | Global Administrator | Shows the screen for a site |
| `POST /api/manage/index/admin/sites` | Global Administrator | Adds or renews it |
| `POST /api/manage/index/admin/clear` | Global Administrator | Clears a person, a site or the firm |
| `GET /api/manage/index/admin/clears/{id}` | Global Administrator | One clear |
| `POST /api/manage/index/admin/suspend` | Global Administrator | Suspends or resumes the sync copy |
| `POST /api/manage/index/admin/end-all` | Global Administrator | Ends every grant and site |
| `GET /api/manage/index/admin/systems` | Global Administrator | The webhook's credentials, and partitions its rebuild cap holds ([index changes webhook](index-changes.md)) |
| `POST /api/manage/index/admin/systems` | Global Administrator | Issues a credential |
| `POST /api/manage/index/admin/systems/{systemId}/revoke` | Global Administrator | Revokes one |

The three `systems` routes also answer 404 while `MCP_INDEX_CHANGES_ENABLED` is
off.

## Tables

| Table | Holds | Written by |
|---|---|---|
| `IndexRequests` | Clears, waiting or accepted, with the index's clear id and counts, and the per-person stops each one wrote | Answering copy |
| `IndexOptInScreens` | Each screen: the target, the number it read, its request id, the length picked, the sealed PKCE verifier, and how it ended | Answering copy |
| `IndexChosenSites` | The sites in the index, each with its length and entry number | Answering copy; the sync copy reads it |

The suspend switch's rows are in `IndexGrantStops` ([index
grants](index-grants.md#the-stop-record)).

## The index's calls

The console uses five of the index's calls, over the same transport, identity
and protocol version (`8.0.0`) as `find`: `status`, `opt_in`, `stop`, `clear`
and `clear_status`. Every answer is checked field by field, and one that
doesn't fit is treated as the index being unavailable.
