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
| Accepted | The grant is recorded, and a reminder goes on the person's calendar. |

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

1. A stop is this server's first. The grants it covers are ended in this
   server's own stop record and the sites it covers are removed, so the sync
   copy stops reading at once, whatever the index does.
2. The request is written to `IndexRequests` before anything is sent, so a
   crash or a restart doesn't lose it.
3. It is sent. If the index answers with the entry's number, the request is
   accepted, the stops in step 1 are confirmed, and the console says the clear
   is under way. Only a count of zero makes it done.
4. Otherwise, because the index can't be reached or can't write the entry, the
   console says **not cleared yet**, and:
   - nothing here uses the target: search leaves it out and no opt-in covering
     it is sent;
   - the request is sent again every minute, with the same request id;
   - after five tries the operator is alerted, once, by a log line carrying
     `ALERT clear not recorded by the index` with the request id and the kind
     of target.

The console shows each clear with the count before, the count after, and when
the last backup still holding the data expires.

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
sees a mailbox's coverage: that would say how much mail someone has.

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

- **Suspend** stops the sync copy reading anything and keeps every grant, so a
  suspected compromise can be contained without making everyone opt in again.
  It is kept as append-only rows in the stop record, which the sync copy reads
  before every read; the newest row decides, and a row it can't read counts as
  suspended. Refused reads say `suspended`.
- **End all** is a clear and stop of the whole firm: every grant is ended in
  this server's record, every site is removed, and the index is asked to
  empty and stop everything.

Turning `MCP_INDEX_GRANTS_ENABLED` off refuses every grant and stops the sync
copy, which won't start with it off, but deletes no rows. Use end all first
when the intent is to end everything. A site the sync copy's identity was
granted stays granted at the site until someone removes it there.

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
and protocol version (`5.0.0`) as `find`: `status`, `opt_in`, `stop`, `clear`
and `clear_status`. Every answer is checked field by field, and one that
doesn't fit is treated as the index being unavailable.
