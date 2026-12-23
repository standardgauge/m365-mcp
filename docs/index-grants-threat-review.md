# Threat review: index grants

Status: review of a proposal. December 2026. Built since: the sync copy's
shell (its mode, its app and its own identity, with the build check that keeps
that identity off the answering copy; [sync-only copy](sync-copy.md), threat
model section 16), and the mail grants themselves with C3, C6, C7, C10 and C12
and this server's half of C9 ([index grants](index-grants.md), threat model
section 18). For C10, the image refuses to start as a sync copy while
`MCP_INDEX_GRANTS_ENABLED` is off, and the sync app's template turns it on. The console page
that creates and ends grants is built, with C8's suspend and end-all switches and C9's per-person
count of reads ([search index console](index-console.md), threat model section 19). Turning the
feature off stops the sync copy and ends every grant and chosen site here, as C8 asks; end all
also asks the index to empty and stop everything. The site identity, its grants and C4's check that
the permission alerts are live are built ([chosen sites](index-sites.md), threat model section 21),
and so is the sync loop, which reads opted-in mail through grants and chosen sites through the site
identity ([index sync loop](index-sync.md), threat model section 20). Still open: the row 6.2
decisions on who may run code as the sync copy and which identity holds the Graph app role or any
Exchange RBAC for Applications assignment. A site's reads are held while a clear covering it, or
the firm, waits for the index, as a mailbox's are (threat model row 19.3).

**Result: not a pass.** The current design is much smaller than the one this
review first looked at. This server now makes every call: nothing outside it
uses a grant, and no workload authenticates to it with an Entra token. That
removes the largest risks the first pass found. What is left is the second copy
of this server that fills the index. It acts for people who aren't present, and
for shared sites it holds this server's first application permission.
[Changes needed first](#changes-needed-first) lists nine changes. One of them
is High: the sync copy's checks on its own identity miss an application
permission that would read every mailbox. As proposed, code running in the sync
copy would also have held every signed-in person's full delegated access, write
and send included. The operator has since narrowed that for the first release
(C12): the sync copy holds no person's session and can't read the session
store, and mail grants come from a separate app registration with delegated
`Mail.Read` only. A firm that can't build the permission alerts in C4 can't
turn the index on. Both are recorded under
[Decisions for the operator](#decisions-for-the-operator).

## What is being reviewed

A retrieval index has been proposed that runs beside this server, in the same
firm's Azure subscription and virtual network. It stores vectors and ids, never
text. Every hit it suggests is read live through this server, as the person
asking, before anything reaches the model, so the controls in this repository
still decide what a person sees.

The index has no public address and calls nothing back. This server makes
every call to it: searching, filling and clearing. To fill it, the proposal
runs this server's image a second time:

- **The answering copy** is this server as it is today, plus a search tool, a
  console page for opting in and a clear webhook. It answers people and passes
  their opt-ins, stops and clears to the index.
- **The sync copy** is the same image with no tools, no sign-in, no public
  address and no route that returns content. It asks the index what is due,
  reads it from Microsoft 365, and sends clean text to the index's writer.

Two kinds of source, two ways of reading them:

- **A person's mail, through an index grant.** A person opts in from their
  console page and picks a lifetime. The server records a grant, limited to
  mail, read-only, and to the sync operations (a change feed, a batch read that
  returns clean text in chunks, a batch policy check that returns allowed or
  removed, and a read of the firm's tag list). No bearer is issued and no
  inbound request can use it. Only the sync copy's own loop can. The proposal
  made a grant a narrowed session row like an agent key's. The operator's
  decision (C12) changes that: the person consents, at opt-in, to a separate
  app registration that carries delegated `Mail.Read` and nothing else, and the
  grant holds that registration's refresh token in a grant store of its own,
  apart from the session store and under its own key. No mailbox is indexed
  until that is built.
- **A shared site, through the sync copy's own managed identity.** An
  administrator picks sites from the allow-list. The sync copy reads them with
  Graph's `Sites.Selected` application permission, granted the read role on
  each chosen site. There is no user account and no password.

Every opt-in, stop and clear is an entry in a write-once control record that
only the index can add to, and the index checks each target's state against
that record on every search and every write. That check is the index's own.
This server needs one of its own as well, for the reason under
[C7](#stops-this-server-decides).

Today every Graph call this server makes is triggered by a request carrying a
session token a person or their agent holds, and every one is delegated. The
sync copy breaks both: it causes delegated calls for people who are absent,
and app-only calls for sites. That is the largest change to this server's
security model so far, which is why it gets its own review.

The clear webhook is a second new way in. It is reviewed here only where it
ends a grant.

### What changed since the first pass

The first pass of this review looked at an earlier version, in which a
separate sync worker called grant routes on this server with its own managed
identity, and a dedicated Entra user read the shared sites. Three of its eleven
changes no longer apply, one is replaced and one is rewritten:

| First-pass change | Now |
|---|---|
| C1, pin the worker's identity on inbound calls | Gone. Nothing calls this server with a grant, so there is no inbound Entra token to check. The index pins this server's two identities on its side instead. |
| C2, keep the grant routes off the public ingress | Gone. There are no grant routes. |
| C4, confine the dedicated reader account | Replaced by the new [C4](#the-sync-copys-identity). There is no reader account. |
| C5, keep the worker's job and exec rights to the trusted set | Folded into C4. The sync copy is part of this server, so the existing operator rule (row 6.2) covers it, as long as nobody narrows it. |
| C7, refuse grant use when stops can't be read | Rewritten as the new [C7](#stops-this-server-decides). The index's own check runs after the text has reached it, so it can't be what stops a read. This server keeps its own stop record and the sync copy checks it before every read. |

C3, C6 and C8 to C11 still hold, and are restated below against the current
design. C12 is new.

## What it can reach

| | Mail grant | Site access |
|---|---|---|
| Identity Graph sees | The person, delegated, through the separate grant registration | The sync copy's managed identity, app-only |
| Graph permissions on the token | Delegated `Mail.Read` only, if C4 holds on the grant registration | `Sites.Selected`, with the read role on each chosen site, and nothing else if C4 holds |
| What the server lets it do | Read the person's mail through the sync operations | Read the chosen sites through the sync operations |
| Policy applied before anything is sent to the index | Global and personal deny lists, blocked labels, the allow-list | Global deny list, blocked labels, the allow-list |
| Write, send, delete | No. The token carries `Mail.Read` only, so code running in the sync copy can't either | No. The identity has the read role only |
| Other people's mail | No | No, if C4 holds |

**The mail grant's read-only limit is Graph's.** As proposed, the refresh
token behind a grant was the one the person's own sessions use, with every
delegated scope the main registration carries, so read-only was only this
server's rule and any code in the sync copy could have redeemed it for write
and send. Under the decided design it comes from a registration consented for
delegated `Mail.Read` alone, and Graph won't issue it anything more. What stays
this server's are the narrower limits inside the person's mail: the window, the
excluded folders and the deny lists (C6). Code running in the sync copy that
isn't this server's skips those and reads all of each opted-in person's mail.
Two things keep the registration at `Mail.Read`: nobody consents more on it,
and nobody adds an application permission to it. C4 watches both.

**The site access's limits are Graph's, but nobody can see them from the
token.** `Sites.Selected` opens nothing until a site is granted to the identity
one at a time, and those grants are kept on the sites. The token says only
`Sites.Selected`, so neither this server nor the identity can list what it
reaches. The proposal answers that with an outside audit and a daily tripwire,
covered under [C4](#the-sync-copys-identity).

**It sees everything in a chosen site,** including folders most of the site's
members can't open. Nothing from them is returned to a person who can't open
it, because every hit is read live as the person asking. Their vectors are
stored, though, and a vector is close enough to content that it has to be
treated as content. The proposal tells the administrator this when they pick a
site. That is the right place for it.

**Who drives the reads.** The index tells the sync copy which partition is
due, hands back its cursors, and sends ids to check. The proposal treats a
compromised index as a real case (it can claim work is due and be sent more,
up to a cap), so everything the index sends is input from a less trusted
party. The sync copy has to bound every read by the grant or the site, not by
what the index asked for. That is C6. And it has to refuse to read for a
target that has been stopped, by its own record rather than the index's. That
is C7.

## Who can use it

Nobody outside this server. A grant has no bearer, no route and no tool, and
the site identity is attached only to the sync copy. That is a large
improvement on the first pass, and it moves the whole question to one place:
**who can run code as the sync copy.**

As proposed, the sync copy would have used the same session store and keys as
the answering copy, since a grant was a session row, and so could have
decrypted every stored session, each with the person's full delegated set. The
operator's decision (C12) removes that. The sync copy holds two things:

1. The grant store and its key: every opted-in person's grant, each a refresh
   token for delegated `Mail.Read` through the separate registration.
2. The site identity, which the answering copy doesn't have.

It holds no person's session, and neither the session store's access nor its
encryption key (`MCP_DATA_ENCRYPTION_KEY`, which today's shell already goes
without, row 16.5). That has to stay a tested property: a build check that
fails if the sync copy's deployment gets the session key or access to the
session table, the same way C4's check keeps its identity off the answering
copy.

So whoever can exec into the sync copy, roll it to an image of their own, or
change its command can read every opted-in person's mail and the chosen sites,
and can't send, write or act for anyone. Row 6.2 already says that Contributor
on the resource group controls the runtime and is kept to people trusted with
every user's Graph access. The sync copy needs the same rule, written down, and
no narrower "can restart the sync copy" role handed out for convenience.

**Which workloads hold the site identity.** A system-assigned identity belongs
to one resource. A user-assigned identity belongs to whatever it is attached
to, and anyone with Managed Identity Operator on it can attach it to a
container, a VM or a function of their own and get its tokens. The site
identity should be system-assigned to the sync copy, or user-assigned with
Managed Identity Operator held only by the same trusted set.

**It must not be the runtime identity.** This server's Container App already
has a managed identity, which reads Key Vault and storage. If `Sites.Selected`
were granted to that identity, the answering copy would hold it too, which the
proposal's own rule forbids. The sync copy needs a second identity for Graph,
and the answering copy's deployment must be checked for app role assignments on
Microsoft Graph, not only for which identity blocks its template lists.

## How it ends

| Event | What ends it | How fast |
|---|---|---|
| The person opts out | A stop in this server's own record (C7), written before it is passed to the index, then a stop in the index's control record | At once for reading, since the sync copy checks this server's record before every read. At once for searching and writing, since the index refuses the target in the same transaction. The grant row goes once both records hold the stop |
| An administrator or the webhook stops it | The same | The same |
| The person signs out everywhere | Logout deletes all of the person's session rows and, since grants now sit in their own store, has to delete the person's grants there as well | 30 seconds, as row 3.3 gives a deleted session, if the grant store's reads are cached no longer |
| Entra revokes the person's sessions, resets their password, or disables the account | The next refresh fails | Up to the cached access token's remaining life, about an hour |
| The person leaves the firm | The same, once the account is disabled | The same |
| No successful sync for 14 days | This server counts the 14 days from its own record of the last successful sync and stops the grant or site itself (C7). The index stops and purges the partition on its own count | 14 days |
| The chosen lifetime runs out | Sync stops, the entries expire under the 24-hour rule | At expiry, then 24 hours |
| A site is removed | A stop in this server's record, then in the index's control record | At once in both. The site's grant on the identity stays until someone removes it, and the next audit says so. |
| The feature is turned off | Not stated | Not stated |

**The lifetime (C3).** The operator has decided it: the person picks 14, 30,
90, 180 or 365 days, or always, starting on 90. Only the person, signed in to
the console, can renew, and syncing never extends it. That settles what the
first pass asked for, with one exception the operator chose knowingly.

"Always" has no end except opting out, signing out everywhere, leaving, or 14
days without a sync. Entra's refresh tokens slide: each use extends them. A
sync copy refreshing every hour keeps the grant registration's `Mail.Read`
alive for as long as the account exists, whether or not the person uses
anything again. Read access to their own mail is the reach, and nothing ends it
on a schedule. That is the residual, and it is recorded under
[Decisions for the operator](#decisions-for-the-operator).

Two things the decision leaves open, which the build has to settle:

- **What "the person's own live session" means.** The proposal says a grant
  also needs the person's own live session in this server. If that means an
  interactive session under the 30-day sign-in cap, every grant, "always"
  included, ends 30 days after the person last signed in, and the menu above
  30 days means little. If it means only that the refresh token still works,
  the grant runs to its chosen lifetime. The proposal should say which. I
  think the second is what's meant, and the console should say so in plain
  words at opt-in.
- **Where expiry is enforced.** The chosen lifetime has to be anchored on an
  immutable creation time and checked by this server before every refresh, the
  way row 3.2 checks a session's cap. The index's own expiry is a second check,
  not the only one.

**Ending all grants (C8).** The proposal lists "one switch ends all grants" as
a mitigation. That switch needs to exist in the admin console and in the
[incident response](incident-response.md) kill-switch steps. It needs a gentler
sibling that suspends the sync copy without ending grants, so a suspected
compromise can be contained without making everyone opt in again. Turning the
feature off should end every grant and stop the sync copy, not just hide the
console page. And because the site identity's token can't be revoked, the
switch alone doesn't end site access: the steps have to include removing the
identity's site grants, or deleting the identity. The separate grant
registration gives the end-all switch a second lever outside this server:
disabling that registration's service principal in Entra stops every grant's
refresh, whatever the grant store still holds.

### Stops this server decides

The index checks every target against its control record on every search and
every write, and hands out no work for a stopped target. That is the right
check for the index to make, and it can't be the one that stops a read. This
review treats a compromised index as able to claim work is due, and the index
receives the clean text before its own write path checks anything. A
compromised index can hand out work for a stopped target and keep what it is
sent. Checking the control record on its own writes then decides nothing, and
the grant this server still holds goes on moving data.

So the decision has to be this server's, made before the read (C7):

1. **This server keeps its own stop record.** Every stop that passes through
   it, from the person, an administrator, the webhook, a site removal or the
   feature being turned off, is written there first and passed to the index
   second. A stop that has been written here and not yet confirmed by the index
   is a stop. The record is append-only for stops: a target comes back only by
   a new opt-in from the person, signed in, or a new site choice by an
   administrator.
2. **The sync copy checks it before every read,** on the change feed, the batch
   read and the batch check, and refuses any grant or site that isn't active
   there, whatever the index sent.
3. **The stops the index starts are computed here as well.** The 14-day stop
   for no successful sync is counted from this server's own record of the last
   successful sync, not waited for from the index. Any other stop the index
   reports is written here at once.
4. **A restore can't revive a target.** After either side is restored from a
   backup, this server takes the union of the stops in its own record and the
   index's control record. A stop in either one holds.
5. **When this server's stop record can't be read, the sync copy reads
   nothing.** This is the first pass's C7, and it still holds.

With this in place, a compromised index chooses what is read only among active
targets, and C6 bounds that.

## What a stolen sync copy gets

Take the realistic cases: a compromised package in the image, code run in the
sync copy through a replaced command or image, or a token read from its
identity endpoint.

These are two different cases with very different reach.

**Code running in the sync copy gets** every grant in the grant store. Each
one is a refresh token for delegated `Mail.Read` through the separate
registration. It needs no tool. It can call Graph directly and read all of
every opted-in person's mail, past the window, the excluded folders and the
deny lists, which are this server's rules and not Graph's. It can't send,
write, move or delete, and it can't touch their files, because Graph won't
issue the token anything but `Mail.Read`. It gets no other session: the sync
copy holds neither the session store's access nor its key, so a person who
never opted in is out of reach. On top of that it gets the chosen sites
through the site identity, and any site or permission granted to either
identity by mistake before C4's alerts fire. The sync copy has outbound access
to Graph by design, so exfiltration has somewhere to go.

That is the operator's narrowed design. As first proposed, the same code would
have held every stored session with the full delegated set, write and send
included, the same as a compromise of the answering copy. The narrowing holds
only as long as the build check in [Who can use it](#who-can-use-it) keeps the
session key and table out of the sync copy, and C4 keeps the grant
registration at `Mail.Read`.

**A token read from the identity endpoint gets** the chosen sites, read-only,
for up to 24 hours, from anywhere. Managed identity tokens can't be revoked,
and Conditional Access for workload identities doesn't cover managed
identities. It gets no mail, no grant, and no session.

**Neither gets** any other firm's tenant. The limits of the sync operations,
no write, send or delete and nothing on a deny list or carrying a blocked
label, hold against a compromised index driving an unmodified sync copy. Code
running in the sync copy gets past the deny lists and blocked labels, and not
past `Mail.Read`, which is Graph's limit. C12 records that case as it is.

**How it would be noticed (C9).** Every read by a grant or the site identity
should write an audit row naming the grant or site. Today audit writes fail
open (row 8.1). That is the right trade for a person's interactive call and the
wrong one for an unattended copy reading everyone's mail, so sync reads should
be refused when their audit row can't be written. The best signal is one this
server and the index compute together: reads by the sync copy that aren't
matched by writes in the index within the hour mean something is reading and
not syncing. Reads per grant and per site should be capped at what a full
resync could need in a day, and each person should see on their console page
how many of their items were read today. Code with full control of the sync
copy can skip its own audit, so the index-side count is the half that matters.

**How it ends.** For code in the sync copy: the suspend switch, disabling the
grant registration's service principal, rotating the grant store's key, then a
new image. Every opted-in person is told their mail could have been read. For a
stolen token: remove the identity's site
grants or delete the identity. Waiting the 24 hours out is the alternative.

## The sync copy's identity

This replaces the first pass's reader account. The proposal chose the sync
copy's own managed identity with `Sites.Selected` over a dedicated user, and I
agree. A user account also opens what is shared with everyone, public group
sites, org-wide links and the directory, and it has a sign-in to steal. The
identity opens nothing until a site is granted to it.

What it costs: it is this server's first application permission, its token
lasts up to a day and can't be revoked, sign-in policies don't apply to it,
and its reach is kept on the sites, where the app can't see it. The proposal's
answers are an audit run with an administrator's own sign-in that lists every
Graph permission and site grant the identity holds, run on every site change,
before go-live and monthly, and a daily tripwire that tries a site set aside
and never granted.

Those are the right shape. They leave one hole and a few things unstated.

**The hole: the tripwire only tests sites.** If someone grants the identity
`Mail.Read` (or `Mail.ReadBasic.All`, `Files.Read.All`, or any other tenant-wide
application permission), the sync copy can read every mailbox in the firm, and
a tripwire that opens one site doesn't notice. The monthly audit would, up to a
month later.

That case shouldn't wait for the audit. The obvious check is to read the app
roles in the `roles` claim of the identity's Graph token and refuse anything
but `Sites.Selected`. It isn't one to build a guarantee on. Microsoft tells
managed identity clients not to rely on the contents of a token issued for
another resource, which can change format or be encrypted without notice
([token inspection](https://learn.microsoft.com/en-us/entra/identity/managed-identities-azure-resources/overview-for-developers#token-inspection)).
A check built on it would either stop sync for good the day the format changes,
or quietly stop seeing over-grants. It can be logged as telemetry. It can't be
the control.

Two supported checks cover the case instead:

- **Widen the tripwire past sites, and run it before every sync cycle.** Beside
  the set-aside site, it tries a set-aside mailbox (one message from
  `/users/{id}/messages`) and a set-aside OneDrive, neither ever granted. Under
  `Sites.Selected` alone, Graph refuses all three. If any one succeeds, the
  identity holds more than it should, whatever the permission is called, and
  the sync copy stops every call and alerts. A cycle that can't run the
  tripwire doesn't run. That bounds the exposure to one cycle, and it asks
  Graph what the identity can do instead of reading a token Microsoft says not
  to read.
- **Alert on the grant itself, from the control plane.** Entra's audit log
  records every app role assignment made to a service principal. Sent to the
  firm's Log Analytics workspace, with an alert rule on the sync identity's
  object id, a new assignment alerts within minutes, usually before the sync
  copy has fetched a token that carries it. The same alert covers the grant
  registration: any app role assignment to it, and any delegated permission
  grant on it beyond `Mail.Read`. Sending Entra's audit log to Log Analytics
  needs an Entra ID P1 or P2 licence. By the operator's decision, a firm
  without it can't turn the index on (below).

The tripwire has a gap of its own: anything scoped to some mailboxes and not
the set-aside one gets past it. There are two ways to scope mail access, and
they live in two different places.

- **An Entra app role restricted by an Exchange application access policy.**
  The app role is still assigned in Entra, so the alert above sees it.
- **Exchange RBAC for Applications.** This one never touches Entra. An Exchange
  administrator registers the identity as a service principal in Exchange
  (`New-ServicePrincipal`) and gives it a management role assignment such as
  `Application Mail.Read`, scoped to a group of mailboxes
  (`New-ManagementRoleAssignment`). Microsoft documents these as independent of
  Entra app role assignments
  ([RBAC for Applications](https://learn.microsoft.com/en-us/exchange/permissions-exo/application-rbac#overview)).
  No Entra audit event fires, the Graph app roles look clean, and a scope that
  leaves out the set-aside mailbox passes the tripwire. Adding a second canary
  mailbox doesn't close it, because the scope can leave that one out too.

So Exchange is a second permission authority, and C4 has to watch it as one,
not as another endpoint to probe:

- **Inventory it.** The audit lists the identity's Exchange service principal,
  if one exists, and every management role assignment on it
  (`Get-ServicePrincipal`, `Get-ManagementRoleAssignment -RoleAssignee`), next
  to the Graph app roles and site grants. The expected answer is none: the sync
  copy needs no Exchange RBAC to read sites, so any assignment is an over-grant,
  whatever its scope.
- **Alert on it.** Exchange records `New-ServicePrincipal` and
  `New-ManagementRoleAssignment` in its admin audit log, which reaches the
  Purview unified audit log. An alert on either cmdlet naming the identity's
  application id or object id, through a Purview alert policy or the Office 365
  connector into the same Log Analytics workspace, covers the Exchange plane the
  way the Entra alert covers Graph. Which route a firm can use depends on its
  licences, and the deployment docs should name both and what each needs.

**Both alerts are an admission gate, not an option.** Without them, the audit
is the only control on a grant the tripwire can't see, and its interval (a
month, as proposed) would be the window in which a scoped grant reads the
mailboxes in its scope unnoticed. The operator has decided a firm can't accept
that window: the index can't be turned on in a tenant that lacks either alert
path. Enabling it has to check, not assume, that both alert rules exist and are
live: the Entra and Exchange rules each on both the site identity and the grant
registration, each proven by a test event that fired, the same way C4 item 4 asks
the tripwire to prove it is still running. A rule that stops firing later is a
failed check, and the sync copy stops until it is back. The deployment docs
name both routes and what each needs, including the Entra ID P1 or P2 licence,
so a firm knows before it starts that it can't enable the index without them.

**The rest of C4:**

1. **Separate from the runtime identity,** and attached only to the sync copy.
   A build check fails if the answering copy's deployment has the identity, or
   any app role assignment on Microsoft Graph. Built: the identity is A15 and
   `scripts/sync-identity-check.js` is the check (threat model rows 16.1 and
   16.2). The build that grants A15 `Sites.Selected` keeps that check passing.
2. **System-assigned, or Managed Identity Operator kept to the trusted set**
   from row 6.2.
3. **The wider tripwire above,** a set-aside site, mailbox and OneDrive, run
   before every sync cycle and failing closed, plus an alert on each
   permission authority: the Entra audit-log alert on any app role assignment
   to the identity or the grant registration, and on any delegated grant on the
   registration beyond `Mail.Read`, and the Exchange alert on any service
   principal registration or management role assignment for either. The
   index can't be enabled, and the sync copy doesn't run, unless both alert
   paths are present and proven live. The token's `roles` claim may be logged,
   never relied on.
4. **The tripwire's site is set aside on purpose,** with an owner who knows
   what it is for, and in a location a site sweep wouldn't grant by accident.
   The tripwire needs a liveness check of its own: a tripwire that has stopped
   running looks the same as one that passes.
5. **The audit covers every permission authority:** app role assignments on
   Graph, every site permission granted to the identity, its Exchange service
   principal and management role assignments, which should be none, and the
   grant registration's permissions, which should be delegated `Mail.Read` and
   nothing else. An overdue audit alerts, as the
   proposal says, and so does a removed site whose grant is still on the
   identity.
6. **Every site read is audited by site,** under C9.
7. **The deployment docs say who may run code in the sync copy**, which is the
   row 6.2 set and nobody narrower.

The proposal already holds the build until a test on a real site shows that
file content, the change feed and labels all work under `Sites.Selected`. That
gate should stay. If any of the three fails, the choice goes back to the
operator, and the fallback is not the reader account this review rejected.

## What each published guarantee would have to say (C11)

These would ship in the same pull request as the feature, and describe only a
deployment where it is on. With it off, every current sentence stays true and
nothing here changes.

**[README](../README.md), the authentication model.** Today: every token is
delegated, there are no application permissions anywhere in the registration,
and a request with no valid session gets no Graph access. With the index on,
the second claim stops being true and the third needs a qualifier. It would
need to say something like:

> When the retrieval index is enabled, a second copy of this server, which
> answers nobody, fills it. For a person who opts in, it reads their mail
> through a separate app registration that holds delegated `Mail.Read` and
> nothing else, for as long as they chose. It never holds anyone's sign-in
> session. For
> shared sites an administrator picks, it reads them with its own managed
> identity, which holds Graph's `Sites.Selected` permission and read access to
> those sites only. That is the one application permission, it is never
> available to the copy that answers people, and what it reaches is confirmed
> by an audit run with an administrator's sign-in.

**[What an agent can never do](what-an-agent-can-never-do.md), item 1.** "The
app registration has no application permissions and there is no service
account." With the index on, neither the app registration nor the separate
grant registration has any and there is still no service account, but there is
an application permission, on a different identity. The item has to say so rather than stay true on a
technicality. A new item belongs in the short list:

> Read anyone's mail through the index who hasn't opted in, or read mail after
> they opt out, sign out everywhere, leave, or reach the end of the lifetime
> they chose. A grant is read-only and can be used only by the copy that fills
> the index.

Its gaps section gains three lines: Conditional Access doesn't see a grant's
use (the same gap keys already have), it doesn't apply to the site identity at
all, and a stolen site token can't be revoked, only waited out for up to 24
hours or cut off at the sites.

**[Agent API keys](agent-api-keys.md).** "No service account, no app-only
Graph scope" still holds for keys. It should say that grants are not keys: they
carry no bearer, can't be minted by an agent, and are used only by the sync
copy.

**The control mapping.** Automatic logoff gains the grant's lifetime, and
records that "always" has none. Person or entity authentication gains the site
identity. Access control gains the audit.

**"The server stores no mail or file content."** Still true of this server.
Not true of a deployment that runs the index, whose vectors count as content.
The threat model and the compliance page should both say that the claim is
about this server, and that a firm running the index has to answer the
question for the whole system.

## Changes needed first

| # | Change | Severity | Why |
|---|---|---|---|
| C3 | Enforce each grant's chosen lifetime in this server, anchored on its creation time and checked before every refresh. State what "the person's own live session" means, and whether the 30-day sign-in cap applies. | Medium | The operator has set the lifetimes and the renewal rule. The proposal still doesn't say which check ends a grant, and two readings give different answers. |
| C4 | The sync copy's identity: separate from the runtime identity and attached only to the sync copy, checked by a build test; system-assigned, or Managed Identity Operator kept to the row 6.2 set; a tripwire that tries a set-aside site, mailbox and OneDrive before every sync cycle and stops sync if any opens, with an owner and a liveness check; an alert on each permission authority, Entra app role assignments and delegated grants and Exchange RBAC for Applications assignments, on both the identity and the grant registration; no enablement, and no sync, unless both alert paths are present and proven live; an audit covering app roles, site grants, Exchange role assignments and the grant registration's permissions; deployment docs naming who may run code in the sync copy. Token contents are telemetry, not a control. | High | The daily site tripwire misses a tenant-wide mail permission, which would read every mailbox for up to a month before the audit saw it, and an Exchange RBAC grant scoped past the canary mailbox gets past any tripwire and any Entra alert. The rest decides who holds the identity. |
| C7 | Keep a stop record in this server, written before a stop goes to the index, append-only, with pending stops counted as stops. The sync copy checks it before every read and refuses any target not active there. Count the 14-day no-sync stop here. After a restore on either side, a stop in either record holds. Read nothing when the record can't be read. | Medium | The index's own check runs after it has the text, and this review treats the index as something that can be compromised. Without this, an opt-out holds only as long as the index honours it. |
| C6 | Bound every read by the grant or the site, not by what the index sent: the window, the excluded folders (Junk, Deleted Items, Drafts), the grant's own mailbox and the chosen sites, on the change feed, the batch read and the batch check. | Medium | The index chooses what is read next, and the proposal treats it as something that can be compromised. |
| C8 | A suspend switch and an end-all switch, in the admin console and the incident response steps, including removing the identity's site grants. Turning the feature off ends every grant and stops the sync copy. | Medium | A site token can't be revoked, so containment has to happen on this side and at the sites. |
| C9 | Fail sync reads closed on audit, cap reads per grant and per site per day, alert on reads without matching index writes, and show each person their count. | Medium | An unattended copy reading everyone's mail needs a record that can't silently stop, and one half of it has to be outside the copy. |
| C10 | With the feature off: no grants, the image refuses to start as a sync copy, no Graph app role on any identity, and a `tools/list` identical to today's, each proven by a test. | Medium | Off by default has to be a tested property. |
| C11 | Ship the guarantee changes above in the same pull request as the feature. | Low | A published claim that stops being true is a finding of its own. |
| C12 | As decided by the operator for the first release: the sync copy holds no person's session, and neither the session store's access nor its key, proven by a build check. Grants come from a separate app registration consented for delegated `Mail.Read` only, kept in a grant store of their own under their own key, and no mailbox is indexed until that is built. Logout deletes the person's grants there too. The published docs say that code running in the sync copy can read every opted-in person's mail in full, past the window and deny lists, and the chosen sites, and can't send, write or delete. | Medium | As proposed, its compromise would have been a compromise of this server plus the sites: read, send, write and delete as every signed-in person. The narrowing takes that to read-only mail of those who opted in, and it holds only while the build check and C4's watch on the grant registration hold. |

C4's first item is built (rows 16.1 and 16.2). C3, C4's third item and its
enablement gate, C6, C7, C10 and C12 are this server's to build. C4's Entra and
Exchange halves, both alerts included, and C8's site step are deployment rules. C9 is shared with the index, and so is the restore step in
C7.

## Decisions for the operator

- **"Always" as a lifetime.** Already decided, with the review's objection on
  the record. What remains: a person who picks "always" keeps their mail
  readable by the sync copy, through their own refreshing token, until they
  opt out, sign out everywhere or leave. Nothing ends it on a schedule.
- **The site identity's residual.** Accepted by the operator, 2026-12-18.
  With C4 in place, a token taken from the identity reads the chosen sites for
  up to 24 hours from anywhere, and Conditional Access doesn't apply. The
  reach is the sites the firm chose, read-only, and no mailbox. The reader
  account it replaced was worse on every count. The acceptance rests on C4
  being built as written: the tripwire before each sync run and the alerts on
  the identity's permissions. The published guarantee about application
  permissions has to state the 24 hours (C11).
- **The detection window without the alerts.** Decided by the operator,
  2026-12-17: a firm that hasn't set up both the Entra and the Exchange alerts
  can't turn the index on. There is no monthly or weekly residual to accept,
  because the tripwire-and-audit-only deployment the review described isn't
  allowed. C4 carries it as an enablement gate that checks the alert rules are
  live, not one that trusts the deployment docs were followed.
- **C12.** Decided by the operator, 2026-12-17: narrowed for the first
  release. The sync copy that reads shared sites holds no person's session and
  can't read the session store. Before any mailbox is indexed, grants go
  through a separate app registration with delegated `Mail.Read` only. The
  review had recommended accepting the full-session design for a first build;
  that recommendation is withdrawn. What remains is the narrowed reach under
  [What a stolen sync copy gets](#what-a-stolen-sync-copy-gets): every
  opted-in person's mail, read-only and in full, plus the chosen sites. It
  rests on the build check that keeps the session key and table out of the
  sync copy, C4's watch on the grant registration, and the row 6.2 rule on who
  may run code there.

The result stays changes needed first. C3 to C12 are built under their own
tickets, except one part of C7: the sync copy checks the stop record before
every mailbox read, but a site's reads don't check its holds, so a clear
covering a site doesn't stop them while it waits for the index (tracked
separately). A stop still ends them, since it removes the site's chosen row.

## Threat model

The [threat model](threat-model.md) describes the code on `main`. What this
review covers is built and in its tables: the sync copy's shell (A15, section
16), the mail grants (section 18), the console and its switches (section 19),
the sync loop (section 20) and the chosen sites (section 21). The model still
lists this review under proposals for the part that isn't decided: the rows in
6.2 naming who may run code as the sync copy and which identity holds the Graph
app role or any Exchange RBAC for Applications assignment.
