# Threat review: index grants

Status: review of a proposal. Nothing here is built. December 2026.

**Result: not a pass.** The current design is much smaller than the one this
review first looked at. This server now makes every call: nothing outside it
uses a grant, and no workload authenticates to it with an Entra token. That
removes the largest risks the first pass found. What is left is the second copy
of this server that fills the index. It acts for people who aren't present, and
for shared sites it holds this server's first application permission.
[Changes needed first](#changes-needed-first) lists eight changes. One of them
is High: the sync copy's checks on its own identity miss an application
permission that would read every mailbox.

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
  console page and picks a lifetime. The server records a grant: a narrowed
  session like an agent key's, limited to mail, read-only, and to the sync
  operations (a change feed, a batch read that returns clean text in chunks, a
  batch policy check that returns allowed or removed, and a read of the firm's
  tag list). No bearer is issued and no inbound request can use it. Only the
  sync copy's own loop can.
- **A shared site, through the sync copy's own managed identity.** An
  administrator picks sites from the allow-list. The sync copy reads them with
  Graph's `Sites.Selected` application permission, granted the read role on
  each chosen site. There is no user account and no password.

Every opt-in, stop and clear is an entry in a write-once control record that
only the index can add to, and the index checks each target's state against
that record on every search and every write.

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
identity, and a dedicated Entra user read the shared sites. Four of its eleven
changes no longer apply, and one is replaced:

| First-pass change | Now |
|---|---|
| C1, pin the worker's identity on inbound calls | Gone. Nothing calls this server with a grant, so there is no inbound Entra token to check. The index pins this server's two identities on its side instead. |
| C2, keep the grant routes off the public ingress | Gone. There are no grant routes. |
| C4, confine the dedicated reader account | Replaced by the new [C4](#the-sync-copys-identity). There is no reader account. |
| C5, keep the worker's job and exec rights to the trusted set | Folded into C4. The sync copy is part of this server, so the existing operator rule (row 6.2) covers it, as long as nobody narrows it. |
| C7, refuse grant use when stops can't be read | Gone as written. The index checks each target against the control record on every write and hands out no work for a stopped target, so a grant this server still holds can't move data the index has stopped. |

C3, C6 and C8 to C11 still hold, and are restated below against the current
design.

## What it can reach

| | Mail grant | Site access |
|---|---|---|
| Identity Graph sees | The person, delegated | The sync copy's managed identity, app-only |
| Graph permissions on the token | The full consented set: mail read and write, files and sites read and write, and the rest in [Entra setup](entra-setup.md) | `Sites.Selected`, with the read role on each chosen site, and nothing else if C4 holds |
| What the server lets it do | Read the person's mail through the sync operations | Read the chosen sites through the sync operations |
| Policy applied before anything is sent to the index | Global and personal deny lists, blocked labels, the allow-list | Global deny list, blocked labels, the allow-list |
| Write, send, delete | No | No |
| Other people's mail | No | No, if C4 holds |

**The mail grant's limits are this server's, not Graph's.** The refresh token
behind a grant is the same one the person's own sessions use, with every
delegated scope the registration carries. That is already true of agent keys
(row 3.8 of the [threat model](threat-model.md)) and it is acceptable for the
same reason: Graph still bounds the token to what the person can reach. But a
bug in the grant's narrowing widens the sync copy's reach to the person's full
delegated access.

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
what the index asked for. That is C6.

## Who can use it

Nobody outside this server. A grant has no bearer, no route and no tool, and
the site identity is attached only to the sync copy. That is a large
improvement on the first pass, and it moves the whole question to one place:
**who can run code as the sync copy.**

The sync copy holds three things at once:

1. The ability to use every opted-in person's grant, through the same session
   store and keys the answering copy uses.
2. Unless something stops it, the ability to decrypt every other session in
   that store too, since it is the same image with the same keys. A grant is a
   session row, and the store doesn't separate them.
3. The site identity, which the answering copy doesn't have.

So whoever can exec into the sync copy, roll it to an image of their own, or
change its command holds everything the answering copy holds, plus the chosen
sites. Row 6.2 already says that Contributor on the resource group controls the
runtime and is kept to people trusted with every user's Graph access. The sync
copy needs the same rule, written down, and no narrower "can restart the sync
copy" role handed out for convenience.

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
| The person opts out | A stop in the control record, written by the index; this server ends the grant when the index reports it | At once for searching and writing, since the index refuses the target in the same transaction; the grant row goes when this server hears back |
| An administrator or the webhook stops it | The same | The same |
| The person signs out everywhere | Logout deletes all of the person's session rows, grants included | 30 seconds, as row 3.3 gives a deleted session |
| Entra revokes the person's sessions, resets their password, or disables the account | The next refresh fails | Up to the cached access token's remaining life, about an hour |
| The person leaves the firm | The same, once the account is disabled | The same |
| No successful sync for 14 days | The index stops and purges the partition | 14 days |
| The chosen lifetime runs out | Sync stops, the entries expire under the 24-hour rule | At expiry, then 24 hours |
| A site is removed | A stop in the control record | At once in the index. The site's grant on the identity stays until someone removes it, and the next audit says so. |
| The feature is turned off | Not stated | Not stated |

**The lifetime (C3).** The operator has decided it: the person picks 14, 30,
90, 180 or 365 days, or always, starting on 90. Only the person, signed in to
the console, can renew, and syncing never extends it. That settles what the
first pass asked for, with one exception the operator chose knowingly.

"Always" has no end except opting out, signing out everywhere, leaving, or 14
days without a sync. Entra's refresh tokens slide: each use extends them. A
sync copy refreshing every hour keeps the person's delegated access alive for
as long as the account exists, whether or not the person uses anything again.
Their access to their own mail is the reach, and nothing ends it on a
schedule. That is the residual, and it is recorded under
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
identity's site grants, or deleting the identity.

## What a stolen sync copy gets

Take the realistic cases: a compromised package in the image, code run in the
sync copy through a replaced command or image, or a token read from its
identity endpoint.

**Code running in the sync copy gets** everything code running in the
answering copy would: every stored session, so every signed-in person's
delegated access. On top of that it gets the chosen sites through the site
identity, and any site granted to it by mistake since the last audit. The
sync copy has outbound access to Graph by design, so exfiltration has
somewhere to go.

**A token read from the identity endpoint gets** the chosen sites, read-only,
for up to 24 hours, from anywhere. Managed identity tokens can't be revoked,
and Conditional Access for workload identities doesn't cover managed
identities. It gets no mail, no grant, and no session.

**It doesn't get** any tool, so no send, write or delete; anything on a deny
list or carrying a blocked label through the sync operations; or any other
firm's tenant.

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

**How it ends.** For code in the sync copy: the suspend switch, then a new
image and, if any session could have been read, the same response as a
compromise of this server today. For a stolen token: remove the identity's site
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

That case doesn't need to wait for the audit, because tenant-wide application
permissions, unlike site grants, are in the token. A managed identity token for
Graph carries its app roles in the `roles` claim. The sync copy should read
that claim on every token it gets and refuse to make any call unless it is
exactly `Sites.Selected`, then alert. Granting the identity one more
application permission then stops site sync within a token's lifetime rather
than within a month, and it costs nothing. The tripwire still covers the case
the claim can't show: `Sites.Selected` itself widened to a site nobody picked,
or `Sites.Read.All` held some other way.

**The rest of C4:**

1. **Separate from the runtime identity,** and attached only to the sync copy.
   A build check fails if the answering copy's deployment has the identity, or
   any app role assignment on Microsoft Graph.
2. **System-assigned, or Managed Identity Operator kept to the trusted set**
   from row 6.2.
3. **The `roles` check above,** on every token, failing closed.
4. **The tripwire's site is set aside on purpose,** with an owner who knows
   what it is for, and in a location a site sweep wouldn't grant by accident.
   The tripwire needs a liveness check of its own: a tripwire that has stopped
   running looks the same as one that passes.
5. **The audit covers both halves:** app role assignments on Graph and every
   site permission granted to the identity. An overdue audit alerts, as the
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
> answers nobody, fills it. For a person who opts in, it reads their mail,
> read-only, with their own delegated access, for as long as they chose. For
> shared sites an administrator picks, it reads them with its own managed
> identity, which holds Graph's `Sites.Selected` permission and read access to
> those sites only. That is the one application permission, it is never
> available to the copy that answers people, and what it reaches is confirmed
> by an audit run with an administrator's sign-in.

**[What an agent can never do](what-an-agent-can-never-do.md), item 1.** "The
app registration has no application permissions and there is no service
account." With the index on, the app registration still has none and there is
still no service account, but there is an application permission, on a
different identity. The item has to say so rather than stay true on a
technicality. A new item belongs in the short list:

> Read anyone's mail through the index who hasn't opted in, or read mail after
> they opt out, sign out everywhere, leave, or reach the end of the lifetime
> they chose. A grant is read-only and can be used only by the copy that fills
> the index.

Its gaps section gains three lines: Conditional Access doesn't see a grant's
use (the same gap keys already have), it doesn't apply to the site identity at
all, and a stolen site token can't be revoked, only waited out or cut off at
the sites.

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
| C4 | The sync copy's identity: separate from the runtime identity and attached only to the sync copy, checked by a build test; system-assigned, or Managed Identity Operator kept to the row 6.2 set; refuse every call unless the token's `roles` is exactly `Sites.Selected`; a tripwire with an owner and a liveness check; an audit covering app roles and site grants; deployment docs naming who may run code in the sync copy. | High | The daily tripwire misses a tenant-wide mail permission, which would read every mailbox for up to a month before the audit saw it. The rest decides who holds the identity. |
| C6 | Bound every read by the grant or the site, not by what the index sent: the window, the excluded folders (Junk, Deleted Items, Drafts), the grant's own mailbox and the chosen sites, on the change feed, the batch read and the batch check. | Medium | The index chooses what is read next, and the proposal treats it as something that can be compromised. |
| C8 | A suspend switch and an end-all switch, in the admin console and the incident response steps, including removing the identity's site grants. Turning the feature off ends every grant and stops the sync copy. | Medium | A site token can't be revoked, so containment has to happen on this side and at the sites. |
| C9 | Fail sync reads closed on audit, cap reads per grant and per site per day, alert on reads without matching index writes, and show each person their count. | Medium | An unattended copy reading everyone's mail needs a record that can't silently stop, and one half of it has to be outside the copy. |
| C10 | With the feature off: no grants, the image refuses to start as a sync copy, no Graph app role on any identity, and a `tools/list` identical to today's, each proven by a test. | Medium | Off by default has to be a tested property. |
| C11 | Ship the guarantee changes above in the same pull request as the feature. | Low | A published claim that stops being true is a finding of its own. |
| C12 | Write down that the sync copy holds every stored session, not only grants, and either accept it or split the grant rows from the session store so the sync copy can't decrypt other sessions. | Low | Its compromise is a compromise of this server plus the sites. The proposal describes it as a copy that only fills the index. |

C3, C4's first and third items, C6 and C10 are this server's to build. C4's
Entra half and C8's site step are deployment rules. C9 is shared with the
index.

## Decisions for the operator

- **"Always" as a lifetime.** Already decided, with the review's objection on
  the record. What remains: a person who picks "always" keeps their mail
  readable by the sync copy, through their own refreshing token, until they
  opt out, sign out everywhere or leave. Nothing ends it on a schedule.
- **The site identity's residual.** With C4 in place, a token taken from the
  identity reads the chosen sites for up to 24 hours from anywhere, and
  Conditional Access doesn't apply. I'd accept it. The reader account it
  replaced was worse on every count.
- **C12.** Accepting that the sync copy is as trusted as this server is the
  simple answer and matches row 6.2. Splitting the store is real work. I'd
  accept it and say so in the docs.

## Threat model

The [threat model](threat-model.md) describes the code on `main`, and none of
this is built, so its tables don't change yet. It lists this review under
proposals, with the assets, boundary and rows a build would add.
