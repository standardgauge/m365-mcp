# Chosen sites

A retrieval index can hold shared SharePoint sites as well as people's mail.
For a site there is nobody to opt in, so the [sync-only copy](sync-copy.md)
reads the sites an administrator picks with a managed identity of its own. The
identity holds Graph's `Sites.Selected` permission and the read role on each
picked site, granted one site at a time. `Sites.Selected` opens nothing until a
site is granted to it.

It is off by default. With `MCP_SITE_INDEX_ENABLED` unset, nothing here runs:
the sync copy reads no site, the routes and the tool list are the same, and the
templates deploy the same resources.

Sites are picked in the [search index console](index-console.md), the one place
the chosen list is kept. The console writes a site's row in `IndexChosenSites`
once the index has recorded it, and deletes it when the site is cleared and
stopped, on its own or with the whole firm. The sync copy only reads those rows,
through the console's own reader, so a site the console shows is the site read,
and a site it stops is not read again from the next operation.

A clear and rebuild does not take the site off the chosen list: the row stays,
and the site doesn't need picking again. Only a clear and stop deletes the row
(`stopHere` in `src/services/indexConsole/requests.ts`).

This is the one application permission in a deployment, so the rest of this
page is mostly about keeping it narrow and noticing if it isn't.

## What it reaches

- **The picked sites, read-only.** Files, their list items' library columns
  named for tags, the change feed and labels. Not any
  other site, not mail, not OneDrive, not the directory, not search. The sync
  copy's Graph client builds no request outside the picked site's own drives
  and sends nothing but reads. The one POST it allows is Graph's
  `extractSensitivityLabels` action on a file, which reads labels and changes
  nothing.
- **Everything in a picked site,** including folders most people there can't
  open. Those files are never returned to anyone who can't open them, because
  every result is read again live as the person asking, but their contents are
  stored in the index as vectors. The administrator is shown this when picking
  a site and has to confirm it. Deny a folder on the global deny list, or leave
  the site out, to keep it out of the index.
- **The same rules as every other read.** The allow-list (a site must be on it,
  and an empty allow-list lets the index read nothing), the global deny list,
  and the blocked labels. The identity is nobody, so no person's own list
  applies to it: the administrator's lists decide what the index holds.

What it doesn't change: the app people and agents use is still delegated only,
and never carries this identity ([sync-only copy](sync-copy.md), "What keeps
the two apart").

### What remains

- **A stolen token works for up to 24 hours.** A managed identity's token can't
  be revoked, and Conditional Access doesn't apply to managed identities. A
  token taken from the sync copy reads the picked sites from anywhere until it
  expires, unless the sites' grants are removed first
  ([incident response](incident-response.md#chosen-sites)).
- **Code running in the sync copy** reads every picked site in full, past the
  deny list and blocked labels, which are this server's rules and not Graph's.
  It can't write and can't reach a site that wasn't granted. Who may run code
  there, or roll it to another image, is the same set that already controls
  the answering app (threat model, row 6.2), and nobody narrower.
- **The grants live on the sites,** where the server can't see them. The audit
  below is what confirms them.

## Before you turn it on

Do these in order. Each one is checked, and sync won't start until they all
pass.

### 1. The sync copy

Deploy it ([sync-only copy](sync-copy.md)) with `MCP_INDEX_GRANT_KEY` set,
since the change feed keeps its cursors under that key. Note the identity's
client id and object id:

```bash
az identity show --resource-group <rg> --name <appName>-sync --query '{clientId:clientId, principalId:principalId}'
```

### 2. Label support

SharePoint and OneDrive label support is a tenant setting, and it can be off.
When it is off, Graph answers the label call with success and an empty list,
exactly as for a file with no label, so a blocked label would silently block
nothing. Turn it on before any shared site is indexed, in the Purview portal
or with SharePoint Online PowerShell:

```powershell
Set-SPOTenant -EnableAIPIntegration $true
```

PDF label support is a separate setting:

```powershell
Set-SPOTenant -EnableSensitivityLabelforPDF $true
```

Then prove it. Pick a label, and once it has been published for a day, store a
Word file and a PDF carrying it in one of the sites you'll pick. A label can
answer empty for hours after it is published, and a file stored before then
keeps answering empty, so files stored earlier don't count. Set:

| Setting | Value |
|---|---|
| `MCP_SITE_LABEL_PROOF_SITE_ID` | The site holding both files. It must be picked and granted. |
| `MCP_SITE_LABEL_PROOF_DRIVE_ID` | The drive holding both files |
| `MCP_SITE_LABEL_PROOF_WORD_ITEM_ID` | The Word file (`.docx`) |
| `MCP_SITE_LABEL_PROOF_PDF_ITEM_ID` | The PDF |
| `MCP_SITE_LABEL_PROOF_LABEL_ID` | The label's id |
| `MCP_SITE_LABEL_PROOF_PUBLISHED_AT` | When the label was published, ISO 8601 |

While any label is blocked, every sync cycle reads the label back from both
files first. If Graph answers empty for either, or returns a different label,
or either file was stored less than a day after the label was published, no
shared site is read. With no label blocked there is nothing to prove.

The proof reads the proof site, so it is audited like any other read of a
picked site: an `index.label_proof` row naming the site is written before its
drives are listed, and an `index.label_proof_read` row naming the site, drive
and file before each file is read. If a row can't be written, the cycle stops
before that read.

The proof shows the label call is switched on. It doesn't replace reading the
label inside each file: the batch read still refuses a file on either
([index batch](index-batch.md)).

### 3. The set-aside site, mailbox and OneDrive

Pick a site, a mailbox and a OneDrive that are never granted to the identity,
and give each an owner who knows what it is for. Put the site somewhere a site
sweep wouldn't grant by accident. Set their ids:

| Setting | Value |
|---|---|
| `MCP_SITE_TRIPWIRE_SITE_ID` | The set-aside site's Graph id |
| `MCP_SITE_TRIPWIRE_MAILBOX_USER_ID` | The object id of the user whose mailbox is set aside |
| `MCP_SITE_TRIPWIRE_ONEDRIVE_USER_ID` | The object id of the user whose OneDrive is set aside |

Before every sync cycle the sync copy tries all three. Under `Sites.Selected`
alone Graph refuses each with 403. See [the tripwire](#the-tripwire).

### 4. The permission alerts

A grant the tripwire can't see, such as one more site, or mail access scoped
to leave the set-aside mailbox out, has to be caught where it is made. There
are two places that can make one, and each needs an alert rule in the firm's
Log Analytics workspace, as a scheduled query rule:

- **Entra.** Send Entra's audit log to the workspace (this needs Entra ID P1
  or P2). Alert on any app role assignment to the site identity or to the
  [grant registration](index-grants.md), and on any delegated grant on the
  grant registration beyond `Mail.Read`. For example:

  ```kusto
  AuditLogs
  | where OperationName in ("Add app role assignment to service principal", "Add delegated permission grant", "Add app role assignment grant to user")
  | where tostring(TargetResources) has "<identity object id>" or tostring(TargetResources) has "<grant registration client id>"
  ```

- **Exchange.** RBAC for Applications grants mail access without touching
  Entra, so no Entra event fires. Connect the Office 365 data connector to the
  same workspace and alert on `New-ServicePrincipal` and
  `New-ManagementRoleAssignment` naming either app:

  ```kusto
  OfficeActivity
  | where RecordType == "ExchangeAdmin" and Operation in ("New-ServicePrincipal", "New-ManagementRoleAssignment")
  | where tostring(Parameters) has "<identity object id>" or tostring(Parameters) has "<grant registration client id>"
  ```

  A Purview alert policy can watch the same cmdlets, but the sync copy can't
  read one, so it can't check it is live. Use the Log Analytics route here.

Give the sync identity **Monitoring Reader** on the resource group that holds
the two rules, and nothing else there. Set:

| Setting | Value |
|---|---|
| `MCP_SYNC_IDENTITY_PRINCIPAL_ID` | The identity's object id |
| `MCP_SITE_ALERT_RULE_ENTRA` | The Entra rule's resource id |
| `MCP_SITE_ALERT_RULE_EXCHANGE` | The Exchange rule's resource id |

The two settings must name two different rules; one rule named in both is a
misconfiguration and sync doesn't start. Before every sync cycle the sync copy
reads both rules through Azure Resource Manager and checks that each exists,
is enabled, watches its own log, names the identity's object id (and the grant
registration's client id, when `MCP_INDEX_GRANT_CLIENT_ID` is set) in its
query, and has fired in the last 30 days. Watching its own log means every
query in the rule starts from that log's table, `AuditLogs` for the Entra rule
and `OfficeActivity` for the Exchange rule, after any leading `//` comments,
and never mentions the other one. A query that opens with `let`, `union` or
anything else fails, so write it as in the examples above. Sync doesn't start
until both have been seen to fire, so fire each on a test event: the script's
`assign-role` command for the Entra rule, and the PowerShell step in
[the script's page](site-identity-script.md#the-alert-test-events) for the
Exchange rule. Run them again with each monthly audit. A rule that stops
firing, is turned off, or loses an id fails the check, and sync stops until it
is back. These names are read as written; nothing in the identity's token is.

### 5. Give the identity Sites.Selected

With your own sign-in ([the script](site-identity-script.md)):

```bash
node scripts/site-identity.js assign-role --identity <identity client id>
```

### 6. Pick the sites, then grant them

Pick each site in the [search index console](index-console.md), which needs
`MCP_INDEX_GRANTS_ENABLED=true` on the answering app: a site from the
allow-list and how long the reading lasts (14, 30, 90, 180 or 365 days, or
always). The console shows what picking a site means and won't send the pick
until you confirm it. Picking grants nothing. Save the console's administrator
view (`GET /api/manage/index/admin`) as `chosen.json`, grant each picked site
with the script, then run the audit:

```bash
node scripts/site-identity.js grant --identity <identity client id> --site <site id> --chosen chosen.json
node scripts/site-identity.js audit --identity <identity client id> --chosen chosen.json --exchange exchange.json --grant-registration <grant registration client id>
```

Run the audit whenever a site is added or removed, before go-live, and every
month. Any difference is a failure.

### 7. Turn it on in the sync copy

Set the settings above on the sync app, and `MCP_SITE_INDEX_ENABLED=true`:

```bash
az containerapp update -n <appName>-sync -g <rg> --set-env-vars MCP_SITE_INDEX_ENABLED=true MCP_SYNC_IDENTITY_PRINCIPAL_ID=<object id> ...
```

The template already sets `SYNC_IDENTITY_CLIENT_ID`. Deploys update the image
and keep these settings.

## Each sync cycle

The sync loop starts a cycle, which checks in this order, and reads nothing
from any site unless every check passes:

1. Chosen sites are on, this is the sync copy, and it holds neither session
   store key.
2. Every setting above is present and well formed.
3. An administrator hasn't suspended the sync copy
   ([Suspend](index-console.md#suspend-and-end-all)), and its newest switch
   row can be read.
4. The tripwire has never opened anything.
5. Both permission alert rules are live.
6. The tripwire passes now.
7. While any label is blocked, label support is proved.

A cycle lasts an hour. After that it refuses every read and the loop starts a
new one, so the tripwire runs at least hourly while sync runs. The loop shares
one cycle between its workers and starts a new one before a work the current
one wouldn't outlast; a cycle that couldn't start isn't tried again for five
minutes, except one refused as suspended, which is tried at the next work ([the sync loop](index-sync.md#a-chosen-sites-work)). A site is opened
for a work only under the opt-in number on its chosen row, the one the index
named, and every operation of the work checks the row still carries it, so a
renewal part way through refuses the stale work's next read.

Within a cycle the loop opens one picked site at a time. While the sync copy
is suspended, or its newest switch row can't be read, no site is opened and
every operation on an open one is refused as `suspended`, with nothing read;
the site stays picked, and reads resume after Resume. No clear covering the
site, or the whole firm, may be waiting for the index: the console holds the
target in the stop record before it asks for a clear and releases the hold once
the index has recorded it ([the clear path](index-console.md)), and until then
the site is refused as `held`. A rebuild keeps the site picked, so the hold is
what stops its reads meanwhile. A hold row this build can't read covers every
site, and holds that can't be read at all refuse the site. The site must also
still be picked, within its lifetime, on the allow-list, and granted, and the
drives it reads must be the site's own. An audit row naming the site is written before
its drives are listed, and the site isn't opened if it can't be. The drive
list is read in full: every page Graph returns is followed, and a list that
can't be proved complete (a page with no list, a drive with no id, a next link
that is null, isn't Graph v1.0, leaves the list or repeats a page, more than 50
pages) refuses the site,
because the pick said everything in it would be indexed. Before every change feed page, batch read and
batch check, the cycle, the tripwire record, the switch, the holds and the chosen list are
checked again, and an audit row naming the site and drive is written. If the row can't
be written, the read is refused. A cycle that started with no label blocked
proved nothing about label support, so it also reads the blocked-label policy
again before opening a site and before every operation; once a label is
blocked, it refuses every read until a new cycle proves label support. The
operation itself reads the policy through that same check, before its first
Graph call, and judges labels by what that read returned, so a label blocked
between the check and the operation refuses the operation too.

## The tripwire

If Graph opens the set-aside site, mailbox or OneDrive, the identity holds more
than `Sites.Selected` on the picked sites, whatever the extra permission is
called. The sync copy then:

- stops every chosen-site read in the process at once, including reads in a
  cycle already running;
- writes the trip to the `IndexSiteTripwire` table, so a restart doesn't forget
  it;
- logs `[siteIndex] ALERT site identity tripwire opened: <what>`, and writes an
  audit row.

Point an alert at that log line.

Anything other than 403 for a set-aside item doesn't pass either. A 404 means
the item is gone and the tripwire tests nothing; a throttle, a 5xx or a network
failure means it didn't run. The cycle doesn't run, and the sync copy logs
`[siteIndex] ALERT site identity tripwire could not run`. This isn't a trip:
the next cycle tries again.

**Liveness.** Each pass logs `[siteIndex] site identity tripwire passed`. A
tripwire that has stopped running looks the same as one that passes, so alert
on that line's absence for more than a day while sync should be running. Since
no cycle runs without a pass, a dead tripwire also stops sync, which the
index's own freshness checks see.

### When the tripwire trips

1. Find what was granted. Run the audit, and read the Entra and Exchange audit
   logs for the identity.
2. Remove it. If you can't tell what it is, remove every site grant
   (`remove-all`) and the identity's app roles.
3. Treat anything the identity could reach as read. A token taken from it lasts
   up to 24 hours.
4. Clear the trip only once the audit passes. It is one row in the
   `IndexSiteTripwire` table, partition key the tenant id, row key `state`:

   ```bash
   az storage entity delete --account-name <storage> --table-name IndexSiteTripwire --partition-key <tenant id> --row-key state --auth-mode login
   ```

   Then restart the sync copy, which also holds the trip in memory.

## Turning it off

Set `MCP_SITE_INDEX_ENABLED` to anything but `true` on the sync app and every
chosen-site read stops at its next operation. That removes no site grant and
doesn't touch the index. Remove the grants with `remove-all` and take
`Sites.Selected` off the identity, or delete the identity, to end its reach at
Graph.

## Where things are

| What | Where |
|---|---|
| The chosen list | `IndexChosenSites` table, written and cleared by the [search index console](index-console.md) only; the sync copy reads it |
| The tripwire record | `IndexSiteTripwire` table |
| The code | `src/services/siteIndex/` |
| The admin script | `scripts/site-identity.js`, [its page](site-identity-script.md) |
| Tests | `src/__tests__/siteIndex.test.ts`, `siteIndexNoSurface.test.ts`, `siteIdentityScript.test.ts` |
| Threat model | [section 21](threat-model.md#21-chosen-sites) |

Nothing here has run against a live tenant yet. The calls to Graph and Azure
Resource Manager are the documented ones, and the tests run them against
fakes. Prove the tripwire, the alert check and the label proof on a real
deployment before relying on them.
