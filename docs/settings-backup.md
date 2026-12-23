# Settings backup and point-in-time restore

Policy and per-person settings live in Azure Table Storage, which has no backup
and no point-in-time restore. A deleted deny list, an emptied site allow-list or
a mistyped outbound policy could only be put back from memory. The data is
small, so the server keeps a complete copy of it every time it changes, and an
administrator can put any copy back.

It is on by default: `infra/main.bicep` and `infra/container-app.bicep` create
the snapshot account and point the app at it. An install that predates it
needs the steps under [Turning it on for an existing
install](#turning-it-on-for-an-existing-install), because deployments update
the image and never apply Bicep.

## What a snapshot holds

One JSON document with every row of these tables:

| Table | Settings |
|---|---|
| `GlobalDenyList` | The administrator's deny entries, every type, including blocked sensitivity labels |
| `UserDenyList` | Each user's own deny entries, and each agent key's narrowing entries (`key:<keyId>`) |
| `serviceSettings` | Enabled services, read-only services, the SharePoint site allow-list, the tenant agent key policy, and anything added to the table later |
| `UserServiceOverrides` | Per-user disabled services |
| `UserMailConfig` | Per-user mail settings (`disable_mail_indexing`) |
| `UserEmailSettings` | Each user's own draft/send preference |
| `EmailOutputModePolicy` | Enforced draft mode, tenant-wide and per user |
| `OutboundPolicy` | The outbound policy, tenant-wide and per user |

Plus a `schemaVersion`, the time capture started (`takenAt`), why it was taken,
the tenant id, and a `sha256` checksum over all of it. A restore refuses a
document whose checksum does not match, whose schema version this build does
not know, or whose table list differs from the one above.

Left out on purpose: `mcpSessions`, `mcpMsalCache`, `mcpInstallNonces`,
`agentKeys` and `auditLog`. Those are credentials and history, not settings.
Restoring any of them could bring back a signed-out session or a revoked agent
key, so no snapshot contains them and no restore touches them.

What a snapshot exposes is in the [threat model](threat-model.md#6-table-storage),
row 6.6: user object ids, display names in deny entries, folder and site paths,
sensitivity label ids. No tokens, keys or message content.

## When snapshots are taken

| Reason | When |
|---|---|
| `change` | After every settings change, by the service that made it (`withSettingsWrite`), one per change. |
| `startup` | Once per replica, a few seconds after it starts, or on its first request if that comes sooner. |
| `periodic` | About hourly. Every request, health probes included, can start a check, at most one every ten minutes per replica; if the newest snapshot in the store is an hour old, it writes one, so snapshots are 60 to 70 minutes apart. Replicas read the same store, so between them they write about one an hour, not one each. This is what catches an edit made directly in storage. |
| `catch-up` | At that same check, when the last recorded change is newer than every snapshot: a change snapshot failed and this one covers it. |
| `pre-restore`, `restore` | Immediately before and after a restore. |
| `manual` | **Take a snapshot now** in the console. |

There are no timer triggers: those need `AzureWebJobsStorage`, which the
Container App runs without. So this follows the audit purge's pattern
(`src/services/auditLog.ts`): an in-process interval, a guard so one check runs
at a time, and traffic to drive it. The health probe is traffic, so an idle
instance still snapshots hourly.

A change snapshot runs after the change it follows has been written, and
before the request that made the change completes. The server first records
the change time in table `settingsBackupState`, then writes the snapshot, and
waits for both. A replica recycled right after a request therefore cannot lose
the restore point for it. A failed snapshot still cannot block or undo a
change: the setting is already written, the failure is logged with the alert
marker and audited, and the recorded change time makes the next check write a
`catch-up` snapshot.

The same happens when the write itself fails after it started changing
storage. A storage call can commit and then fail because its response was lost
or timed out, and a change that touches several rows can fail after some of
them landed. Either way the server records the change time and snapshots
whatever is in the tables before it reports the failure, so a change that may
have landed is never left without a restore point. A change that deletes
several rows in parallel waits for every delete to finish, failed or not,
before it snapshots, so a slow delete cannot land after the snapshot. A write
that fails before it changes anything records nothing.

Every change gets a snapshot of exactly the state it left. Each settings write
holds the settings lease (a row in `settingsBackupState`, the same one a
restore holds) from before its write until its snapshot is stored, so writes
run one at a time across every replica and no other change can land between a
write and its capture. A write that finds another write holding the lease waits
for it, up to 15 seconds; one that finds a restore holding it is refused at
once. A write lease left by a replica that died expires after a minute. Either
refusal reaches the console as `409 Conflict` with a `Retry-After`, never as a
server error. With backup not configured there is nothing to snapshot, and a
write only checks that no restore holds the lease.

Every other snapshot holds the same lease. A startup, periodic, catch-up or
manual snapshot takes it before it reads the settings and lets it go once the
snapshot is stored, so no write lands while it reads; a write that arrives
waits, and gets its own change snapshot after. The console's **Snapshot now**
answers `409` while a restore runs, and a background check skips that turn.

A holder keeps the lease by renewing it: a heartbeat every third of the lease's
length, and again just before each step that is only right if the lease was
held throughout: storing a snapshot, each write of a restore, and each
settings write, which renews it immediately before every storage call that
changes a settings row. Each renewal is
conditional on the ETag of the holder's own last write to the lease row, and
taking over an expired lease rewrites that row, so a renewal that succeeds
proves nobody else held the lease in between. A holder that stalled past its
lease and was taken over finds out at that renewal and stops: a capture stores
nothing, a settings write is refused with `409` before it changes anything,
a write's snapshot that lost the lease after its write is left to the
`catch-up` its change marker triggers (with the alert), and a restore stops
before its next write.

### What the lease does not cover

Table Storage cannot make a write to a settings row conditional on the lease
row, so the renewal and the write it guards are two requests. A renewal
restarts the lease's full length (a minute for a write), and the heartbeat
keeps renewing while the write runs, so another holder can take the lease
over only if that one storage request outlives the whole lease and every
heartbeat during it fails as well: a replica cut off from storage, or frozen,
whose request still reaches storage more than a minute later. That write
lands under the new holder. If the new holder has already captured its own
change, there is no snapshot of the state between the two writes; the stale
holder's own snapshot is refused, it alerts, and its change marker makes the
next check take a `catch-up` of the combined state. This is the one case
where a committed change can lack a restore point of its own, and it is the
limit of what Table Storage allows without moving every setting into one
partition and writing it in a transaction with the lease. A snapshot does not depend on the lease for being right, though. The
tables are read one after another, so a capture reads all of them twice,
collecting every row's ETag, and keeps the result only when the two reads
agree row for row and ETag for ETag. Every write gives a row a new ETag, even
one that puts a value back, so agreement means nothing changed in between,
and `takenAt` is recorded between the two reads: the snapshot is exactly the
settings at that instant. When the reads differ the capture starts again, and
after five tries it fails (and alerts, if it was covering a change) rather than
store a snapshot of settings that were changing under it.

## Where they are kept

A storage account of its own (`infra/settings-backup.bicep`), container
`settings-snapshots`, one blob per snapshot named
`snapshots/<takenAt>_<sequence>_<reason>_<random>.json`:

- **Entra sign-in only.** Shared-key access is off, so no account key, connection
  string or key-signed SAS works.
- **Versioned, with a time-based retention policy** of `settingsBackupRetentionDays`
  (default 90). Until a snapshot is that old nobody can change or delete what
  was written, including the app and, once the policy is locked, a
  subscription Owner. Someone holding a
  write role on the container can still write over a snapshot's name: Azure
  accepts that and keeps both, the original as the older version. A restore
  reads the version written first, and logs a warning when there is more than
  one. The policy is created Unlocked,
  because Azure allows nothing else, and locked at go-live; once Locked it can be
  lengthened and never shortened or removed.
- **A `CanNotDelete` lock** on the account.
- **A lifecycle rule** deletes snapshots a day after retention ends.
- The app's runtime identity holds Storage Blob Data Contributor on the
  container only. It writes with `If-None-Match: *`, so it never replaces a
  snapshot, and the retention policy stops it deleting one.

The server talks to Blob Storage with a few REST calls over the same managed
identity token it uses for tables (`src/services/settingsSnapshotStore.ts`).

| Setting | Meaning |
|---|---|
| `SETTINGS_BACKUP_BLOB_ENDPOINT` | `https://<account>.blob.core.windows.net`. Set by the templates. Unset means backup is off. |
| `SETTINGS_BACKUP_CONTAINER` | Container name, default `settings-snapshots`. |
| `SETTINGS_BACKUP_RETENTION_DAYS` | The retention the account was deployed with. Shown in the console; changes nothing. |
| `SETTINGS_BACKUP_DIR` | A local directory, used when no endpoint is set. For local development only. |

## Knowing it works

**The console.** The Settings Backup section, Global Administrators only,
shows the last snapshot's age and reason. It turns to **Attention** when backup
is not configured, when there is no snapshot, when the newest is over two hours
old, or when a change has no snapshot after it.

**The alerts.** With a Log Analytics workspace (the templates pass one) the
module creates two alert rules, both notifying
`settingsBackupAlertActionGroupId` when it is set. Attach an action group so
they reach someone; without one they only show under Alerts in the portal. An
email address in it receives nothing until its owner confirms it with the code
Azure mails, which expires after 30 minutes ([runbook: the
alert](operations-runbook.md#who-the-alert-reaches)).

- `<account>-change-without-snapshot`. When a change is left without a
  snapshot the server logs `[settingsBackup] ALERT settings change has no
  snapshot` and writes an audit row with operation `settings.backup` and
  result `denied`; the rule fires on that row. It runs every 15 minutes, so
  expect it 5 to 25 minutes after the change. The change marker it is checked
  against lives in the `settingsBackupState` table, which is status, not a
  setting.
- `<account>-snapshot-stale`. Fires when no snapshot has been stored for three
  hours (`staleSnapshotHours`). It reads the storage account's own log of
  successful blob writes (`StorageBlobLogs`, sent to the workspace by a
  diagnostic setting on the account that writes to the resource-specific
  table), not anything the app reports, so it fires when the app writes
  nothing at all: stopped, failing before it can audit, unable to reach
  storage, or running with `SETTINGS_BACKUP_BLOB_ENDPOINT` unset. Logs that
  stop arriving fire it too. It is evaluated every 15 minutes and resolves on
  its own once snapshots are logged again. Azure resolves a stateful log alert
  only after more than one healthy evaluation, so that takes about 30 to 45
  minutes. Log rows arrive several minutes after the write; a three-hour
  window holds two hourly snapshots more than it needs, so that delay cannot
  make it fire while snapshots are being written.

A log alert whose query names a table the workspace cannot resolve fails
rather than counting zero, and Microsoft's documentation says a resource log
table appears only once its first row is logged. So the module declares
`StorageBlobLogs` in the workspace (`infra/storage-blob-logs-table.bicep`)
before it creates the rule, and the rule's query starts with it. The rule's
query is validated when it is deployed, so a workspace where the table still
does not resolve fails the deployment instead of leaving a rule that never
evaluates. An install that never writes a snapshot therefore fires it and
keeps it firing.

This was checked on a new, empty workspace on 2026-12-17, with this template
and no snapshot ever written:

| Check | Result |
|---|---|
| Deploy with query validation on | Accepted |
| First evaluation, no snapshot ever written | Fired, about 8 minutes after the deployment finished |
| One blob written under `snapshots/` | Logged in `StorageBlobLogs` 4.5 minutes later, matching the rule's filter |
| Alert after that write | Resolved on its own, 43 minutes after the write |
| Delete that blob while the retention policy applies | Refused |
| The same rule on a table name that does not exist | Deployment refused with validation on. With validation skipped it deployed, and had not fired 40 minutes later |

On that workspace `StorageBlobLogs` already resolved, with no rows, before
anything declared it, and a rule without the declaration fired too. A rule
using `union isfuzzy=true` was also accepted and fired, although Microsoft's
documentation lists `union` as unsupported in a log alert that reads one
workspace. The module depends on neither: it declares the table and uses no
`union`, so it holds on a workspace that behaves as documented.

Right after the module is first applied to an existing install the stale rule
has no write log to read yet, so it fires once and clears after the next
snapshot is logged. Take one from the console to bring that forward, which
also proves the path end to end.

## Restoring

A restore makes every snapshot table equal to the chosen snapshot: rows it has
are written back exactly, rows it lacks are deleted. Nothing else is touched.

### From the console

1. Sign in as a Global Administrator and open **Settings Backup**.
2. Pick the date and time to go back to, in your browser's time zone, and
   **Preview**. The server finds the newest snapshot at or before that time
   and lists every change a restore would make.
3. Read the changes marked **Loosens access**. These give someone access, or a
   freedom, they do not have now: a deny entry removed or its denied path
   rewritten (the server enforces the entry's path, so a restore that puts a
   different path back on the same entry stops denying the current one), a
   service enabled or
   made writable, a site allowed, draft mode or mail indexing lifted, an
   outbound channel relaxed, agent keys allowed again or widened. A setting the
   build does not recognise is marked too, and so is any change that replaces
   a value the server cannot read now: the enforcing code refuses requests on
   an unreadable value, so replacing it may give access back.
4. If any are marked, tick the box that says you have read them. Then
   **Restore these settings**.

The confirm carries a digest of the settings as the preview saw them. If
anything changed in between, the server refuses and asks for a new preview, so
nobody confirms a diff that is no longer the one that would run.

Only a Global Administrator's browser session reaches these routes. Agent keys
and installed clients authenticate with bearer tokens, which the console routes
refuse (`authenticateConsoleRequest`).

### With the command

For a fresh install, or when the console is down. It runs the same checks.

Inside the running app, which has the identity and settings already:

```bash
az containerapp exec -n "$APP" -g "$RG" --command "node dist/cli/restoreSettings.js --list"
az containerapp exec -n "$APP" -g "$RG" --command "node dist/cli/restoreSettings.js --at 2026-01-31T17:00:00Z"
az containerapp exec -n "$APP" -g "$RG" \
  --command "node dist/cli/restoreSettings.js --at 2026-01-31T17:00:00Z --yes --by ops@example.com --allow-loosening"
```

Without `--yes` it prints the changes, loosening ones marked `LOOSENS`, and
writes nothing. `--yes` needs `--by`, which goes in the audit log, and refuses
loosening changes unless `--allow-loosening` is given.

From a workstation, when no replica will start: install Node 22, `npm ci` and
`npm run build` in a checkout of the deployed commit, then sign in with an
account that holds Storage Table Data Contributor on the settings account and
Storage Blob Data Contributor on the snapshot container:

```bash
export AZURE_STORAGE_TABLE_ENDPOINT=https://<settings-account>.table.core.windows.net
export SETTINGS_BACKUP_BLOB_ENDPOINT=https://<snapshot-account>.blob.core.windows.net
export AZURE_TENANT_ID=<tenant id>
export AZURE_STORAGE_ACCESS_TOKEN=$(az account get-access-token --resource https://storage.azure.com/ --query accessToken -o tsv)
node dist/cli/restoreSettings.js --at 2026-01-31T17:00:00Z
```

To restore a snapshot you downloaded (`az storage blob download --auth-mode login`),
pass `--file snapshot.json`, and `--dir <path>` if there is no snapshot store to
write the pre-restore snapshot to. A snapshot recorded for another tenant is
refused unless `--force-tenant` is given.

### What every restore does

- **Snapshots the current settings first** (`pre-restore`) and refuses to
  start if it cannot, so every restore can itself be undone by restoring that
  snapshot.
- **Audits** the start, the end, and any refusal or failure as
  `policy.settings.restore`, naming the snapshot and the pre-restore snapshot.
- **Tightens before it loosens.** Changes that do not loosen access are written
  first, one row at a time, each an idempotent upsert or delete. A restore cut
  short before it sent its first loosening write is no looser than where it
  started. One cut short after that may have applied some of the loosening
  changes that were acknowledged and not the rest, so it **can be looser than
  where it started**. A write whose response was lost, timed out or came back
  as a server error may have committed even though it reported failure, so
  the restore counts it as uncertain rather than as not applied; if it was a
  loosening change, the restore says settings may be looser. A refusal from
  storage (a failed condition: the row already exists, has a newer ETag, or
  is gone) is not proof either: the storage client resends a request whose
  response was lost, and when the first attempt committed, the resend is the
  one refused. So on a refusal the restore reads the row back. A row already
  as the restore meant to write it counts as written, and a row it cannot
  read leaves the write uncertain. Only a row that is readable and not what
  the restore wrote counts as not written. The
  console, the restore command and the audit row say which case it is: how
  many changes landed, how many of the acknowledged loosening changes among
  them, and whether one more may have landed. Run the restore again to finish it, or
  restore the `pre-restore` snapshot to undo it.
- **Is safe to run again.** A second run recomputes the difference and writes
  what is left. A restore that already finished changes nothing.
- **Never brings back a revoked agent key or a signed-out session**, because
  neither is in any snapshot. A key revoked after the snapshot keeps its
  `revokedAt`; a session row deleted by sign-out stays deleted. If the
  snapshot predates a change to the tenant agent key policy, the preview shows
  that change like any other and marks it if it loosens.

- **Holds a lease while it runs.** A restore takes the settings lease (the
  row in `settingsBackupState` each settings write also holds) before it reads
  the settings to write against, and gives it up when it finishes. It waits
  for a write already holding the lease to finish first. While the restore
  holds it, every settings write, on every replica, is refused with "A
  settings restore is in progress" (`409` on the HTTP routes), and a second
  restore is refused too. The restore renews the lease as it runs and
  confirms it still holds it before every write, so a long restore keeps it
  and one that lost it stops. A lease left by a restore that died expires
  after two minutes.
- **Restores the settings integrity rows with everything else.** The
  sentinel and default rows the settings integrity check keeps
  (`src/services/settingsIntegrity.ts`) are ordinary rows in these tables, so a
  snapshot holds them and a restore puts them back. A snapshot taken before the
  check first wrote them (on a new install, a startup snapshot can be) does not
  hold them, and restoring it deletes them. Microsoft 365 calls are then
  refused until an administrator confirms the settings in the console, which
  writes the missing rows back with their defaults. That is the check working
  as designed: fail closed, one confirmation to clear.
- **Writes against what it read.** Under the lease the restore reads the
  settings again and checks them against the preview's digest. Each row is
  then written on the condition that it is still as read: an update or delete
  carries the row's ETag, an add requires that no row exists. When the writes
  are done it reads every table back and compares it with the snapshot. A
  write that does not go through the lease (an edit made directly in storage,
  or the settings integrity check writing a missing row) can still land
  during the restore; either check catches it, and the restore stops with
  "changed while the restore was running" instead of overwriting the newer
  change or finishing as a mix of the two. It snapshots what it did write,
  says whether any loosening change had landed (see **Tightens before it
  loosens**), and the console asks for a new preview.

## Turning it on for an existing install

Deployments push a new image and never apply Bicep, so an install that
predates this feature runs with backup off until these steps are done. The
console says so. The full procedure, with checks, is under [Settings
backup](operations-runbook.md#settings-backup) in the operations runbook.
