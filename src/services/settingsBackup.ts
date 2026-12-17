import { getTableClient, isStorageConfigured } from './storageClient.js';
import { auditTenantId, logAccess } from './auditLog.js';
import { captureSnapshot, canonicalJson } from './settingsSnapshot.js';
import type { SettingsSnapshot, SnapshotReason } from './settingsSnapshot.js';
import { configuredSnapshotStore, listSnapshotRefs, nextSnapshotSequence, snapshotName } from './settingsSnapshotStore.js';
import type { SnapshotRef, SnapshotStore } from './settingsSnapshotStore.js';
import { acquireCaptureLock, acquireWriteLock, assertSettingsWritable, SettingsLeaseLost } from './settingsWriteLock.js';
import type { SettingsLease } from './settingsWriteLock.js';
import { notePolicyChanged } from './changeFeed/policyRevision.js';

/**
 * Automatic settings backup. docs/settings-backup.md has the design; in short:
 *
 *  - Every settings write runs inside withSettingsWrite. That holds the
 *    cross-replica settings lease (settingsWriteLock.ts) across the write and
 *    noteSettingsChanged, which records the change time and writes a full
 *    snapshot before the request completes. Writes on every replica run one
 *    at a time, so each change gets its own snapshot of exactly the state it
 *    left. noteSettingsChanged never throws, so a failed snapshot cannot block
 *    or undo the change it follows.
 *  - Every other snapshot (startup, periodic, catch-up, manual) is taken
 *    inside withSettingsCapture, under the same lease, so no write lands
 *    while it reads. Whoever holds the lease renews it, and checks it still
 *    holds it before storing what it read (assertHeld): a holder whose lease
 *    expired and was taken over stores nothing. captureSnapshot reads the
 *    settings twice and compares ETags, so a snapshot is a real state of the
 *    settings at its takenAt even if something writes without the lease.
 *  - maybeSnapshotSettings runs at startup and from every request, at most
 *    once per SNAPSHOT_CHECK_INTERVAL_MS per process. It writes a snapshot when the
 *    newest one in the store is older than the interval (several replicas
 *    therefore write about one an hour between them, not one each) and at
 *    once when a recorded change has no snapshot after it. That catches edits
 *    made directly in storage and retries a change snapshot that failed.
 *
 * This is the audit purge's pattern (auditLog.ts), not a timer trigger: timer
 * triggers need AzureWebJobsStorage, which the Container App runs without.
 *
 * The change marker lives in table settingsBackupState. It is status, not a
 * setting, and is not in any snapshot.
 */

/** A periodic snapshot is due once the newest one in the store is this old. */
export const SNAPSHOT_INTERVAL_MS = 60 * 60 * 1000;
/**
 * How often a process looks. Shorter than SNAPSHOT_INTERVAL_MS on purpose: a
 * snapshot is taken a moment after its check starts, so a check exactly one
 * interval later finds it a moment short of due, and with the two equal would
 * not look again for another hour. It also bounds how long a failed snapshot
 * waits to be retried.
 */
export const SNAPSHOT_CHECK_INTERVAL_MS = 10 * 60 * 1000;
const STATE_TABLE = 'settingsBackupState';
const STATE_PARTITION = 'state';
const LAST_CHANGE_ROW = 'lastChange';
const LOG = '[settingsBackup]';
/**
 * Prefix of the line logged when a settings change is left without a
 * snapshot. The runbook's Log Analytics alert matches on it, as well as on the
 * audit row written alongside.
 */
export const BACKUP_ALERT_MARKER = 'ALERT settings change has no snapshot';
export const BACKUP_AUDIT_OPERATION = 'settings.backup';

/** True when the server writes snapshots: storage and a snapshot store are both configured. */
export function isSettingsBackupConfigured(): boolean {
  return isStorageConfigured() && configuredSnapshotStore() !== null;
}

// ── Change marker ────────────────────────────────────────────────────────────

async function ensureStateTable(): Promise<void> {
  try {
    await getTableClient(STATE_TABLE).createTable();
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode !== 409) throw err;
  }
}

export interface LastChange { changedAt: string; operation: string }

async function recordChange(change: LastChange): Promise<void> {
  await ensureStateTable();
  await getTableClient(STATE_TABLE).upsertEntity({
    partitionKey: STATE_PARTITION,
    rowKey: LAST_CHANGE_ROW,
    changedAt: change.changedAt,
    operation: change.operation,
  }, 'Replace');
}

export async function readLastChange(): Promise<LastChange | null> {
  await ensureStateTable();
  try {
    const e = await getTableClient(STATE_TABLE).getEntity<{ changedAt?: unknown; operation?: unknown }>(STATE_PARTITION, LAST_CHANGE_ROW);
    if (typeof e.changedAt !== 'string') return null;
    return { changedAt: e.changedAt, operation: typeof e.operation === 'string' ? e.operation : '' };
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode === 404) return null;
    throw err;
  }
}

// ── Writing snapshots ────────────────────────────────────────────────────────

/**
 * Capture the settings and write them to `store`. Throws on any failure.
 * Pass the settings lease the caller holds: the snapshot is stored only if
 * the lease was held, without a break, from before the capture until after
 * it, and SettingsLeaseLost is thrown otherwise. Every caller in the server
 * holds one; only the restore command against a fresh install has no other
 * replica to fence against.
 */
export async function writeSnapshot(
  store: SnapshotStore,
  reason: SnapshotReason,
  opts: { operation?: string; now?: () => Date; lease?: SettingsLease } = {},
): Promise<{ name: string; snapshot: SettingsSnapshot }> {
  const seq = nextSnapshotSequence();
  const snapshot = await captureSnapshot(reason, opts);
  await opts.lease?.assertHeld();
  const name = snapshotName(snapshot.takenAt, reason, seq);
  await store.put(name, canonicalJson(snapshot));
  console.log(`${LOG} Wrote ${reason} snapshot ${name} to ${store.location} (${snapshot.checksum})`);
  return { name, snapshot };
}

function alertNoSnapshot(operation: string, err: unknown): void {
  const message = err instanceof Error ? err.message : String(err);
  console.error(`${LOG} ${BACKUP_ALERT_MARKER}: after ${operation || 'an unknown change'}: ${message}`);
  logAccess({
    tenantId: auditTenantId(),
    userId: 'system',
    userEmail: '',
    operation: BACKUP_AUDIT_OPERATION,
    resource: operation || undefined,
    result: 'denied',
    reason: `${BACKUP_ALERT_MARKER}: ${message}`,
    source: 'http',
  });
}

/**
 * Record that a setting changed and snapshot it. Call after the write has
 * succeeded, and await it: the change marker and the snapshot are both written
 * before it returns, so a replica recycled right after the request cannot lose
 * the restore point, and every change gets its own. Never throws, so a failed
 * snapshot cannot undo or fail the change it follows; the failure is alerted
 * on instead, and the marker (when it was written) makes the next check catch
 * up.
 */
export async function noteSettingsChanged(operation: string, lease?: SettingsLease): Promise<void> {
  try {
    if (!isSettingsBackupConfigured()) return;
    const store = configuredSnapshotStore();
    if (!store) return;
    // The marker goes first: if the snapshot then fails, or the process dies
    // before it, the marker is what the next check finds uncovered.
    let markerError: unknown = null;
    try {
      await recordChange({ changedAt: new Date().toISOString(), operation });
    } catch (err) {
      markerError = err;
      console.error(`${LOG} Could not record the change marker:`, err instanceof Error ? err.message : err);
    }
    try {
      await writeSnapshot(store, 'change', { operation, lease });
    } catch (err) {
      // A lost lease means another holder may have written between this
      // change and its capture, so the snapshot was not stored: the marker
      // makes the next check take one.
      const why = markerError ? `${err instanceof Error ? err.message : String(err)}; the change marker was not recorded either` : err;
      alertNoSnapshot(operation, why);
    }
  } catch (err) {
    console.error(`${LOG} ${BACKUP_ALERT_MARKER}: after ${operation}:`, err instanceof Error ? err.message : err);
  }
}

/**
 * Checks, right before a settings mutation, that the writer may make it. A
 * settings setter calls it immediately before every storage call that
 * changes a settings row, and makes no such call without it.
 */
export type SettingsFence = () => Promise<void>;

/**
 * Run several settings mutations in parallel and wait for every one of them
 * to finish before reporting. A setter that changes more than one row uses it
 * inside withSettingsWrite instead of Promise.all, which rejects on the first
 * failure while the others are still in flight: withSettingsWrite would then
 * snapshot before a slower sibling landed, and the state that sibling left
 * would have no restore point. Rethrows the first failure, in launch order.
 */
export async function settleSettingsMutations(mutations: ReadonlyArray<Promise<unknown>>): Promise<void> {
  const results = await Promise.allSettled(mutations);
  const failed = results.find((r): r is PromiseRejectedResult => r.status === 'rejected');
  if (failed) throw failed.reason;
}

/**
 * Run one settings write and its snapshot under the settings lease. Every
 * settings setter goes through this. The lease is taken before `write` and let
 * go after the snapshot, so no other write, on any replica, lands in between:
 * the snapshot is exactly the state this change left. Throws SettingsLocked
 * (409) while a restore holds the lease. Errors from `write` are rethrown.
 * When `write` fails after the fence let a mutation through, the change is
 * recorded and snapshotted before the error is rethrown, because a write whose
 * response was lost may still have landed; a failure before any mutation
 * records nothing. A failed snapshot is alerted on and never thrown
 * (noteSettingsChanged).
 *
 * `write` gets the fence, and awaits it immediately before each mutation. The
 * fence renews the lease on the condition that nobody has taken it over
 * (assertHeld), so a writer whose lease expired while it stalled, and was
 * taken over by another replica, throws SettingsLeaseLost (409) instead of
 * writing. A successful renewal also restarts the lease's full length, so the
 * mutation that follows has the whole of WRITE_LOCK_TTL_MS to land before any
 * other holder can take over; only a single storage request outliving that,
 * with every heartbeat during it failing, can still land after a takeover
 * (docs/settings-backup.md, "What the lease does not cover").
 *
 * With backup not configured there is nothing to snapshot, so the fence only
 * checks that no restore is running.
 */
export async function withSettingsWrite<T>(operation: string, write: (fence: SettingsFence) => Promise<T>): Promise<T> {
  if (!isSettingsBackupConfigured()) {
    let mayHaveWritten = false;
    try {
      return await write(async () => {
        await assertSettingsWritable();
        mayHaveWritten = true;
      });
    } finally {
      if (mayHaveWritten) await notePolicyChanged(operation);
    }
  }
  const lease = await acquireWriteLock(operation);
  // Set once the fence has let a mutation through. From then on a rejected
  // `write` may still have changed settings: a storage call can commit and
  // then reject because its response was lost, and a setter making several
  // calls can fail after some of them landed.
  let mayHaveWritten = false;
  const fence: SettingsFence = async () => {
    await lease.assertHeld();
    mayHaveWritten = true;
  };
  let result: T;
  try {
    try {
      result = await write(fence);
    } catch (err) {
      // Back up whatever landed, the same as a write that succeeded, then
      // report the original failure. noteSettingsChanged never throws.
      if (mayHaveWritten) {
        await noteSettingsChanged(operation, lease);
        await notePolicyChanged(operation);
      }
      throw err;
    }
    await noteSettingsChanged(operation, lease);
    await notePolicyChanged(operation);
    return result;
  } finally {
    await lease.release();
  }
}

/**
 * Run a snapshot capture under the settings lease: no settings write, on any
 * replica, lands while it runs. `capture` gets the lease to pass on to
 * writeSnapshot. Waits while a write or another capture holds the lease;
 * throws SettingsLocked while a restore holds it, and SettingsLeaseLost when
 * the lease was lost part way.
 */
export async function withSettingsCapture<T>(reason: string, capture: (lease: SettingsLease) => Promise<T>): Promise<T> {
  const lease = await acquireCaptureLock(reason);
  try {
    return await capture(lease);
  } finally {
    await lease.release();
  }
}

// ── Startup and hourly ───────────────────────────────────────────────────────

let lastCheckStartedAt = 0;
let checkInFlight: Promise<void> | null = null;

/**
 * Decide whether a periodic snapshot is due and write it. Exported for tests
 * and the console; maybeSnapshotSettings is the rate-limited entry point.
 */
export async function runSnapshotCheck(store: SnapshotStore, reason: 'startup' | 'periodic', nowMs: number = Date.now()): Promise<string | null> {
  // Decide under the lease too: replicas checking at once then see each
  // other's snapshot and write one between them, not one each.
  return withSettingsCapture(reason, (lease) => snapshotCheckUnderLease(store, reason, nowMs, lease));
}

async function snapshotCheckUnderLease(store: SnapshotStore, reason: 'startup' | 'periodic', nowMs: number, lease: SettingsLease): Promise<string | null> {
  const [refs, change] = await Promise.all([listSnapshotRefs(store), readLastChange()]);
  const latest = refs[0];
  const latestMs = latest ? Date.parse(latest.takenAt) : 0;
  const uncovered = change !== null && Date.parse(change.changedAt) > latestMs;
  let why: SnapshotReason | null = null;
  if (uncovered) why = 'catch-up';
  else if (reason === 'startup') why = 'startup';
  else if (nowMs - latestMs >= SNAPSHOT_INTERVAL_MS) why = 'periodic';
  if (!why) return null;
  try {
    const { name } = await writeSnapshot(store, why, { operation: uncovered ? change?.operation : undefined, lease });
    return name;
  } catch (err) {
    // A lost lease is not an outage: whoever took it over is writing, and snapshots after.
    if (uncovered && !(err instanceof SettingsLeaseLost)) alertNoSnapshot(change?.operation ?? '', err);
    throw err;
  }
}

/**
 * Start a snapshot check if backup is configured, none is running in this
 * process, and the last one started more than SNAPSHOT_CHECK_INTERVAL_MS ago. The
 * first call in a process is the startup snapshot. Fire-and-forget; never
 * throws.
 */
export function maybeSnapshotSettings(nowMs: number = Date.now()): void {
  try {
    if (checkInFlight || !isSettingsBackupConfigured()) return;
  } catch {
    return;
  }
  if (lastCheckStartedAt !== 0 && nowMs - lastCheckStartedAt < SNAPSHOT_CHECK_INTERVAL_MS) return;
  const reason = lastCheckStartedAt === 0 ? 'startup' : 'periodic';
  lastCheckStartedAt = nowMs;
  const store = configuredSnapshotStore();
  if (!store) return;
  checkInFlight = runSnapshotCheck(store, reason, nowMs)
    .then(() => undefined)
    .catch((err: unknown) => {
      console.error(`${LOG} ${reason} snapshot failed:`, err instanceof Error ? err.message : err);
    })
    .finally(() => {
      checkInFlight = null;
    });
}

/** Wait for a periodic check this process has started. For tests and the restore command. */
export async function flushSettingsBackup(): Promise<void> {
  if (checkInFlight) await checkInFlight;
}

/** Test hook: forget the last check so the next maybeSnapshotSettings runs as at startup. */
export function resetSettingsBackupStateForTests(): void {
  lastCheckStartedAt = 0;
  checkInFlight = null;
}

// ── Status ───────────────────────────────────────────────────────────────────

export interface SettingsBackupStatus {
  configured: boolean;
  location: string | null;
  /** Days snapshots are kept, as the deployment declares it. Informational. */
  retentionDays: number | null;
  lastSnapshot: (SnapshotRef & { ageSeconds: number }) | null;
  lastChange: LastChange | null;
  /** True when the latest recorded change is newer than every snapshot. */
  changeWithoutSnapshot: boolean;
  error?: string;
}

export function backupRetentionDays(): number | null {
  const raw = process.env.SETTINGS_BACKUP_RETENTION_DAYS?.trim();
  if (!raw || !/^\d+$/.test(raw)) return null;
  return Number(raw);
}

export async function settingsBackupStatus(nowMs: number = Date.now()): Promise<SettingsBackupStatus> {
  const store = isStorageConfigured() ? configuredSnapshotStore() : null;
  const base = { configured: store !== null, location: store?.location ?? null, retentionDays: backupRetentionDays() };
  if (!store) return { ...base, lastSnapshot: null, lastChange: null, changeWithoutSnapshot: false };
  const [refs, lastChange] = await Promise.all([listSnapshotRefs(store), readLastChange()]);
  const latest = refs[0] ?? null;
  const latestMs = latest ? Date.parse(latest.takenAt) : 0;
  return {
    ...base,
    lastSnapshot: latest ? { ...latest, ageSeconds: Math.max(0, Math.round((nowMs - latestMs) / 1000)) } : null,
    lastChange,
    changeWithoutSnapshot: lastChange !== null && Date.parse(lastChange.changedAt) > latestMs,
  };
}
