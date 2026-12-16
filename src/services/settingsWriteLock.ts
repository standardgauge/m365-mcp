import { randomBytes } from 'crypto';
import { getTableClient } from './storageClient.js';

/**
 * The cross-replica settings lease (docs/settings-backup.md).
 *
 * One lease row in settingsBackupState, held by one of three kinds of holder:
 *
 *  - A settings writer, for one change. withSettingsWrite (settingsBackup.ts)
 *    takes it, makes the write, writes that change's snapshot and lets it go.
 *  - A capture: a startup, periodic, catch-up or manual snapshot
 *    (withSettingsCapture). It holds the lease while it reads the settings, so
 *    no write lands in the middle of a snapshot.
 *  - A restore, for as long as it writes.
 *
 * Writers and captures are short, so a caller that finds one holding the
 * lease waits for it, up to 15 seconds. A restore can run for minutes, so a
 * caller that finds one is refused at once with SettingsLocked (409).
 *
 * A lease expires on its own (WRITE_LOCK_TTL_MS, RESTORE_LOCK_TTL_MS), so a
 * holder that dies does not lock settings for good. A live holder keeps it by
 * renewing: a heartbeat renews it every third of its length, and the holder
 * renews it again (assertHeld) before each step whose result depends on
 * having held it throughout. Every renewal is a write conditional on the ETag
 * of the holder's own previous write, and taking over an expired lease
 * rewrites the row, so a renewal that succeeds proves nobody else held the
 * lease since the holder last held it. One that fails means the lease was
 * lost: assertHeld throws SettingsLeaseLost and the holder stops rather than
 * act on an ownership it no longer has. That is the fence. Table Storage
 * cannot make a settings row's write conditional on the lease row, so a
 * request already in flight when the lease is lost still lands; the snapshot
 * reader does not depend on the lease for consistency (captureSnapshot reads
 * twice and compares ETags), and the holder that lost the lease reports it.
 *
 * With backup not configured nothing is snapshotted and no restore can run
 * against this server, so writers only check for a restore's lease
 * (assertSettingsWritable). That check and the write are two requests, so the
 * restore also writes each row on the condition that it is unchanged since the
 * lease was taken, and reads every table back afterwards.
 */

const TABLE = 'settingsBackupState';
const PARTITION = 'state';
const LOCK_ROW = 'settingsLock';
/** Lease length for a restore. It renews while it runs, so this only bounds how long a dead restore blocks settings. */
export const RESTORE_LOCK_TTL_MS = 2 * 60 * 1000;
/** Lease length for one settings write and its snapshot, or one capture. */
export const WRITE_LOCK_TTL_MS = 60 * 1000;
/** How often a caller retries a lease another writer holds, and the pause between: 15 s in all. */
const WRITE_LOCK_WAIT_ATTEMPTS = 150;
const WRITE_LOCK_RETRY_MS = 100;
let waitAttempts = WRITE_LOCK_WAIT_ATTEMPTS;
/** Heartbeat period as a fraction of the lease length; null in tests that want no heartbeat. */
let heartbeatOverrideMs: number | null | undefined;

/** Test hook: shorten the wait for a writer's lease. No argument restores the default. */
export function setWriteLockWaitAttemptsForTests(attempts: number = WRITE_LOCK_WAIT_ATTEMPTS): void {
  waitAttempts = attempts;
}

/**
 * Test hook: the heartbeat period for leases taken from now on, in ms, or
 * null for none (a holder that has stopped, as a dead replica has). No
 * argument restores the default, a third of the lease length.
 */
export function setLeaseHeartbeatMsForTests(ms?: number | null): void {
  heartbeatOverrideMs = ms;
}

type LockKind = 'write' | 'capture' | 'restore';

export class SettingsLocked extends Error {
  readonly statusCode = 409;
  constructor(message: string) {
    super(message);
    this.name = 'SettingsLocked';
  }
}

/** The holder's lease expired and was taken over, or its row is gone: it no longer holds it. */
export class SettingsLeaseLost extends SettingsLocked {
  constructor(message: string) {
    super(message);
    this.name = 'SettingsLeaseLost';
  }
}

interface LockEntity { holder?: unknown; kind?: unknown; actor?: unknown; expiresAt?: unknown; etag?: string }

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

async function readLock(): Promise<LockEntity | null> {
  try {
    return await getTableClient(TABLE).getEntity<LockEntity>(PARTITION, LOCK_ROW);
  } catch (err) {
    // No row, or no table yet: nothing holds the lock.
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

/** Expiry of a lease row in ms. A row this build cannot read counts as live: fail closed. */
function expiresAtMs(lock: LockEntity): number {
  const t = typeof lock.expiresAt === 'string' ? Date.parse(lock.expiresAt) : NaN;
  return Number.isNaN(t) ? Number.POSITIVE_INFINITY : t;
}

/** A writer's or a capture's lease is short and worth waiting for; anything else, or a kind this build cannot read, is a restore. */
function isShortLease(lock: LockEntity): boolean {
  return lock.kind === 'write' || lock.kind === 'capture';
}

function describe(lock: LockEntity): string {
  const who = typeof lock.actor === 'string' && lock.actor ? ` by ${lock.actor}` : '';
  const until = typeof lock.expiresAt === 'string' ? ` (lease until ${lock.expiresAt})` : '';
  if (lock.kind === 'capture') return `A settings snapshot is being taken${who}${until}`;
  return isShortLease(lock) ? `Another settings change is in progress${who}${until}` : `A settings restore is in progress${who}${until}`;
}

/**
 * Throw SettingsLocked when a restore holds the lease. Settings writers call
 * this when backup is not configured, in place of taking the lease. A storage
 * error reading the lease is thrown too: a writer that cannot tell whether a
 * restore is running does not write.
 */
export async function assertSettingsWritable(nowMs: number = Date.now()): Promise<void> {
  const lock = await readLock();
  if (lock && !isShortLease(lock) && expiresAtMs(lock) > nowMs) throw new SettingsLocked(`${describe(lock)}. Try the change again when it finishes.`);
}

export interface SettingsLease {
  /**
   * Renew the lease, on the condition that nobody has written its row since
   * this holder last did. Resolves when the lease has been held without a
   * break since it was taken; throws SettingsLeaseLost when it has not, and
   * on every call after. Call it before any step that is only right if the
   * lease was held throughout.
   */
  assertHeld(): Promise<void>;
  /** Stop the heartbeat and give the lease up. Never throws; a lease that cannot be deleted expires on its own. */
  release(): Promise<void>;
}

async function ensureTable(): Promise<void> {
  try {
    await getTableClient(TABLE).createTable();
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
  }
}

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

type LockRow = { partitionKey: string; rowKey: string; holder: string; kind: LockKind; actor: string; expiresAt: string };

async function acquireLease(kind: LockKind, actor: string, ttlMs: number, now: () => number): Promise<SettingsLease> {
  await ensureTable();
  const client = getTableClient(TABLE);
  const holder = randomBytes(16).toString('hex');
  for (let attempt = 0; ; attempt++) {
    if (attempt > 0) await sleep(WRITE_LOCK_RETRY_MS);
    const nowMs = now();
    const entity: LockRow = { partitionKey: PARTITION, rowKey: LOCK_ROW, holder, kind, actor, expiresAt: new Date(nowMs + ttlMs).toISOString() };
    try {
      const res = await client.createEntity(entity);
      return await leaseFor(client, entity, ttlMs, etagOf(res));
    } catch (err) {
      if (err instanceof SettingsLeaseLost) continue;
      if (statusOf(err) !== 409) throw err;
    }
    const existing = await readLock();
    if (!existing) continue; // Released between the two calls: try again.
    if (expiresAtMs(existing) > nowMs) {
      // A restore is never waited for: it can run for minutes.
      if (!isShortLease(existing)) throw new SettingsLocked(`${describe(existing)}.${kind === 'restore' ? '' : ' Try again when it finishes.'}`);
      if (attempt + 1 >= waitAttempts) throw new SettingsLocked(`${describe(existing)}. Try again.`);
      continue;
    }
    try {
      if (!existing.etag) continue;
      const res = await client.updateEntity(entity, 'Replace', { etag: existing.etag });
      return await leaseFor(client, entity, ttlMs, etagOf(res));
    } catch (takeover) {
      // Someone else took over or released the dead lease first: look again.
      if (takeover instanceof SettingsLeaseLost) continue;
      const s = statusOf(takeover);
      if (s !== 409 && s !== 412 && s !== 404) throw takeover;
    }
  }
}

function etagOf(res: unknown): string | undefined {
  const etag = (res as { etag?: unknown } | null | undefined)?.etag;
  return typeof etag === 'string' ? etag : undefined;
}

/**
 * The lease row's ETag after this holder's own write. The service returns it
 * on the write; when it does not, read the row back and accept it only if it
 * still names this holder.
 */
async function ownEtag(written: string | undefined, holder: string): Promise<string> {
  if (written) return written;
  const row = await readLock();
  if (!row || row.holder !== holder || !row.etag) throw new SettingsLeaseLost('The settings lease was taken over');
  return row.etag;
}

async function leaseFor(client: ReturnType<typeof getTableClient>, row: LockRow, ttlMs: number, written: string | undefined): Promise<SettingsLease> {
  let etag = await ownEtag(written, row.holder);
  let lost: SettingsLeaseLost | null = null;
  let released = false;
  // Renewals run one at a time: two at once would race each other's ETag.
  let chain: Promise<void> = Promise.resolve();

  const renew = (): Promise<void> => {
    const next = chain.then(async () => {
      if (lost) throw lost;
      if (released) throw new SettingsLeaseLost('The settings lease was already released');
      const entity: LockRow = { ...row, expiresAt: new Date(Date.now() + ttlMs).toISOString() };
      try {
        const res = await client.updateEntity(entity, 'Replace', { etag });
        etag = await ownEtag(etagOf(res), row.holder);
      } catch (err) {
        const s = statusOf(err);
        if (err instanceof SettingsLeaseLost || s === 412 || s === 404 || s === 409) {
          lost = new SettingsLeaseLost(`The settings lease held for ${row.actor} expired and was taken over, so the ${row.kind} stopped`);
          throw lost;
        }
        throw err;
      }
    });
    chain = next.catch(() => undefined);
    return next;
  };

  const period = heartbeatOverrideMs === undefined ? Math.floor(ttlMs / 3) : heartbeatOverrideMs;
  const timer = period === null ? null : setInterval(() => {
    renew().catch((err: unknown) => {
      if (!(err instanceof SettingsLeaseLost)) console.error('[settingsWriteLock] Could not renew the settings lease:', err instanceof Error ? err.message : err);
    });
  }, period);
  timer?.unref?.();

  return {
    assertHeld: renew,
    async release(): Promise<void> {
      if (timer) clearInterval(timer);
      await chain;
      released = true;
      if (lost) return;
      try {
        await client.deleteEntity(PARTITION, LOCK_ROW, { etag });
      } catch (err) {
        const s = statusOf(err);
        // 412 or 404: the lease was taken over or is already gone, which is not ours to undo.
        if (s !== 412 && s !== 404) console.error('[settingsWriteLock] Could not release the settings lease; it expires on its own:', err instanceof Error ? err.message : err);
      }
    },
  };
}

/**
 * Take the lease for one settings write. Waits while another writer or a
 * capture holds it; throws SettingsLocked when a restore holds it, or when
 * others keep it for longer than the wait.
 */
export async function acquireWriteLock(operation: string, now: () => number = Date.now): Promise<SettingsLease> {
  return acquireLease('write', operation, WRITE_LOCK_TTL_MS, now);
}

/**
 * Take the lease for one snapshot capture (startup, periodic, catch-up or
 * manual). Same waits and refusals as a write.
 */
export async function acquireCaptureLock(reason: string, now: () => number = Date.now): Promise<SettingsLease> {
  return acquireLease('capture', reason, WRITE_LOCK_TTL_MS, now);
}

/**
 * Take the restore lease. Waits for a write or capture in progress to finish;
 * throws SettingsLocked when another restore holds it.
 */
export async function acquireRestoreLock(actor: string, nowMs?: number): Promise<SettingsLease> {
  return acquireLease('restore', actor, RESTORE_LOCK_TTL_MS, nowMs === undefined ? Date.now : () => nowMs);
}

/**
 * The HTTP answer for a write refused by the lease: 409 Conflict, with a
 * Retry-After. Settings handlers call it first in their catch, so a refusal
 * does not read as a server fault. Null for any other error.
 */
export function settingsLockedResponse(err: unknown): { status: number; headers: Record<string, string>; jsonBody: { error: string } } | null {
  if (!(err instanceof SettingsLocked)) return null;
  return { status: 409, headers: { 'Retry-After': '30' }, jsonBody: { error: err.message } };
}
