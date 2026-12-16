import { randomBytes } from 'crypto';
import { getTableClient } from './storageClient.js';

/**
 * The cross-replica lock on settings writes (docs/settings-backup.md).
 *
 * One lease row in settingsBackupState, held by one of two kinds of holder:
 *
 *  - A settings writer, for one change. withSettingsWrite (settingsBackup.ts)
 *    takes it, makes the write, writes that change's snapshot and lets it go.
 *    Writes on every replica therefore run one at a time, and each change's
 *    snapshot captures exactly the state that change left: no other write can
 *    land between the two. A writer that finds another writer holding the
 *    lease waits for it, up to 15 seconds; a write and its snapshot take a
 *    second or two, so a wait is short.
 *  - A restore, for as long as it writes. A writer that finds a restore
 *    holding the lease is refused at once with SettingsLocked (409), on
 *    whichever replica it runs, and so is a second restore. A restore that
 *    finds a writer holding it waits for that one change to finish.
 *
 * A lease expires on its own (WRITE_LOCK_TTL_MS, RESTORE_LOCK_TTL_MS), so a
 * holder that dies does not lock settings for good. An expired lease is taken
 * over on its ETag, so two callers racing for one dead lease cannot both win.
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
export const RESTORE_LOCK_TTL_MS = 10 * 60 * 1000;
/** Lease length for one settings write and its snapshot. */
export const WRITE_LOCK_TTL_MS = 60 * 1000;
/** How often a caller retries a lease another writer holds, and the pause between: 15 s in all. */
const WRITE_LOCK_WAIT_ATTEMPTS = 150;
const WRITE_LOCK_RETRY_MS = 100;
let waitAttempts = WRITE_LOCK_WAIT_ATTEMPTS;

/** Test hook: shorten the wait for a writer's lease. No argument restores the default. */
export function setWriteLockWaitAttemptsForTests(attempts: number = WRITE_LOCK_WAIT_ATTEMPTS): void {
  waitAttempts = attempts;
}

type LockKind = 'write' | 'restore';

export class SettingsLocked extends Error {
  readonly statusCode = 409;
  constructor(message: string) {
    super(message);
    this.name = 'SettingsLocked';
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

/** A writer's lease is one change in progress; anything else, or a kind this build cannot read, is a restore. */
function isWriteLease(lock: LockEntity): boolean {
  return lock.kind === 'write';
}

function describe(lock: LockEntity): string {
  const who = typeof lock.actor === 'string' && lock.actor ? ` by ${lock.actor}` : '';
  const until = typeof lock.expiresAt === 'string' ? ` (lease until ${lock.expiresAt})` : '';
  return isWriteLease(lock) ? `Another settings change is in progress${who}${until}` : `A settings restore is in progress${who}${until}`;
}

/**
 * Throw SettingsLocked when a restore holds the lease. Settings writers call
 * this when backup is not configured, in place of taking the lease. A storage
 * error reading the lease is thrown too: a writer that cannot tell whether a
 * restore is running does not write.
 */
export async function assertSettingsWritable(nowMs: number = Date.now()): Promise<void> {
  const lock = await readLock();
  if (lock && !isWriteLease(lock) && expiresAtMs(lock) > nowMs) throw new SettingsLocked(`${describe(lock)}. Try the change again when it finishes.`);
}

export interface SettingsLease {
  /** Give the lease up. Never throws; an expired lease is let go of anyway. */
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

async function acquireLease(kind: LockKind, actor: string, ttlMs: number, now: () => number): Promise<SettingsLease> {
  await ensureTable();
  const client = getTableClient(TABLE);
  const holder = randomBytes(16).toString('hex');
  for (let attempt = 0; ; attempt++) {
    if (attempt > 0) await sleep(WRITE_LOCK_RETRY_MS);
    const nowMs = now();
    const entity = { partitionKey: PARTITION, rowKey: LOCK_ROW, holder, kind, actor, expiresAt: new Date(nowMs + ttlMs).toISOString() };
    try {
      await client.createEntity(entity);
      return leaseFor(client, holder);
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    const existing = await readLock();
    if (!existing) continue; // Released between the two calls: try again.
    if (expiresAtMs(existing) > nowMs) {
      // A restore is never waited for: it can run for minutes.
      if (!isWriteLease(existing)) throw new SettingsLocked(`${describe(existing)}.${kind === 'write' ? ' Try the change again when it finishes.' : ''}`);
      if (attempt + 1 >= waitAttempts) throw new SettingsLocked(`${describe(existing)}. Try again.`);
      continue;
    }
    try {
      if (!existing.etag) continue;
      await client.updateEntity(entity, 'Replace', { etag: existing.etag });
      return leaseFor(client, holder);
    } catch (takeover) {
      // Someone else took over or released the dead lease first: look again.
      const s = statusOf(takeover);
      if (s !== 409 && s !== 412 && s !== 404) throw takeover;
    }
  }
}

function leaseFor(client: ReturnType<typeof getTableClient>, holder: string): SettingsLease {
  return {
    async release(): Promise<void> {
      try {
        const now = await readLock();
        if (now && now.holder === holder && now.etag) await client.deleteEntity(PARTITION, LOCK_ROW, { etag: now.etag });
      } catch (err) {
        console.error('[settingsWriteLock] Could not release the settings lease; it expires on its own:', err instanceof Error ? err.message : err);
      }
    },
  };
}

/**
 * Take the lease for one settings write. Waits while another writer holds it;
 * throws SettingsLocked when a restore holds it, or when other writers keep it
 * for longer than the wait.
 */
export async function acquireWriteLock(operation: string, now: () => number = Date.now): Promise<SettingsLease> {
  return acquireLease('write', operation, WRITE_LOCK_TTL_MS, now);
}

/**
 * Take the restore lease. Waits for a write in progress to finish; throws
 * SettingsLocked when another restore holds it.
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
