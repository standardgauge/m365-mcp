import { randomBytes } from 'crypto';
import { getTableClient } from './storageClient.js';

/**
 * The cross-replica lock that keeps settings writes out of a running restore
 * (settingsRestore.ts, docs/settings-backup.md).
 *
 * A restore holds one lease row in settingsBackupState for as long as it
 * writes. Every settings writer calls assertSettingsWritable before its own
 * write and is refused while the lease is live, on whichever replica it runs.
 * A second restore cannot take the lease either. The lease expires on its own
 * after RESTORE_LOCK_TTL_MS, so a restore that dies part way does not lock
 * settings for good; running it again takes the lease back and finishes.
 *
 * The check and the writer's own write are two requests, so a writer that
 * passed its check just before the lease was taken can still land during the
 * restore. The restore closes that gap itself: it writes each row on the
 * condition that the row is as it was when the lease was taken, and it reads
 * every table back afterwards. Either one catching a change ends the restore
 * with an error rather than a silent mix of the two.
 */

const TABLE = 'settingsBackupState';
const PARTITION = 'state';
const LOCK_ROW = 'restoreLock';
export const RESTORE_LOCK_TTL_MS = 10 * 60 * 1000;

export class SettingsLocked extends Error {
  readonly statusCode = 409;
  constructor(message: string) {
    super(message);
    this.name = 'SettingsLocked';
  }
}

interface LockEntity { holder?: unknown; actor?: unknown; expiresAt?: unknown; etag?: string }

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

function describe(lock: LockEntity): string {
  const who = typeof lock.actor === 'string' && lock.actor ? ` by ${lock.actor}` : '';
  const until = typeof lock.expiresAt === 'string' ? ` (lease until ${lock.expiresAt})` : '';
  return `A settings restore is in progress${who}${until}`;
}

/**
 * Throw SettingsLocked when a restore holds the lease. Every settings writer
 * calls this before writing. A storage error reading the lease is thrown too:
 * a writer that cannot tell whether a restore is running does not write.
 */
export async function assertSettingsWritable(nowMs: number = Date.now()): Promise<void> {
  const lock = await readLock();
  if (lock && expiresAtMs(lock) > nowMs) throw new SettingsLocked(`${describe(lock)}. Try the change again when it finishes.`);
}

export interface RestoreLease {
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

/**
 * Take the restore lease, or throw SettingsLocked when another restore holds
 * it. An expired lease is taken over on its ETag, so two restores racing for
 * one dead lease cannot both win.
 */
export async function acquireRestoreLock(actor: string, nowMs: number = Date.now()): Promise<RestoreLease> {
  await ensureTable();
  const client = getTableClient(TABLE);
  const holder = randomBytes(16).toString('hex');
  const entity = { partitionKey: PARTITION, rowKey: LOCK_ROW, holder, actor, expiresAt: new Date(nowMs + RESTORE_LOCK_TTL_MS).toISOString() };
  try {
    await client.createEntity(entity);
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
    const existing = await readLock();
    if (existing && expiresAtMs(existing) > nowMs) throw new SettingsLocked(`${describe(existing)}.`);
    try {
      if (existing?.etag) await client.updateEntity(entity, 'Replace', { etag: existing.etag });
      else await client.createEntity(entity);
    } catch (takeover) {
      const s = statusOf(takeover);
      if (s === 409 || s === 412 || s === 404) throw new SettingsLocked('Another settings restore took the lease first.');
      throw takeover;
    }
  }
  return {
    async release(): Promise<void> {
      try {
        const now = await readLock();
        if (now && now.holder === holder && now.etag) await client.deleteEntity(PARTITION, LOCK_ROW, { etag: now.etag });
      } catch (err) {
        console.error('[settingsWriteLock] Could not release the restore lease; it expires on its own:', err instanceof Error ? err.message : err);
      }
    },
  };
}
