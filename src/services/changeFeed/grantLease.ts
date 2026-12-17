import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { ChangeFeedRefused } from './config.js';

/**
 * The change feed's cross-replica grant lease.
 *
 * The grant limiter (grantLimiter.ts) holds a grant to two Graph requests in
 * flight, but only inside one server process. This lease makes that process
 * the only one reading the grant, so the two slots are the grant's whole
 * budget however many replicas run.
 *
 * One row per grant in IndexGrantLeases. A process takes it for its first
 * page read of a grant, shares it with every other page read for the grant in
 * the same process, and gives it up when the last of them ends. A process
 * that finds another holding it refuses the read as `grant-busy` before any
 * Graph request, and the caller tries the same cursor later.
 *
 * A lease expires on its own (GRANT_LEASE_TTL_MS), so a dead replica does not
 * hold a grant for good. A live holder renews it every third of its length,
 * each time on the condition that nobody has written the row since its own
 * last write, and taking over an expired lease rewrites the row: a renewal
 * that succeeds proves nobody else held the lease in between.
 *
 * That is also the fence. Every Graph request the feed sends checks, just
 * before it goes, that the lease's last confirmed expiry is more than
 * SEND_MARGIN_MS away. Nobody else can take the lease over before that expiry,
 * so a request sent under the check overlaps no other holder's requests unless
 * it is still running SEND_MARGIN_MS later or the replicas' clocks disagree by
 * that much. A renewal that fails, for whatever reason, is never counted as
 * confirmed, so a holder that can't reach storage stops sending within one
 * lease length rather than carry on unfenced.
 */

const TABLE = 'IndexGrantLeases';
const PARTITION = 'lease';
/** How long a lease lasts without renewal. */
export const GRANT_LEASE_TTL_MS = 60 * 1000;
/** A request is sent only while at least this much of the confirmed lease remains. */
export const SEND_MARGIN_MS = 15 * 1000;
/** Tries at a lease another holder has, 100 ms apart: covers this process's own release still in flight. */
const ACQUIRE_ATTEMPTS = 20;
const ACQUIRE_RETRY_MS = 100;

let acquireAttempts = ACQUIRE_ATTEMPTS;
let heartbeatOverrideMs: number | null | undefined;

/** Test hook: how many times to try a held lease. No argument restores the default. */
export function setGrantLeaseAttemptsForTests(attempts: number = ACQUIRE_ATTEMPTS): void {
  acquireAttempts = attempts;
}

/** Test hook: heartbeat period for leases taken from now on, or null for none. No argument restores the default. */
export function setGrantLeaseHeartbeatMsForTests(ms?: number | null): void {
  heartbeatOverrideMs = ms;
}

/** A held grant lease, as the limiter and the page read see it. */
export interface GrantFence {
  /**
   * Throw ChangeFeedRefused(`grant-busy`) unless the lease is confirmed held
   * for long enough to send a request. Once it has thrown it always throws, so
   * a page checks it once more before minting a cursor: a refusal swallowed
   * along the way (the label gate reads a failed request as a refused item)
   * still refuses the page.
   */
  assertCanSend(): void;
}

interface LeaseRow { partitionKey: string; rowKey: string; holder: string; expiresAt: string }
interface LeaseEntity { holder?: unknown; expiresAt?: unknown; etag?: string }

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

async function ensureTable(): Promise<void> {
  try {
    await getTableClient(TABLE).createTable();
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
  }
}

async function readRow(grantId: string): Promise<LeaseEntity | null> {
  try {
    return await getTableClient(TABLE).getEntity<LeaseEntity>(PARTITION, grantId);
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

/** Expiry of a lease row in ms. A row this build cannot read counts as live: fail closed. */
function expiresAtMs(row: LeaseEntity): number {
  const t = typeof row.expiresAt === 'string' ? Date.parse(row.expiresAt) : NaN;
  return Number.isNaN(t) ? Number.POSITIVE_INFINITY : t;
}

class Lost extends Error {}

/** The row's ETag after this holder's own write, read back because a create does not always return it. */
async function ownEtag(grantId: string, holder: string): Promise<string> {
  const row = await readRow(grantId);
  if (!row || row.holder !== holder || !row.etag) throw new Lost();
  return row.etag;
}

class HeldLease implements GrantFence {
  private confirmedUntil: number;
  private lost = false;
  private released = false;
  private refused = false;
  private chain: Promise<void> = Promise.resolve();
  private readonly timer: ReturnType<typeof setInterval> | null;

  constructor(private readonly row: LeaseRow, private etag: string, startedAt: number) {
    this.confirmedUntil = startedAt + GRANT_LEASE_TTL_MS;
    const period = heartbeatOverrideMs === undefined ? Math.floor(GRANT_LEASE_TTL_MS / 3) : heartbeatOverrideMs;
    this.timer = period === null ? null : setInterval(() => {
      this.renew().catch((err: unknown) => {
        if (!(err instanceof Lost)) console.error('[changeFeed] Could not renew a grant lease:', err instanceof Error ? err.message : err);
      });
    }, period);
    this.timer?.unref?.();
  }

  assertCanSend(): void {
    if (this.refused) throw new ChangeFeedRefused('grant-busy', 'this process stopped sending for the grant');
    if (this.lost || this.released || Date.now() + SEND_MARGIN_MS >= this.confirmedUntil) {
      // Once refused, always refused: a later renewal does not undo a
      // request that was already held back, so the page that saw it can't
      // pass the check again before it mints a cursor.
      this.refused = true;
      throw new ChangeFeedRefused('grant-busy', this.lost || this.released ? 'this process no longer holds the grant' : 'this process could not confirm it still holds the grant');
    }
  }

  /** Renew on the condition nobody wrote the row since this holder last did. Exposed for tests. */
  renew(): Promise<void> {
    const next = this.chain.then(async () => {
      if (this.lost || this.released) throw new Lost();
      const startedAt = Date.now();
      const entity: LeaseRow = { ...this.row, expiresAt: new Date(startedAt + GRANT_LEASE_TTL_MS).toISOString() };
      try {
        await getTableClient(TABLE).updateEntity(entity, 'Replace', { etag: this.etag });
        this.etag = await ownEtag(this.row.rowKey, this.row.holder);
      } catch (err) {
        const s = statusOf(err);
        if (err instanceof Lost || s === 412 || s === 404 || s === 409) {
          this.lost = true;
          throw new Lost();
        }
        throw err;
      }
      // Counted from before the write: the row may have been written at any point after.
      this.confirmedUntil = startedAt + GRANT_LEASE_TTL_MS;
    });
    this.chain = next.catch(() => undefined);
    return next;
  }

  async release(): Promise<void> {
    if (this.timer) clearInterval(this.timer);
    await this.chain;
    this.released = true;
    if (this.lost) return;
    try {
      await getTableClient(TABLE).deleteEntity(PARTITION, this.row.rowKey, { etag: this.etag });
    } catch (err) {
      const s = statusOf(err);
      if (s !== 412 && s !== 404) console.error('[changeFeed] Could not release a grant lease; it expires on its own:', err instanceof Error ? err.message : err);
    }
  }
}

async function acquire(grantId: string): Promise<HeldLease> {
  await ensureTable();
  const client = getTableClient(TABLE);
  const holder = randomBytes(16).toString('hex');
  for (let attempt = 0; ; attempt++) {
    if (attempt > 0) await sleep(ACQUIRE_RETRY_MS);
    const startedAt = Date.now();
    const row: LeaseRow = { partitionKey: PARTITION, rowKey: grantId, holder, expiresAt: new Date(startedAt + GRANT_LEASE_TTL_MS).toISOString() };
    try {
      await client.createEntity(row);
      return new HeldLease(row, await ownEtag(grantId, holder), startedAt);
    } catch (err) {
      if (err instanceof Lost) continue;
      if (statusOf(err) !== 409) throw err;
    }
    const existing = await readRow(grantId);
    if (!existing) continue;
    if (expiresAtMs(existing) > startedAt) {
      if (attempt + 1 >= acquireAttempts) throw new ChangeFeedRefused('grant-busy', 'another server process is reading this grant');
      continue;
    }
    if (!existing.etag) continue;
    try {
      await client.updateEntity(row, 'Replace', { etag: existing.etag });
      return new HeldLease(row, await ownEtag(grantId, holder), startedAt);
    } catch (err) {
      // Someone else took over or released the dead lease first: look again.
      if (err instanceof Lost) continue;
      const s = statusOf(err);
      if (s !== 409 && s !== 412 && s !== 404) throw err;
    }
  }
}

interface Shared { refs: number; lease: Promise<HeldLease> }
const held = new Map<string, Shared>();

/**
 * Hold `grantId`'s lease for one page read. Page reads of the same grant in
 * this process share one lease; the last to end gives it up. Throws
 * ChangeFeedRefused(`grant-busy`) when another process holds it. A storage
 * error is thrown as it is: the page fails and its cursor is tried again.
 */
export async function holdGrant(grantId: string): Promise<{ fence: GrantFence; release: () => Promise<void> }> {
  let shared = held.get(grantId);
  if (!shared) {
    const created: Shared = { refs: 0, lease: acquire(grantId) };
    created.lease.catch(() => {
      if (held.get(grantId) === created) held.delete(grantId);
    });
    held.set(grantId, created);
    shared = created;
  }
  shared.refs++;
  const entry = shared;
  let lease: HeldLease;
  try {
    lease = await entry.lease;
  } catch (err) {
    entry.refs--;
    throw err;
  }
  let done = false;
  return {
    fence: lease,
    release: async () => {
      if (done) return;
      done = true;
      if (--entry.refs > 0) return;
      if (held.get(grantId) === entry) held.delete(grantId);
      await lease.release();
    },
  };
}

/** How many grants this process holds a lease for. For tests. */
export function heldGrantLeases(): number {
  return held.size;
}
