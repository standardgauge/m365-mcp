import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { GrantRefused, requireGrantsEnabled } from './config.js';

/**
 * This server's own record of stopped and ended grants.
 *
 * The index keeps a record of its own and checks it on every write, but that
 * check runs after the text has reached the index, so it can't be what stops
 * a read. This one is checked by the sync copy before every read
 * (grantUse.ts), so an opt-out holds here whatever the index does.
 *
 * Append-only. Rows are created and never updated or deleted by this server;
 * a target comes back only through a new opt-in carrying a newer number. Each
 * row covers every grant whose opt-in number is at or below `coversThrough`.
 *
 * Two kinds of row:
 *  - `stop`: the person opted out, an administrator or the webhook stopped
 *    the target, or 14 days passed without a sync. The index has to hear of
 *    it. Until a matching `confirm` row is added the stop is pending, and it
 *    is still a stop.
 *  - `ended`: the grant ended in a way the index doesn't record (sign-out
 *    everywhere, expiry, Entra refusing the token, a replaced or mismatched
 *    opt-in), or the index itself reported the target stopped. Nothing to
 *    pass on.
 *
 * When the record can't be read, nothing is read through any grant.
 */

const TABLE = 'IndexGrantStops';

export type StopKind = 'stop' | 'ended';
export type StopSource = 'server' | 'index';

export interface StopEntry {
  stopId: string;
  kind: StopKind;
  reason: string;
  source: StopSource;
  coversThrough: number;
  at: string;
  confirmed: boolean;
  /** The grant this row ended, when there was one. */
  grantId: string | null;
}

interface StopEntity {
  partitionKey: string;
  rowKey: string;
  kind?: unknown;
  reason?: unknown;
  source?: unknown;
  coversThrough?: unknown;
  at?: unknown;
  stopId?: unknown;
  grantId?: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

/** The partition one person's mail grant is recorded under. */
export function stopTarget(tenantId: string, ownerId: string): string {
  return `mail:${tenantId}:${ownerId}`;
}

let tableReady = false;

async function ensureTable(): Promise<void> {
  if (tableReady) return;
  try {
    await getTableClient(TABLE).createTable();
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
  }
  tableReady = true;
}

/** Test hook: forget that the table was created, as after a storage wipe. */
export function resetStopRecordForTests(): void {
  tableReady = false;
}

/**
 * Add a row. Throws GrantRefused(`record-unavailable`) when it can't be
 * written, so a caller ending a grant never carries on as if it had.
 */
export async function writeStop(
  tenantId: string,
  ownerId: string,
  entry: { kind: StopKind; reason: string; source: StopSource; coversThrough: number; grantId?: string },
  now: number = Date.now(),
): Promise<string> {
  requireGrantsEnabled();
  if (!Number.isSafeInteger(entry.coversThrough) || entry.coversThrough < 0) throw new Error('coversThrough must be a non-negative integer');
  const stopId = `${String(now).padStart(15, '0')}_${randomBytes(8).toString('hex')}`;
  try {
    await ensureTable();
    await getTableClient(TABLE).createEntity({
      partitionKey: stopTarget(tenantId, ownerId),
      rowKey: `stop_${stopId}`,
      stopId,
      kind: entry.kind,
      reason: entry.reason,
      source: entry.source,
      coversThrough: String(entry.coversThrough),
      at: new Date(now).toISOString(),
      ...(entry.grantId ? { grantId: entry.grantId } : {}),
    });
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the stop could not be recorded: ${err instanceof Error ? err.message : String(err)}`);
  }
  return stopId;
}

/** Note that the index has recorded a pending stop. Adds a row; the stop row itself is never changed. */
export async function confirmStop(tenantId: string, ownerId: string, stopId: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  if (!/^\d{15}_[0-9a-f]{16}$/.test(stopId)) throw new Error('not a stop id');
  await ensureTable();
  try {
    await getTableClient(TABLE).createEntity({
      partitionKey: stopTarget(tenantId, ownerId),
      rowKey: `confirm_${stopId}`,
      stopId,
      at: new Date(now).toISOString(),
    });
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
  }
}

function parse(rows: StopEntity[]): StopEntry[] {
  const confirmed = new Set(rows.filter((r) => r.rowKey.startsWith('confirm_')).map((r) => String(r.stopId)));
  const out: StopEntry[] = [];
  for (const r of rows) {
    if (!r.rowKey.startsWith('stop_')) continue;
    const covers = typeof r.coversThrough === 'string' && /^\d{1,16}$/.test(r.coversThrough) ? Number(r.coversThrough) : NaN;
    // A row this build can't read covers everything: fail closed.
    out.push({
      stopId: String(r.stopId ?? ''),
      kind: r.kind === 'ended' ? 'ended' : 'stop',
      reason: typeof r.reason === 'string' ? r.reason : 'unknown',
      source: r.source === 'index' ? 'index' : 'server',
      coversThrough: Number.isSafeInteger(covers) ? covers : Number.MAX_SAFE_INTEGER,
      at: typeof r.at === 'string' ? r.at : '',
      confirmed: confirmed.has(String(r.stopId)),
      grantId: typeof r.grantId === 'string' && r.grantId ? r.grantId : null,
    });
  }
  return out;
}

/**
 * Every row for one person's mail. Throws GrantRefused(`record-unavailable`)
 * when the record can't be read: the caller reads nothing.
 */
export async function readStops(tenantId: string, ownerId: string): Promise<StopEntry[]> {
  requireGrantsEnabled();
  const pk = stopTarget(tenantId, ownerId);
  const rows: StopEntity[] = [];
  try {
    await ensureTable();
    for await (const e of getTableClient(TABLE).listEntities<StopEntity>({ queryOptions: { filter: `PartitionKey eq '${pk.replace(/'/g, "''")}'` } })) {
      rows.push(e as StopEntity);
    }
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the stop record could not be read: ${err instanceof Error ? err.message : String(err)}`);
  }
  return parse(rows);
}

/** The first row that covers an opt-in number, or null. */
export function coveringStop(stops: readonly StopEntry[], optInNumber: number): StopEntry | null {
  return stops.find((s) => s.coversThrough >= optInNumber) ?? null;
}

/** Stops the index hasn't confirmed yet. While one is pending, no new opt-in is accepted for its target. */
export function pendingStops(stops: readonly StopEntry[]): StopEntry[] {
  return stops.filter((s) => s.kind === 'stop' && !s.confirmed);
}

// ── The suspend switch ──
//
// An administrator can suspend the sync copy without ending anyone's grant
// (docs/index-console.md, "Suspend and end all"). The switch is kept in this
// table, which the sync copy already reads before every read, under a
// partition of its own per tenant. Its rows are appended like every other row
// here, and the newest decides. Nothing is updated or deleted.

/** The partition the switch's rows are kept under. No person's mail partition starts this way. */
export function controlTarget(tenantId: string): string {
  return `control:${tenantId}`;
}

export interface SuspendState {
  suspended: boolean;
  by: string | null;
  at: string | null;
}

/** Append a row that suspends or resumes the sync copy. Throws GrantRefused(`record-unavailable`) when it can't be written. */
export async function writeSuspend(tenantId: string, suspended: boolean, by: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  try {
    await ensureTable();
    await getTableClient(TABLE).createEntity({
      partitionKey: controlTarget(tenantId),
      rowKey: `suspend_${String(now).padStart(15, '0')}_${randomBytes(8).toString('hex')}`,
      suspended: suspended ? 'true' : 'false',
      by,
      at: new Date(now).toISOString(),
    });
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the switch could not be recorded: ${err instanceof Error ? err.message : String(err)}`);
  }
}

/**
 * Whether the sync copy is suspended for the tenant. The newest row decides;
 * no row means not suspended. Throws GrantRefused(`record-unavailable`) when
 * the rows can't be read, and a row this build can't read counts as
 * suspended.
 */
export async function readSuspend(tenantId: string): Promise<SuspendState> {
  requireGrantsEnabled();
  const pk = controlTarget(tenantId);
  let newest: { rowKey: string; suspended?: unknown; by?: unknown; at?: unknown } | null = null;
  try {
    await ensureTable();
    for await (const e of getTableClient(TABLE).listEntities<{ rowKey: string; suspended?: unknown; by?: unknown; at?: unknown }>({ queryOptions: { filter: `PartitionKey eq '${pk.replace(/'/g, "''")}'` } })) {
      const row = e as { rowKey: string; suspended?: unknown; by?: unknown; at?: unknown };
      if (!row.rowKey.startsWith('suspend_')) continue;
      if (!newest || row.rowKey > newest.rowKey) newest = row;
    }
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the switch could not be read: ${err instanceof Error ? err.message : String(err)}`);
  }
  if (!newest) return { suspended: false, by: null, at: null };
  return {
    suspended: newest.suspended !== 'false',
    by: typeof newest.by === 'string' ? newest.by : null,
    at: typeof newest.at === 'string' ? newest.at : null,
  };
}
