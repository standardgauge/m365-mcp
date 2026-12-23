import { createHash, randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { GrantRefused, indexGrantsEnabled, requireGrantsEnabled } from './config.js';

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
  entry: { kind: StopKind; reason: string; source: StopSource; coversThrough: number; grantId?: string; stopId?: string },
  now: number = Date.now(),
): Promise<string> {
  requireGrantsEnabled();
  return appendStop(tenantId, ownerId, entry, now);
}

/** True for a well-formed stop id: the time it was written, then 16 hex digits. */
export function isStopId(v: string): boolean {
  return /^\d{15}_[0-9a-f]{16}$/.test(v);
}

/**
 * The stop id one request gives one person, the same on every try, so a stop
 * written by a try that failed after it is found again by the next one
 * (indexConsole/requests.ts). Built from the request's own time and a hash of
 * the request id and the person.
 */
export function stopIdFor(requestId: string, ownerId: string, requestedAtMs: number): string {
  const at = Number.isSafeInteger(requestedAtMs) && requestedAtMs >= 0 ? requestedAtMs : 0;
  return `${String(at).padStart(15, '0')}_${createHash('sha256').update(`${requestId}\n${ownerId}`).digest('hex').slice(0, 16)}`;
}

/**
 * Add an `ended` row while the feature is off, for the grants turning it off
 * ends (grantStore.endEveryGrantWhileOff). Refuses to run while it is on.
 */
export async function writeEndedWhileOff(tenantId: string, ownerId: string, entry: { reason: string; coversThrough: number; grantId?: string }, now: number = Date.now()): Promise<string> {
  if (indexGrantsEnabled()) throw new Error('only while index grants are off');
  return appendStop(tenantId, ownerId, { kind: 'ended', source: 'server', ...entry }, now);
}

async function appendStop(
  tenantId: string,
  ownerId: string,
  entry: { kind: StopKind; reason: string; source: StopSource; coversThrough: number; grantId?: string; stopId?: string },
  now: number,
): Promise<string> {
  if (!Number.isSafeInteger(entry.coversThrough) || entry.coversThrough < 0) throw new Error('coversThrough must be a non-negative integer');
  if (entry.stopId !== undefined && !isStopId(entry.stopId)) throw new Error('not a stop id');
  const stopId = entry.stopId ?? `${String(now).padStart(15, '0')}_${randomBytes(8).toString('hex')}`;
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
    // A stop id the caller chose is the same on every try: already there means an earlier try wrote it, and it stands as written.
    if (entry.stopId !== undefined && statusOf(err) === 409) return stopId;
    throw new GrantRefused('record-unavailable', `the stop could not be recorded: ${err instanceof Error ? err.message : String(err)}`);
  }
  return stopId;
}

/** Note that the index has recorded a pending stop. Adds a row; the stop row itself is never changed. */
export async function confirmStop(tenantId: string, ownerId: string, stopId: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  if (!isStopId(stopId)) throw new Error('not a stop id');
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

// ── The control partition: the suspend switch and clear holds ──
//
// Rows that cover a whole tenant, or a target the sync copy must leave alone
// for a while, are kept in this table, which the sync copy already reads
// before every read, under a partition of their own per tenant. Like every
// other row here they are appended, and never updated or deleted.
//
//  - `suspend_…`: an administrator suspended or resumed the sync copy
//    (docs/index-console.md, "Suspend and end all"). The newest decides.
//  - `hold_<request>`: a clear covering a mailbox, a site or the whole firm
//    is waiting for the index (docs/index-console.md, "Clearing"). Written
//    before the request is kept, so the sync copy stops reading the target
//    before anything is sent.
//  - `release_<request>`: the index recorded that clear. Its hold no longer
//    counts.

/** The partition the control rows are kept under. No person's mail partition starts this way. */
export function controlTarget(tenantId: string): string {
  return `control:${tenantId}`;
}

export interface SuspendState {
  suspended: boolean;
  by: string | null;
  at: string | null;
}

/** What a hold covers. A hold this build can't read covers the whole firm. */
export type HoldTarget = { kind: 'firm' } | { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };

export interface HoldEntry {
  requestId: string;
  target: HoldTarget;
  at: string;
}

export interface ControlState {
  suspend: SuspendState;
  /** Holds not yet released, oldest first. */
  holds: HoldEntry[];
}

const REQUEST_ID = /^[A-Za-z0-9_-]{8,64}$/;

interface ControlEntity { rowKey: string; suspended?: unknown; by?: unknown; at?: unknown; target?: unknown; requestId?: unknown }

async function appendControl(tenantId: string, rowKey: string, fields: Record<string, unknown>, what: string): Promise<void> {
  try {
    await ensureTable();
    await getTableClient(TABLE).createEntity({ partitionKey: controlTarget(tenantId), rowKey, ...fields });
  } catch (err) {
    // Already there: the row was written by an earlier try.
    if (statusOf(err) === 409) return;
    throw new GrantRefused('record-unavailable', `the ${what} could not be recorded: ${err instanceof Error ? err.message : String(err)}`);
  }
}

const SUSPEND_KEY = /^suspend_(\d{15})_/;

/**
 * The time part of the newest switch row's key, or -1 when there is none or
 * the rows can't be read. A write that can't read them still goes ahead: the
 * switch must work when the table is struggling, and a write in a later
 * millisecond sorts after every earlier row anyway.
 */
async function newestSuspendMs(tenantId: string): Promise<number> {
  const pk = controlTarget(tenantId);
  let newest = -1;
  try {
    await ensureTable();
    for await (const e of getTableClient(TABLE).listEntities<ControlEntity>({ queryOptions: { filter: `PartitionKey eq '${pk.replace(/'/g, "''")}'` } })) {
      const m = SUSPEND_KEY.exec((e as ControlEntity).rowKey);
      if (m) newest = Math.max(newest, Number(m[1]));
    }
  } catch {
    return -1;
  }
  return newest;
}

/**
 * Append a row that suspends or resumes the sync copy. Throws
 * GrantRefused(`record-unavailable`) when it can't be written.
 *
 * The newest row by key decides, and the key starts with the time. Two rows
 * written in the same millisecond would be ordered by their random tail, so
 * a resume straight after a suspend could lose half the time. The key's time
 * is therefore one past the newest row already there when the clock hasn't
 * moved on. `at` keeps the real time.
 */
export async function writeSuspend(tenantId: string, suspended: boolean, by: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  const keyMs = Math.max(now, (await newestSuspendMs(tenantId)) + 1);
  await appendControl(tenantId, `suspend_${String(keyMs).padStart(15, '0')}_${randomBytes(8).toString('hex')}`, {
    suspended: suspended ? 'true' : 'false',
    by,
    at: new Date(now).toISOString(),
  }, 'switch');
}

/**
 * Hold a target for a clear request: the sync copy reads nothing it covers
 * until the hold is released. Safe to repeat. Throws
 * GrantRefused(`record-unavailable`) when it can't be written.
 */
export async function writeHold(tenantId: string, requestId: string, target: HoldTarget, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  if (!REQUEST_ID.test(requestId)) throw new Error('not a request id');
  await appendControl(tenantId, `hold_${requestId}`, { requestId, target: JSON.stringify(target), at: new Date(now).toISOString() }, 'hold');
}

/** Release a clear request's hold, once the index has recorded it. Safe to repeat. */
export async function releaseHold(tenantId: string, requestId: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  if (!REQUEST_ID.test(requestId)) throw new Error('not a request id');
  await appendControl(tenantId, `release_${requestId}`, { requestId, at: new Date(now).toISOString() }, 'release');
}

function holdTargetOf(v: unknown): HoldTarget {
  if (typeof v === 'string') {
    try {
      const t = JSON.parse(v) as Record<string, unknown>;
      if (t.kind === 'mailbox' && typeof t.owner === 'string' && t.owner) return { kind: 'mailbox', owner: t.owner.toLowerCase() };
      if (t.kind === 'site' && typeof t.site === 'string' && t.site) return { kind: 'site', site: t.site };
      if (t.kind === 'firm') return { kind: 'firm' };
    } catch {
      // fall through
    }
  }
  // Unreadable: fail closed.
  return { kind: 'firm' };
}

/**
 * The tenant's control rows: the switch, and the holds still open. Throws
 * GrantRefused(`record-unavailable`) when they can't be read. A switch row
 * this build can't read counts as suspended, and a hold it can't read covers
 * everything.
 */
export async function readControl(tenantId: string): Promise<ControlState> {
  requireGrantsEnabled();
  const pk = controlTarget(tenantId);
  let newest: ControlEntity | null = null;
  const holds = new Map<string, ControlEntity>();
  const released = new Set<string>();
  try {
    await ensureTable();
    for await (const e of getTableClient(TABLE).listEntities<ControlEntity>({ queryOptions: { filter: `PartitionKey eq '${pk.replace(/'/g, "''")}'` } })) {
      const row = e as ControlEntity;
      if (row.rowKey.startsWith('suspend_')) {
        if (!newest || row.rowKey > newest.rowKey) newest = row;
      } else if (row.rowKey.startsWith('hold_')) {
        holds.set(row.rowKey.slice('hold_'.length), row);
      } else if (row.rowKey.startsWith('release_')) {
        released.add(row.rowKey.slice('release_'.length));
      }
    }
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the control rows could not be read: ${err instanceof Error ? err.message : String(err)}`);
  }
  const suspend: SuspendState = newest
    ? { suspended: newest.suspended !== 'false', by: typeof newest.by === 'string' ? newest.by : null, at: typeof newest.at === 'string' ? newest.at : null }
    : { suspended: false, by: null, at: null };
  const open: HoldEntry[] = [];
  for (const [requestId, row] of holds) {
    if (released.has(requestId)) continue;
    open.push({ requestId, target: holdTargetOf(row.target), at: typeof row.at === 'string' ? row.at : '' });
  }
  open.sort((a, b) => a.at.localeCompare(b.at));
  return { suspend, holds: open };
}

/** Whether the sync copy is suspended for the tenant. See readControl. */
export async function readSuspend(tenantId: string): Promise<SuspendState> {
  return (await readControl(tenantId)).suspend;
}

/** The first open hold covering one person's mail, or null. */
export function holdCoveringMailbox(holds: readonly HoldEntry[], ownerId: string): HoldEntry | null {
  const owner = ownerId.toLowerCase();
  return holds.find((h) => h.target.kind === 'firm' || (h.target.kind === 'mailbox' && h.target.owner === owner)) ?? null;
}

/**
 * The first open hold covering one chosen site, or null: a hold on the site
 * itself or on the whole firm. The site is matched exactly, as the console
 * keys its chosen row on it (indexConsole/chosenSites.ts).
 */
export function holdCoveringSite(holds: readonly HoldEntry[], siteId: string): HoldEntry | null {
  return holds.find((h) => h.target.kind === 'firm' || (h.target.kind === 'site' && h.target.site === siteId)) ?? null;
}
