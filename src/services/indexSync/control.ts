/**
 * The sync loop's two controls, each in a table of its own
 * (docs/index-sync.md):
 *
 *  - **The firm-wide off switch,** in table IndexSyncControl. One row. While
 *    it says `stopped`, the loop
 *    reads nothing and calls nothing: every step reads the row first, so
 *    setting it stops the loop at its next step, not at its next restart. A
 *    row that can't be read, or says anything else, counts as stopped. The
 *    table is not in the settings snapshots, so restoring settings can't turn
 *    the loop back on.
 *  - **The full-resync cap,** in table IndexSyncResyncCap. A walk of a folder from the start reads all of
 *    it again. The index asks for one by handing out a folder with no cursor,
 *    and a misbehaving index could do that on every handing out. So each
 *    folder may be walked from the start at most once an hour and three times
 *    in 24 hours, the way a rebuild is capped. A fourth inside 24 hours holds
 *    the folder until an operator releases it by deleting its row, and logs
 *    an alert.
 *
 * The sync copy writes the cap rows and only reads the switch. The two are in
 * separate tables so that holds in storage, not just in this file: the sync
 * copy's storage identity has Contributor on the cap table and only Reader on
 * the switch table (infra/sync-tables.json), so the workload the switch stops
 * can't delete or overwrite it, and in sync mode storageClient.ts refuses a
 * write to a read-only table before it is sent. Operators set the switch, and
 * release a held folder, in storage (docs/index-sync.md).
 */

import { createHash } from 'node:crypto';
import { getTableClient } from '../storageClient.js';
import { isSyncMode } from '../syncTables.js';

/** The firm-wide switch. Read-only to the sync copy. */
export const SWITCH_TABLE = 'IndexSyncControl';
/** The full-resync cap's rows, which the sync copy writes. */
export const RESYNC_CAP_TABLE = 'IndexSyncResyncCap';

const SWITCH_PARTITION = 'switch';
const SWITCH_ROW = 'firm';

/** Walks from the start a folder may have, and how far apart. */
export const FULL_WALKS_PER_DAY = 3;
export const FULL_WALK_SPACING_MS = 60 * 60 * 1000;
const DAY_MS = 24 * 60 * 60 * 1000;

/** The log line an operator alerts on when a folder is held. */
export const RESYNC_HELD_MARKER = 'ALERT index full resync held';

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

const tablesReady = new Set<string>();

async function table(name: string) {
  const client = getTableClient(name);
  if (!tablesReady.has(name)) {
    try {
      await client.createTable();
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    tablesReady.add(name);
  }
  return client;
}

/** Test hook: forget that the tables were created. */
export function resetControlForTests(): void {
  tablesReady.clear();
}

// ── The switch ──

export type SwitchState = 'running' | 'stopped';

/**
 * The firm-wide switch. No row means running: the loop is already off unless
 * a deployment turned it on, and the switch exists to stop it. Anything that
 * isn't a readable `running`, including a storage failure or a missing table,
 * is stopped.
 */
export async function readSwitch(): Promise<SwitchState> {
  try {
    const row = await (await table(SWITCH_TABLE)).getEntity<{ state?: unknown }>(SWITCH_PARTITION, SWITCH_ROW);
    return row.state === 'running' ? 'running' : 'stopped';
  } catch (err) {
    // A missing table is also a 404, but only a missing row is the "never set" case.
    const missingTable = (err as { code?: unknown } | null)?.code === 'TableNotFound';
    return statusOf(err) === 404 && !missingTable ? 'running' : 'stopped';
  }
}

/**
 * Set the switch. For operators' tooling and tests. Refused in the sync copy,
 * which is what the switch stops; its storage identity can only read the
 * table anyway.
 */
export async function writeSwitch(state: SwitchState, by: string, now: number = Date.now()): Promise<void> {
  if (isSyncMode()) throw new Error(`The sync copy may not set its own switch: ${SWITCH_TABLE} is read-only to it`);
  await (await table(SWITCH_TABLE)).upsertEntity({ partitionKey: SWITCH_PARTITION, rowKey: SWITCH_ROW, state, by, at: new Date(now).toISOString() }, 'Replace');
}

// ── The full-resync cap ──

export interface WalkScope {
  /** The partition, as the index names it: `mailbox:{owner}` or `site:{site}`. */
  partition: string;
  /** The folder or drive, as the sync loop keys it. */
  source: string;
}

interface CapRow {
  walks?: unknown;
  held?: unknown;
  etag?: string;
}

/** Row keys can't hold `/`, `\`, `#` or `?`, and folder ids may; a digest names the source instead. */
function rowKeyOf(scope: WalkScope): string {
  return createHash('sha256').update(scope.source).digest('base64url');
}

function partitionKeyOf(scope: WalkScope): string {
  return `walk:${createHash('sha256').update(scope.partition).digest('base64url')}`;
}

function walksOf(row: CapRow | null, now: number): number[] {
  if (!row || typeof row.walks !== 'string') return [];
  try {
    const parsed = JSON.parse(row.walks) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.filter((t): t is number => typeof t === 'number' && Number.isFinite(t) && t > now - DAY_MS && t <= now + FULL_WALK_SPACING_MS);
  } catch {
    return [];
  }
}

export type WalkVerdict = 'allowed' | 'wait' | 'held';

/**
 * Ask to walk a folder from the start now. `allowed` records the walk;
 * `wait` means one ran within the hour; `held` means the folder has had its
 * three in 24 hours and waits for an operator. A failure to read or write the
 * row is `wait`: the walk is never started without being counted.
 */
export async function claimFullWalk(scope: WalkScope, now: number = Date.now()): Promise<WalkVerdict> {
  let client;
  let row: CapRow | null = null;
  try {
    client = await table(RESYNC_CAP_TABLE);
    row = await client.getEntity<CapRow>(partitionKeyOf(scope), rowKeyOf(scope));
  } catch (err) {
    if (statusOf(err) !== 404 || !client) return 'wait';
  }
  // A row this build can't read holds the folder: fail closed.
  if (row && row.held !== undefined && row.held !== false) return 'held';
  const walks = walksOf(row, now);
  if (walks.some((t) => now - t < FULL_WALK_SPACING_MS)) return 'wait';
  const entity = { partitionKey: partitionKeyOf(scope), rowKey: rowKeyOf(scope) };
  try {
    if (walks.length >= FULL_WALKS_PER_DAY) {
      const held = { ...entity, walks: JSON.stringify(walks), held: true, heldAt: new Date(now).toISOString() };
      if (row?.etag) await client.updateEntity(held, 'Replace', { etag: row.etag });
      else await client.createEntity(held);
      console.error(`${RESYNC_HELD_MARKER}: a folder was asked to be walked from the start a fourth time in 24 hours; release it by deleting its row in ${RESYNC_CAP_TABLE}`);
      return 'held';
    }
    const next = { ...entity, walks: JSON.stringify([...walks, now]), held: false };
    if (row?.etag) await client.updateEntity(next, 'Replace', { etag: row.etag });
    else await client.createEntity(next);
    return 'allowed';
  } catch {
    // 409 or 412: another worker counted a walk for this folder at the same moment.
    return 'wait';
  }
}
