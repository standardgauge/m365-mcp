/**
 * The sync loop's two controls, kept in table IndexSyncControl
 * (docs/index-sync.md):
 *
 *  - **The firm-wide off switch.** One row. While it says `stopped`, the loop
 *    reads nothing and calls nothing: every step reads the row first, so
 *    setting it stops the loop at its next step, not at its next restart. A
 *    row that can't be read, or says anything else, counts as stopped. The
 *    table is not in the settings snapshots, so restoring settings can't turn
 *    the loop back on.
 *  - **The full-resync cap.** A walk of a folder from the start reads all of
 *    it again. The index asks for one by handing out a folder with no cursor,
 *    and a misbehaving index could do that on every handing out. So each
 *    folder may be walked from the start at most once an hour and three times
 *    in 24 hours, the way a rebuild is capped. A fourth inside 24 hours holds
 *    the folder until an operator releases it by deleting its row, and logs
 *    an alert.
 *
 * The sync copy writes the cap rows and only reads the switch. Operators set
 * the switch, and release a held folder, in storage (docs/index-sync.md).
 */

import { createHash } from 'node:crypto';
import { getTableClient } from '../storageClient.js';

export const CONTROL_TABLE = 'IndexSyncControl';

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

let tableReady = false;

async function table() {
  const client = getTableClient(CONTROL_TABLE);
  if (!tableReady) {
    try {
      await client.createTable();
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    tableReady = true;
  }
  return client;
}

/** Test hook: forget that the table was created. */
export function resetControlForTests(): void {
  tableReady = false;
}

// ── The switch ──

export type SwitchState = 'running' | 'stopped';

/**
 * The firm-wide switch. No row means running: the loop is already off unless
 * a deployment turned it on, and the switch exists to stop it. Anything that
 * isn't a readable `running`, including a storage failure, is stopped.
 */
export async function readSwitch(): Promise<SwitchState> {
  try {
    const row = await (await table()).getEntity<{ state?: unknown }>(SWITCH_PARTITION, SWITCH_ROW);
    return row.state === 'running' ? 'running' : 'stopped';
  } catch (err) {
    return statusOf(err) === 404 ? 'running' : 'stopped';
  }
}

/** Set the switch. For operators' tooling and tests; the sync copy never calls it. */
export async function writeSwitch(state: SwitchState, by: string, now: number = Date.now()): Promise<void> {
  await (await table()).upsertEntity({ partitionKey: SWITCH_PARTITION, rowKey: SWITCH_ROW, state, by, at: new Date(now).toISOString() }, 'Replace');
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
    client = await table();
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
      console.error(`${RESYNC_HELD_MARKER}: a folder was asked to be walked from the start a fourth time in 24 hours; release it by deleting its row in ${CONTROL_TABLE}`);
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
