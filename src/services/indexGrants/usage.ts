import { getTableClient } from '../storageClient.js';
import { dailyOperationCap, GrantRefused, requireGrantsEnabled } from './config.js';

/**
 * How many sync operations each person's grant has run today (UTC): change
 * feed pages, batch reads and batch checks. Each one is reserved here before
 * it runs and refused past the cap, so a sync copy driven by a compromised
 * index can't read one person's mail faster than a full resync needs. The
 * console shows each person their own count (grantOperationsToday).
 *
 * A reservation that can't be written refuses the operation.
 */

const TABLE = 'IndexGrantUsage';
const ATTEMPTS = 5;

interface UsageEntity { partitionKey: string; rowKey: string; count?: unknown; etag?: string }

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

function dayOf(now: number): string {
  return new Date(now).toISOString().slice(0, 10);
}

function pk(tenantId: string, ownerId: string): string {
  return `${tenantId}:${ownerId}`;
}

let tableReady = false;

async function table() {
  const client = getTableClient(TABLE);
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
export function resetUsageForTests(): void {
  tableReady = false;
}

function countOf(row: UsageEntity | null): number {
  const n = Number(row?.count ?? 0);
  // An unreadable count is treated as spent: fail closed.
  return Number.isSafeInteger(n) && n >= 0 ? n : Number.MAX_SAFE_INTEGER;
}

async function read(client: Awaited<ReturnType<typeof table>>, partition: string, day: string): Promise<UsageEntity | null> {
  try {
    return (await client.getEntity<UsageEntity>(partition, day)) as UsageEntity;
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

/** Reserve one operation for the person's grant today. Throws `cap-reached` past the cap. */
export async function reserveGrantOperation(tenantId: string, ownerId: string, now: number = Date.now()): Promise<number> {
  requireGrantsEnabled();
  const cap = dailyOperationCap();
  const partition = pk(tenantId, ownerId);
  const day = dayOf(now);
  try {
    const client = await table();
    for (let attempt = 0; attempt < ATTEMPTS; attempt++) {
      const row = await read(client, partition, day);
      const count = countOf(row);
      if (count >= cap) throw new GrantRefused('cap-reached', `the grant has run its ${cap} operations for ${day}`);
      try {
        if (row) await client.updateEntity({ partitionKey: partition, rowKey: day, count: String(count + 1) }, 'Replace', { etag: row.etag });
        else await client.createEntity({ partitionKey: partition, rowKey: day, count: '1' });
        return count + 1;
      } catch (err) {
        const s = statusOf(err);
        if (s !== 412 && s !== 409) throw err;
      }
    }
    throw new GrantRefused('try-again', 'the operation count kept changing');
  } catch (err) {
    if (err instanceof GrantRefused) throw err;
    throw new GrantRefused('record-unavailable', `the operation count could not be written: ${err instanceof Error ? err.message : String(err)}`);
  }
}

/** Operations the person's grant has run today, for their console page. */
export async function grantOperationsToday(tenantId: string, ownerId: string, now: number = Date.now()): Promise<number> {
  requireGrantsEnabled();
  const row = await read(await table(), pk(tenantId, ownerId), dayOf(now));
  return row ? countOf(row) : 0;
}
