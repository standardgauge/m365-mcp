import { getTableClient } from '../storageClient.js';
import { requireGrantsEnabled } from './config.js';

/**
 * A person's count of today's sync operations, read-only, for their console
 * page (threat review C9: each person sees how much of their mail was read).
 *
 * Kept apart from usage.ts, which reserves operations for the sync copy, so a
 * route can show the count without reaching the code that spends it
 * (src/__tests__/indexGrantsNoSurface.test.ts).
 */

export const USAGE_TABLE = 'IndexGrantUsage';

export function usageDay(now: number): string {
  return new Date(now).toISOString().slice(0, 10);
}

export function usagePartition(tenantId: string, ownerId: string): string {
  return `${tenantId}:${ownerId}`;
}

/** An unreadable count is treated as spent: fail closed. */
export function usageCountOf(row: { count?: unknown } | null): number {
  const n = Number(row?.count ?? 0);
  return Number.isSafeInteger(n) && n >= 0 ? n : Number.MAX_SAFE_INTEGER;
}

/** Operations the person's grant has run today. No table or no row is 0. */
export async function grantOperationsToday(tenantId: string, ownerId: string, now: number = Date.now()): Promise<number> {
  requireGrantsEnabled();
  try {
    return usageCountOf(await getTableClient(USAGE_TABLE).getEntity<{ count?: unknown }>(usagePartition(tenantId, ownerId), usageDay(now)));
  } catch (err) {
    if ((err as { statusCode?: number } | null)?.statusCode === 404) return 0;
    throw err;
  }
}
