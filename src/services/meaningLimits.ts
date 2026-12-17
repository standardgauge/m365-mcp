/**
 * How many meaning questions one person may ask (docs/search-by-meaning.md).
 *
 * 30 in any 10 minutes and 300 in a day, across all of a person's keys and
 * sessions. The count lives in Table Storage, one row per person, because the
 * server runs as several replicas and the request limiter in rateLimit.ts is
 * in memory and per address. Past either limit the question is answered by
 * keyword, with the reason, and the index isn't asked.
 *
 * The 10-minute window is exact: the row keeps the time of each question
 * counted in the last ten minutes (never more than 30 of them), and a
 * question is let through only when fewer than 30 fall in the ten minutes
 * before it. The day is the UTC calendar day. Nothing about the question is
 * stored, only when it was asked and how many.
 */

import type { TableClient } from '@azure/data-tables';
import { getTableClient } from './storageClient.js';

export const QUESTIONS_PER_WINDOW = 30;
export const WINDOW_MS = 10 * 60 * 1000;
export const QUESTIONS_PER_DAY = 300;

const TABLE = 'meaningQuestionCounts';
const ATTEMPTS = 5;

interface CountRow {
  partitionKey: string;
  rowKey: string;
  /** Times of the questions counted in the last ten minutes, epoch milliseconds, comma-separated. */
  recent: string;
  day: string;
  dayCount: number;
  etag?: string;
}

export type LimitVerdict = 'ok' | 'limited' | 'unavailable';

let tableReady: Promise<void> | undefined;

async function table(): Promise<TableClient> {
  const client = getTableClient(TABLE);
  tableReady ??= client.createTable().catch((err: unknown) => {
    if ((err as { statusCode?: number }).statusCode !== 409) {
      tableReady = undefined;
      throw err;
    }
  });
  await tableReady;
  return client;
}

/**
 * The questions still inside the ten minutes before `now`. A time after `now`
 * (another replica's clock running ahead) is kept: counting a question early
 * can only refuse sooner, never let one more through.
 */
function stillInWindow(row: CountRow | null, now: number): number[] {
  if (typeof row?.recent !== 'string' || row.recent === '') return [];
  return row.recent
    .split(',')
    .map(Number)
    .filter((t) => Number.isFinite(t) && t > now - WINDOW_MS);
}

/**
 * Count one question for this person, unless it would take them past a limit.
 * `limited` counts nothing. `unavailable` when the store can't be read or
 * written: the caller answers by keyword then, as it does for any limit, so a
 * storage outage can't lift the limits.
 */
export async function takeQuestion(tenantId: string, userId: string, now: number = Date.now()): Promise<LimitVerdict> {
  let client: TableClient;
  try {
    client = await table();
  } catch {
    return 'unavailable';
  }
  for (let attempt = 0; attempt < ATTEMPTS; attempt++) {
    let row: CountRow | null = null;
    try {
      row = (await client.getEntity<CountRow>(tenantId, userId)) as CountRow;
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode !== 404) return 'unavailable';
    }
    const recent = stillInWindow(row, now);
    const day = new Date(now).toISOString().slice(0, 10);
    const dayCount = row?.day === day ? row.dayCount : 0;
    if (recent.length + 1 > QUESTIONS_PER_WINDOW || dayCount + 1 > QUESTIONS_PER_DAY) return 'limited';
    const entity = { partitionKey: tenantId, rowKey: userId, recent: [...recent, now].join(','), day, dayCount: dayCount + 1 };
    try {
      if (row) await client.updateEntity(entity, 'Replace', { etag: row.etag });
      else await client.createEntity(entity);
      return 'ok';
    } catch (err) {
      const status = (err as { statusCode?: number }).statusCode;
      // Another replica counted a question for this person in between: read again.
      if (status !== 412 && status !== 409) return 'unavailable';
    }
  }
  return 'unavailable';
}

/** Test hook. */
export function __resetMeaningLimitsForTests(): void {
  tableReady = undefined;
}
