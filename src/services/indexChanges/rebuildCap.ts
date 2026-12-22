import { createHash } from 'crypto';
import { getTableClient } from '../storageClient.js';
import type { IndexTarget, OptInTarget } from '../indexConsole/indexCalls.js';

/**
 * The rebuild cap for webhook rebuilds (docs/index-changes.md, "The rebuild
 * cap"), in table `IndexRebuildCap`, one row per partition.
 *
 * A partition is rebuilt through the webhook at most once an hour and three
 * times in 24 hours. This server keeps the count, because it is the only
 * thing that sends the index a clear; the index takes every clear it is sent
 * and counts nothing. Only webhook rebuilds count. Stops are never rationed.
 *
 *  - No rebuild of the partition in the last hour: this call takes a slot now.
 *  - One in the last hour: the call joins the next slot, an hour after the
 *    last. Every call before that slot joins the same one, so they share one
 *    rebuild. The caller holds the target until then.
 *  - A slot that would be the fourth in 24 hours: the partition is held,
 *    the call answers `rebuild_cap`, and so does every later call until an
 *    administrator releases it.
 *  - An administrator's rebuild from the console doesn't count, and it is the
 *    release: the partition's row is deleted and its count starts again.
 *
 * A row this build can't read holds the partition, and a write lost to
 * another replica's (412 or 409) is read again and decided again, so two calls
 * can't both take the last slot.
 *
 * A call that joins a pending slot counts itself in on the row
 * (`pendingJoins`) before it keeps anything, so the call that opened the slot
 * can tell whether anyone else is relying on it before giving it back.
 */

const TABLE = 'IndexRebuildCap';
export const REBUILDS_PER_DAY = 3;
export const REBUILD_SPACING_MS = 60 * 60_000;
const DAY_MS = 24 * 60 * 60_000;
const ATTEMPTS = 5;
export const CAP_ALERT_MARKER = 'ALERT index rebuild cap reached';

export type CapVerdict =
  /** Take a slot now; send the rebuild at once. */
  | { verdict: 'now'; slotAt: number }
  /**
   * Join the slot at `slotAt`, whose clear waits under `requestId`. `opened`
   * is true when this call opened the slot: the caller keeps the clear under
   * that id. Otherwise the clear is already kept and the call shares it.
   */
  | { verdict: 'joined'; slotAt: number; requestId: string; opened: boolean }
  | { verdict: 'capped' };

/** What `decide` sees: a join to a slot not opened yet has no clear to name. */
type Decision = { verdict: 'now'; slotAt: number } | { verdict: 'joined'; slotAt: number; requestId: string | null } | { verdict: 'capped' };

interface CapEntity {
  partitionKey: string;
  rowKey: string;
  etag?: string;
  target?: unknown;
  slots?: unknown;
  held?: unknown;
  heldAt?: unknown;
  pendingRequestId?: unknown;
  pendingAt?: unknown;
  pendingJoins?: unknown;
}

export interface CapState {
  target: OptInTarget;
  /** Times of webhook rebuilds in the last 24 hours, sent or waiting for their slot, oldest first. */
  slots: number[];
  held: boolean;
  heldAt: string | null;
  /** The clear waiting for a later slot, and when that slot is. */
  pendingRequestId: string | null;
  pendingAt: number | null;
  /** How many calls other than its opener have joined the pending slot. */
  pendingJoins: number;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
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

export function resetRebuildCapForTests(): void {
  tableReady = false;
}

function partitionName(t: OptInTarget): string {
  return t.kind === 'mailbox' ? `mailbox:${t.owner}` : `site:${t.site}`;
}

/** Site ids carry characters a row key can't, so a digest names the partition. */
function rowKeyOf(t: OptInTarget): string {
  return createHash('sha256').update(partitionName(t)).digest('base64url');
}

function readState(e: CapEntity, target: OptInTarget, now: number): CapState | null {
  let slots: number[] = [];
  if (e.slots !== undefined) {
    try {
      const parsed = JSON.parse(String(e.slots)) as unknown;
      if (!Array.isArray(parsed) || !parsed.every((n) => typeof n === 'number' && Number.isFinite(n))) return null;
      slots = (parsed as number[]).filter((n) => n > now - DAY_MS).sort((a, b) => a - b);
    } catch {
      return null;
    }
  }
  if (e.held !== undefined && typeof e.held !== 'boolean') return null;
  const pendingAt = typeof e.pendingAt === 'string' && e.pendingAt !== '' ? Date.parse(e.pendingAt) : null;
  const pendingJoins = e.pendingJoins === undefined || e.pendingJoins === '' ? 0 : Number(e.pendingJoins);
  if (!Number.isInteger(pendingJoins) || pendingJoins < 0) return null;
  return {
    target,
    slots,
    held: e.held === true,
    heldAt: typeof e.heldAt === 'string' && e.heldAt !== '' ? e.heldAt : null,
    pendingRequestId: typeof e.pendingRequestId === 'string' && e.pendingRequestId !== '' ? e.pendingRequestId : null,
    pendingAt: pendingAt !== null && !Number.isNaN(pendingAt) ? pendingAt : null,
    pendingJoins,
  };
}

/** What a rebuild of `target` asked now would get, from the row as it stands. Pure. */
export function decide(state: CapState | null, now: number): Decision {
  if (state?.held) return { verdict: 'capped' };
  const slots = state?.slots ?? [];
  if (state?.pendingRequestId && state.pendingAt !== null && state.pendingAt > now) {
    return { verdict: 'joined', slotAt: state.pendingAt, requestId: state.pendingRequestId };
  }
  const last = slots.length ? slots[slots.length - 1] : null;
  const slotAt = last !== null && now - last < REBUILD_SPACING_MS ? last + REBUILD_SPACING_MS : now;
  const inDay = slots.filter((t) => t > slotAt - DAY_MS).length;
  if (inDay >= REBUILDS_PER_DAY) return { verdict: 'capped' };
  return slotAt === now ? { verdict: 'now', slotAt } : { verdict: 'joined', slotAt, requestId: null };
}

/**
 * Ask for a rebuild slot for `target`. `makeRequestId` names the clear a new
 * joined slot will wait under; it is called only when this call opens one.
 * The slot is recorded before the caller sends or keeps anything, so a
 * rebuild is never sent uncounted. Throws when the row can't be read or
 * written after a few tries: the caller sends nothing.
 */
export async function claimRebuild(tenantId: string, target: OptInTarget, makeRequestId: () => string, now: number = Date.now()): Promise<CapVerdict> {
  const client = await table();
  const entity = { partitionKey: tenantId, rowKey: rowKeyOf(target), target: JSON.stringify(target) };
  for (let attempt = 0; attempt < ATTEMPTS; attempt++) {
    let row: CapEntity | null = null;
    try {
      row = (await client.getEntity<CapEntity>(entity.partitionKey, entity.rowKey)) as CapEntity;
    } catch (err) {
      if (statusOf(err) !== 404) throw err;
    }
    const state = row ? readState(row, target, now) : null;
    // A row that can't be read holds the partition: fail closed.
    if (row && !state) return { verdict: 'capped' };
    const decision = decide(state, now);
    if (decision.verdict === 'joined' && decision.requestId !== null) {
      // Counted in against the row as read, so the opener can't give the slot back from under this call.
      try {
        await client.updateEntity({ ...entity, pendingJoins: String((state?.pendingJoins ?? 0) + 1) }, 'Merge', { etag: row?.etag });
      } catch (err) {
        const s = statusOf(err);
        if (s === 409 || s === 412) continue;
        throw err;
      }
      return { verdict: 'joined', slotAt: decision.slotAt, requestId: decision.requestId, opened: false };
    }
    if (decision.verdict === 'capped' && state?.held) return decision;

    const slots = state?.slots ?? [];
    let next: CapEntity;
    let answer: CapVerdict;
    if (decision.verdict === 'capped') {
      next = { ...entity, slots: JSON.stringify(slots), held: true, heldAt: new Date(now).toISOString(), pendingRequestId: '', pendingAt: '', pendingJoins: '' };
      answer = decision;
    } else if (decision.verdict === 'now') {
      next = { ...entity, slots: JSON.stringify([...slots, now]), held: false, heldAt: '', pendingRequestId: '', pendingAt: '', pendingJoins: '' };
      answer = decision;
    } else {
      const requestId = makeRequestId();
      next = { ...entity, slots: JSON.stringify([...slots, decision.slotAt]), held: false, heldAt: '', pendingRequestId: requestId, pendingAt: new Date(decision.slotAt).toISOString(), pendingJoins: '0' };
      answer = { verdict: 'joined', slotAt: decision.slotAt, requestId, opened: true };
    }
    try {
      if (row?.etag) await client.updateEntity(next, 'Replace', { etag: row.etag });
      else await client.createEntity(next);
    } catch (err) {
      const s = statusOf(err);
      // Another call changed the row first: read it again and decide again.
      if (s === 409 || s === 412) continue;
      throw err;
    }
    if (answer.verdict === 'capped') {
      console.error(`${CAP_ALERT_MARKER}: a ${target.kind} was asked to rebuild a fourth time in 24 hours through the webhook; an administrator's rebuild from the console releases it`);
    }
    return answer;
  }
  throw new Error('the rebuild cap row kept changing under this call');
}

/**
 * Give back a slot this call took and then couldn't keep a clear for: the
 * rebuild was never asked, so it doesn't count, and a pending slot it opened
 * under `requestId` is no longer one to join. A pending slot is given back
 * only while it is still the pending one and no other call has joined it: a
 * call that joined may already have kept the clear, which would then go
 * uncounted. Best effort; a slot left counted errs on the side of fewer
 * rebuilds.
 */
export async function abandonSlot(tenantId: string, target: OptInTarget, slotAt: number, requestId: string | null): Promise<void> {
  try {
    const client = await table();
    const row = (await client.getEntity<CapEntity>(tenantId, rowKeyOf(target))) as CapEntity;
    const state = readState(row, target, slotAt);
    if (!state || state.held) return;
    if (requestId !== null && (state.pendingRequestId !== requestId || state.pendingJoins > 0)) return;
    const slots = [...state.slots];
    const at = slots.lastIndexOf(slotAt);
    if (at >= 0) slots.splice(at, 1);
    // Against the ETag it was read with: a call joining since then makes this a 412, and the slot stays.
    await client.updateEntity(
      { partitionKey: tenantId, rowKey: rowKeyOf(target), slots: JSON.stringify(slots), ...(requestId !== null ? { pendingRequestId: '', pendingAt: '', pendingJoins: '' } : {}) },
      'Merge',
      { etag: row.etag },
    );
  } catch {
    // Counted it stays.
  }
}

/**
 * An administrator rebuilt `target` from the console: release every partition
 * it covers, so its count starts again. A whole-firm rebuild releases every
 * partition. A clear already joined to a later slot still runs at its slot.
 */
export async function releaseRebuildCap(tenantId: string, target: IndexTarget): Promise<number> {
  const client = await table();
  let released = 0;
  if (target.kind === 'firm') {
    for await (const e of client.listEntities<CapEntity>({ queryOptions: { filter: `PartitionKey eq '${tenantId.replace(/'/g, "''")}'` } })) {
      await client.deleteEntity(e.partitionKey, e.rowKey).catch((err: unknown) => {
        if (statusOf(err) !== 404) throw err;
      });
      released++;
    }
    return released;
  }
  try {
    await client.deleteEntity(tenantId, rowKeyOf(target));
    released++;
  } catch (err) {
    if (statusOf(err) !== 404) throw err;
  }
  return released;
}

/** Every partition the cap holds, for the admin console. A row this build can't read is listed as held. */
export async function heldPartitions(tenantId: string, now: number = Date.now()): Promise<Array<{ target: OptInTarget | null; heldAt: string | null }>> {
  const client = await table();
  const out: Array<{ target: OptInTarget | null; heldAt: string | null }> = [];
  for await (const e of client.listEntities<CapEntity>({ queryOptions: { filter: `PartitionKey eq '${tenantId.replace(/'/g, "''")}'` } })) {
    const row = e as CapEntity;
    let target: OptInTarget | null = null;
    try {
      const t = JSON.parse(String(row.target)) as OptInTarget;
      if ((t.kind === 'mailbox' && typeof t.owner === 'string') || (t.kind === 'site' && typeof t.site === 'string')) target = t;
    } catch {
      target = null;
    }
    const state = target ? readState(row, target, now) : null;
    if (!state) out.push({ target, heldAt: null });
    else if (state.held) out.push({ target, heldAt: state.heldAt });
  }
  return out;
}
