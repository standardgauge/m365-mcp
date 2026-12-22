import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';

/**
 * Asks to check items now (docs/index-changes.md, "check"), in table
 * `IndexCheckAsks`.
 *
 * The webhook lands on the copy that answers people, and the index takes
 * `check_now` only from the sync copy, so the answering copy keeps each ask
 * here and the sync copy sends it (indexSync/checkNow.ts). One row is one
 * `check_now` call: one partition, and up to 200 items in it or none for the
 * whole partition. The answering copy splits an ask into rows before it keeps
 * them, so a row sent again is the same request.
 *
 * A row is `waiting` until the sync copy settles it:
 *
 *  - `marked`: the index took it, with how many items it marked;
 *  - `dropped`: the index refused it for good;
 *  - `skipped`: no live grant for the partition, so nothing was sent.
 *
 * A row refused as try again stays waiting and is sent again, the same
 * request, before the sync copy next asks what is due.
 *
 * One sender at a time. Every sync worker, in every replica of the sync
 * copy, reads the same waiting rows, so a sender claims a row before it
 * calls check_now (claimCheckAsk): it writes its own token and a claim
 * expiry against the ETag it read the row with, and of two senders that
 * read the same row one claim lands and the other is refused 412 and sends
 * nothing. A sender settles only a row that still carries its own token
 * (settleCheckAsk), so a sender whose claim was taken over writes nothing.
 * A claim past ASK_CLAIM_MS is stale, its sender taken to have died, and the
 * next sender may take the row over.
 *
 * The answering copy
 * alerts the operator once when a row has waited longer than
 * STALE_ASK_MS (alertStaleAsks), since that means the sync copy isn't
 * draining them.
 *
 * Rows hold ids only: item ids, folder or drive ids, partitions.
 */

// The same shapes as the sync loop's (indexSync/writer.ts), named here so the
// answering copy's routes never load the sync loop's code.
export type PartitionRef = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };
export type SourceRef = { kind: 'mail_folder'; folderId: string } | { kind: 'drive'; driveId: string };
export interface ItemRef { source: SourceRef; itemId: string }

export const CHECK_ASK_TABLE = 'IndexCheckAsks';
/** Most items one row, and one check_now call, names: the contract's LIMITS.checkNowItems. */
export const CHECK_NOW_ITEMS = 200;
/**
 * How long a sender's claim on a row holds. Well past one check_now call,
 * which the sync copy gives up on after 30 seconds, so a live sender never
 * loses its row; a claim older than this was left by a sender that died.
 */
export const ASK_CLAIM_MS = 5 * 60_000;
/** How many times a claimed row's write, lost to another write, is read and tried again. */
const WRITE_ATTEMPTS = 3;
/** A row waiting longer than this alerts the operator. */
export const STALE_ASK_MS = 15 * 60_000;
export const STALE_ASK_MARKER = 'ALERT index check not sent';
/** One string property holds at most 32K characters; longer item lists are spread over several. */
const PART_CHARS = 30_000;
const MAX_PARTS = 30;

export interface CheckAsk {
  askId: string;
  changeId: string;
  partition: PartitionRef;
  /** Null asks about every item the partition holds. */
  items: ItemRef[] | null;
  createdAt: string;
  state: 'waiting' | 'marked' | 'dropped' | 'skipped';
  marked: number | null;
  lastCode: string | null;
  tries: number;
  alertedAt: string | null;
  /** The sender holding the row and until when, or null when none has claimed it. */
  claim: { token: string; until: number } | null;
  /** The ETag the row was read with: a claim lands only against it. */
  etag: string;
}

/** One target a `check` names: an item, or a whole mailbox or site. */
export type CheckTarget = { kind: 'item'; partition: PartitionRef; source: SourceRef; itemId: string } | { kind: 'partition'; partition: PartitionRef };

function partitionKeyOf(p: PartitionRef): string {
  return p.kind === 'mailbox' ? `mailbox:${p.owner}` : `site:${p.site}`;
}

function sourceKeyOf(s: SourceRef): string {
  return s.kind === 'mail_folder' ? `mail_folder:${s.folderId}` : `drive:${s.driveId}`;
}

/**
 * Turn what a call names into check_now calls: one per partition asked about
 * whole, otherwise the partition's items, each once, in calls of at most
 * CHECK_NOW_ITEMS. A partition asked about whole carries no item list, even
 * if items in it were named too. Order follows the first mention.
 */
export function planCheckAsks(targets: readonly CheckTarget[]): Array<{ partition: PartitionRef; items: ItemRef[] | null }> {
  const order: string[] = [];
  const whole = new Set<string>();
  const parts = new Map<string, PartitionRef>();
  const items = new Map<string, Map<string, ItemRef>>();
  for (const t of targets) {
    const key = partitionKeyOf(t.partition);
    if (!parts.has(key)) {
      parts.set(key, t.partition);
      order.push(key);
    }
    if (t.kind === 'partition') {
      whole.add(key);
      continue;
    }
    let list = items.get(key);
    if (!list) items.set(key, (list = new Map()));
    const id = `${sourceKeyOf(t.source)}|${t.itemId}`;
    if (!list.has(id)) list.set(id, { source: t.source, itemId: t.itemId });
  }
  const out: Array<{ partition: PartitionRef; items: ItemRef[] | null }> = [];
  for (const key of order) {
    const partition = parts.get(key) as PartitionRef;
    if (whole.has(key)) {
      out.push({ partition, items: null });
      continue;
    }
    const list = [...(items.get(key)?.values() ?? [])];
    for (let i = 0; i < list.length; i += CHECK_NOW_ITEMS) out.push({ partition, items: list.slice(i, i + CHECK_NOW_ITEMS) });
  }
  return out;
}

interface AskEntity {
  partitionKey: string;
  rowKey: string;
  etag?: string;
  [k: string]: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

let tableReady = false;

async function table() {
  const client = getTableClient(CHECK_ASK_TABLE);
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

export function resetCheckAsksForTests(): void {
  tableReady = false;
}

function quote(v: string): string {
  return `'${v.replace(/'/g, "''")}'`;
}

function splitItems(items: ItemRef[] | null): Record<string, string> {
  if (items === null) return { itemParts: '0' };
  const json = JSON.stringify(items);
  const out: Record<string, string> = {};
  let n = 0;
  for (let i = 0; i < json.length; i += PART_CHARS) out[`items${n++}`] = json.slice(i, i + PART_CHARS);
  if (n > MAX_PARTS) throw new Error('the item list is too long for one row');
  out.itemParts = String(n);
  return out;
}

function joinItems(e: AskEntity): ItemRef[] | null | undefined {
  const n = Number(e.itemParts);
  if (!Number.isSafeInteger(n) || n < 0 || n > MAX_PARTS) return undefined;
  if (n === 0) return null;
  let json = '';
  for (let i = 0; i < n; i++) {
    const part = e[`items${i}`];
    if (typeof part !== 'string') return undefined;
    json += part;
  }
  try {
    const parsed = JSON.parse(json) as unknown;
    return Array.isArray(parsed) && parsed.length >= 1 && parsed.length <= CHECK_NOW_ITEMS ? (parsed as ItemRef[]) : undefined;
  } catch {
    return undefined;
  }
}

function viewOf(e: AskEntity): CheckAsk | null {
  let partition: PartitionRef;
  try {
    partition = JSON.parse(String(e.partition)) as PartitionRef;
  } catch {
    return null;
  }
  if (!partition || (partition.kind !== 'mailbox' && partition.kind !== 'site')) return null;
  const items = joinItems(e);
  if (items === undefined || typeof e.changeId !== 'string') return null;
  const state = e.state === 'marked' || e.state === 'dropped' || e.state === 'skipped' ? e.state : e.state === 'waiting' ? 'waiting' : null;
  if (!state) return null;
  const marked = Number(e.marked);
  const until = Date.parse(String(e.claimedUntil ?? ''));
  return {
    askId: e.rowKey,
    changeId: e.changeId,
    partition,
    items,
    createdAt: String(e.createdAt ?? ''),
    state,
    marked: e.marked !== undefined && e.marked !== '' && Number.isSafeInteger(marked) ? marked : null,
    lastCode: typeof e.lastCode === 'string' && e.lastCode !== '' ? e.lastCode : null,
    tries: Number.isSafeInteger(Number(e.tries)) ? Number(e.tries) : 0,
    alertedAt: typeof e.alertedAt === 'string' && e.alertedAt !== '' ? e.alertedAt : null,
    claim: typeof e.claimToken === 'string' && e.claimToken !== '' && Number.isFinite(until) ? { token: e.claimToken, until } : null,
    etag: String(e.etag ?? ''),
  };
}

/** The row id of a change's ask `index`: in the order planCheckAsks gave them. */
export function askIdFor(changeId: string, index: number): string {
  return `${changeId}_${String(index).padStart(3, '0')}`;
}

/** Keep a change's asks, each as one waiting row. Answering copy. Throws when one can't be kept. */
export async function keepCheckAsks(tenantId: string, changeId: string, asks: ReadonlyArray<{ partition: PartitionRef; items: ItemRef[] | null }>, now: number = Date.now()): Promise<void> {
  const client = await table();
  const at = new Date(now).toISOString();
  for (const [i, ask] of asks.entries()) {
    const entity: AskEntity = {
      partitionKey: tenantId,
      rowKey: askIdFor(changeId, i),
      changeId,
      partition: JSON.stringify(ask.partition),
      ...splitItems(ask.items),
      createdAt: at,
      state: 'waiting',
      tries: '0',
    };
    try {
      await client.createEntity(entity);
    } catch (err) {
      // Kept by an earlier try of the same change.
      if (statusOf(err) !== 409) throw err;
    }
  }
}

/** A change's asks, in order. */
export async function checkAsksFor(tenantId: string, changeId: string): Promise<CheckAsk[]> {
  const out: CheckAsk[] = [];
  for await (const e of (await table()).listEntities<AskEntity>({ queryOptions: { filter: `PartitionKey eq ${quote(tenantId)} and changeId eq ${quote(changeId)}` } })) {
    const v = viewOf(e as AskEntity);
    if (v) out.push(v);
  }
  return out.sort((a, b) => a.askId.localeCompare(b.askId));
}

/**
 * Every waiting ask, oldest first, at most `limit`. A row this build can't
 * read is left out. With `sendableAt`, a row another sender holds a live
 * claim on at that time is left out too.
 */
export async function waitingCheckAsks(tenantId: string, limit: number, sendableAt?: number): Promise<CheckAsk[]> {
  const out: CheckAsk[] = [];
  for await (const e of (await table()).listEntities<AskEntity>({ queryOptions: { filter: `PartitionKey eq ${quote(tenantId)} and state eq 'waiting'` } })) {
    const v = viewOf(e as AskEntity);
    if (v && (sendableAt === undefined || !claimLive(v, sendableAt))) out.push(v);
  }
  return out.sort((a, b) => a.createdAt.localeCompare(b.createdAt) || a.askId.localeCompare(b.askId)).slice(0, limit);
}

function claimLive(ask: CheckAsk, now: number): boolean {
  return ask.claim !== null && now < ask.claim.until;
}

export function newAskClaimToken(): string {
  return randomBytes(16).toString('base64url');
}

/**
 * Claim a waiting ask for one sender, against the ETag it was read with.
 * True when this sender now holds it and alone may send and settle it.
 * False when it was settled or claimed since it was read, or another
 * sender's claim is still live: nothing is to be sent then. A stale claim
 * is taken over. Throws when the row can't be written for another reason.
 */
export async function claimCheckAsk(tenantId: string, ask: CheckAsk, token: string, now: number = Date.now()): Promise<boolean> {
  if (ask.state !== 'waiting' || claimLive(ask, now)) return false;
  try {
    await (await table()).updateEntity(
      { partitionKey: tenantId, rowKey: ask.askId, claimToken: token, claimedUntil: new Date(now + ASK_CLAIM_MS).toISOString() },
      'Merge',
      { etag: ask.etag },
    );
    return true;
  } catch (err) {
    // Written since it was read: another sender claimed or settled it. Gone: nothing to send.
    if (statusOf(err) === 412 || statusOf(err) === 404) return false;
    throw err;
  }
}

/**
 * Merge `fields` into an ask while `token` still holds it, clearing the claim.
 * True when it landed; false when the row is gone, settled, or held by
 * another sender, and nothing was written.
 */
async function writeOwned(tenantId: string, askId: string, token: string, fields: (row: CheckAsk) => Record<string, unknown>): Promise<boolean> {
  const client = await table();
  for (let attempt = 0; attempt < WRITE_ATTEMPTS; attempt++) {
    let row: CheckAsk | null;
    try {
      row = viewOf((await client.getEntity<AskEntity>(tenantId, askId)) as AskEntity);
    } catch (err) {
      if (statusOf(err) === 404) return false;
      throw err;
    }
    if (!row || row.state !== 'waiting' || row.claim?.token !== token) return false;
    try {
      await client.updateEntity({ partitionKey: tenantId, rowKey: askId, ...fields(row), claimToken: '', claimedUntil: '' }, 'Merge', { etag: row.etag });
      return true;
    } catch (err) {
      // Written since it was read (an alert noted, or the claim taken over): read it again.
      if (statusOf(err) === 412) continue;
      throw err;
    }
  }
  return false;
}

export type AskSettlement = { state: 'marked'; marked: number } | { state: 'dropped'; code: string } | { state: 'skipped' } | { state: 'waiting'; code: string };

/**
 * Record what the sync copy did with an ask it holds the claim on, and let
 * the claim go. `waiting` counts a try and keeps it for the next sender.
 * True when it was recorded; false, writing nothing, when the claim is no
 * longer this sender's.
 */
export async function settleCheckAsk(tenantId: string, askId: string, token: string, outcome: AskSettlement): Promise<boolean> {
  return writeOwned(tenantId, askId, token, (row) => {
    const fields: Record<string, unknown> = { state: outcome.state, tries: String(row.tries + 1) };
    if (outcome.state === 'marked') fields.marked = String(outcome.marked);
    if (outcome.state === 'dropped' || outcome.state === 'waiting') fields.lastCode = outcome.code;
    return fields;
  });
}

/** Let a claimed ask go without sending it or counting a try, for the next step to take. */
export async function releaseCheckAsk(tenantId: string, askId: string, token: string): Promise<boolean> {
  return writeOwned(tenantId, askId, token, () => ({}));
}

/**
 * Alert the operator once for each ask waiting longer than STALE_ASK_MS:
 * the sync copy isn't sending them, or the index keeps refusing them as try
 * again. Answering copy, from its minute's round. Never throws.
 */
export async function alertStaleAsks(tenantId: string, now: number = Date.now()): Promise<number> {
  let alerted = 0;
  try {
    const client = await table();
    for (const ask of await waitingCheckAsks(tenantId, 1000)) {
      if (ask.alertedAt || now - Date.parse(ask.createdAt) < STALE_ASK_MS) continue;
      console.error(`[indexChanges] ${STALE_ASK_MARKER}: ask=${ask.askId} partition=${ask.partition.kind} tries=${ask.tries} last=${ask.lastCode ?? 'none'}; the sync copy has not sent it`);
      await client.updateEntity({ partitionKey: tenantId, rowKey: ask.askId, alertedAt: new Date(now).toISOString() }, 'Merge');
      alerted++;
    }
  } catch (err) {
    console.error('[indexChanges] waiting checks could not be read:', err instanceof Error ? err.message : String(err));
  }
  return alerted;
}
