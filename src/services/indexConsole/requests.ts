import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { logAccess } from '../auditLog.js';
import { GrantRefused, grantTenant, requireGrantsEnabled } from '../indexGrants/config.js';
import { endGrant, listGrantOwners, type EndReason } from '../indexGrants/grantStore.js';
import { confirmStop, readControl, releaseHold, stopIdFor, writeHold } from '../indexGrants/stopRecord.js';
import { removeChosenSites } from './chosenSites.js';
import { covers, indexConsoleCalls, type ClearKind, type ClearStatus, type IndexTarget, type Requester } from './indexCalls.js';

/**
 * Clears waiting for the index (docs/index-console.md, "Clearing").
 *
 * A clear counts only once the index has written it in its control record and
 * said so. Until then it is a waiting request here, in `IndexRequests`:
 *
 *  - a hold on the target goes into this server's stop record first, and the
 *    sync copy reads nothing the hold covers (grantUse.ts) until the index
 *    has recorded the clear;
 *  - the request is kept before it is sent, so a crash or a restart of this
 *    server doesn't lose it;
 *  - the console shows it as **not cleared yet**;
 *  - nothing here uses the target: search leaves it out (enrolment.ts) and no
 *    opt-in covering it is sent (optIn.ts), so a late clear can't undo a newer
 *    choice;
 *  - it is sent again every minute, with the same request id, which the index
 *    answers with its first answer;
 *  - after five tries the operator is alerted, once, by a log line carrying
 *    `ALERT_MARKER` and the request id.
 *
 * Once the index answers with the entry's number, the request is accepted,
 * its hold is released, and the console asks the index for the counts. Only a
 * zero count makes it done.
 *
 * A stop is also this server's own: before it is sent, the grants it covers
 * are ended in this server's stop record (indexGrants/stopRecord.ts) and the
 * sites it covers are removed, so the sync copy stops reading at once,
 * whatever the index does. That happens only after the request is kept, so a
 * stop that fails part way is finished by the next try rather than lost. The
 * stops are confirmed when the index accepts the request.
 */

const TABLE = 'IndexRequests';

/** A waiting request is sent again this long after its last try. */
export const RETRY_INTERVAL_MS = 60_000;
/** A hold with no request behind it, from a request that couldn't be kept, is released after this long. */
export const ORPHAN_HOLD_MS = 2 * RETRY_INTERVAL_MS;
/** The operator is alerted once a request has been tried this many times without the index recording it. */
export const ALERT_AFTER_TRIES = 5;
export const ALERT_MARKER = 'ALERT clear not recorded by the index';

export interface WaitingRequest {
  requestId: string;
  kind: ClearKind;
  target: IndexTarget;
  requestedBy: Requester;
  requestedAt: string;
  /** `waiting` until the index has recorded it; then `accepted`. */
  state: 'waiting' | 'accepted';
  /** For a stop: whether the grants and sites it covers have been ended here. Always true for a rebuild. */
  stoppedHere: boolean;
  tries: number;
  lastTryAt: string | null;
  /** The last refusal or failure code, while waiting. */
  lastCode: string | null;
  alertedAt: string | null;
  clearId: string | null;
  record: number | null;
  countBefore: number | null;
  countAfter: number | null;
  backupExpiresAt: string | null;
  /** The index's own state for an accepted clear. */
  indexState: ClearStatus['state'] | null;
  /** When the index was last asked for this accepted clear's counts, so the console asks for each in turn. */
  refreshedAt: string | null;
  /**
   * For a webhook rebuild joined to a later slot (indexChanges/rebuildCap.ts):
   * not sent before this time. The target is held meanwhile, as for any
   * waiting request.
   */
  notBefore: string | null;
}

/** What the console shows for one clear. */
export interface ClearView {
  requestId: string;
  kind: ClearKind;
  target: IndexTarget;
  requestedAt: string;
  /**
   * `joined` while a webhook rebuild waits for its slot, `not_cleared_yet`
   * until the index has recorded it, `under_way` until its count is zero,
   * then `done`.
   */
  state: 'joined' | 'not_cleared_yet' | 'under_way' | 'done';
  /** For `joined`: when the slot is, and the rebuild will be sent. */
  slotAt: string | null;
  tries: number;
  lastCode: string | null;
  countBefore: number | null;
  countAfter: number | null;
  backupExpiresAt: string | null;
}

interface RequestEntity {
  partitionKey: string;
  rowKey: string;
  etag?: string;
  [k: string]: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

function quote(v: string): string {
  return `'${v.replace(/'/g, "''")}'`;
}

/** The partition the per-person stops of one request are kept under, so they can be confirmed when it is accepted. */
function stopsPartition(tenantId: string, requestId: string): string {
  return `stops:${tenantId}:${requestId}`;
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
export function resetRequestsForTests(): void {
  tableReady = false;
}

function parseJson<T>(v: unknown): T | null {
  if (typeof v !== 'string') return null;
  try {
    return JSON.parse(v) as T;
  } catch {
    return null;
  }
}

function num(v: unknown): number | null {
  if (v === undefined || v === null || v === '') return null;
  const n = Number(v);
  return Number.isSafeInteger(n) ? n : null;
}

function str(v: unknown): string | null {
  return typeof v === 'string' && v !== '' ? v : null;
}

function viewOf(e: RequestEntity): WaitingRequest | null {
  const target = parseJson<IndexTarget>(e.target);
  const requestedBy = parseJson<Requester>(e.requestedBy);
  if (!target || !requestedBy || (e.kind !== 'stop' && e.kind !== 'rebuild') || typeof e.requestId !== 'string') return null;
  const indexState = e.indexState === 'in_progress' || e.indexState === 'done' || e.indexState === 'unfinished' ? e.indexState : null;
  return {
    requestId: e.requestId,
    kind: e.kind,
    target,
    requestedBy,
    requestedAt: String(e.requestedAt ?? ''),
    state: e.state === 'accepted' ? 'accepted' : 'waiting',
    stoppedHere: e.kind === 'rebuild' || e.stoppedHere === 'true',
    tries: num(e.tries) ?? 0,
    lastTryAt: str(e.lastTryAt),
    lastCode: str(e.lastCode),
    alertedAt: str(e.alertedAt),
    clearId: str(e.clearId),
    record: num(e.record),
    countBefore: num(e.countBefore),
    countAfter: num(e.countAfter),
    backupExpiresAt: str(e.backupExpiresAt),
    indexState,
    refreshedAt: str(e.refreshedAt),
    notBefore: str(e.notBefore),
  };
}

/** A row that voids its request id (letGo): no request is or can be kept under it. */
function isVoid(e: RequestEntity): boolean {
  return e.state === 'void' && e.kind === undefined;
}

/**
 * Void request id \`requestId\`, then let go of its hold. The void is a row
 * under the request's own key, created only where no row is, so it and the
 * request exclude each other: once it is written no try can keep a request
 * under the id, and while a request is kept under it it can't be written.
 * That is what lets a hold be released while a retry of the same id may be
 * keeping its request: of the two writes, one lands. Returns true when the id
 * is void (now or before) and its hold has been let go, false when a request
 * is kept under it, which then holds the target. Throws when that can't be
 * told or the release can't be written; the hold then stays, which is safe.
 */
async function letGo(tenantId: string, requestId: string, now: number): Promise<boolean> {
  const client = await table();
  try {
    await client.createEntity({ partitionKey: tenantId, rowKey: requestId, requestId, state: 'void', voidedAt: new Date(now).toISOString() });
  } catch (err) {
    if (statusOf(err) !== 409) throw err;
    if (!isVoid((await client.getEntity<RequestEntity>(tenantId, requestId)) as RequestEntity)) return false;
  }
  await releaseHold(tenantId, requestId, now);
  return true;
}

/**
 * Every request for the tenant, newest first. A row this build can't read is
 * kept out of the list and treated by `isHeld` as covering everything.
 */
async function readAll(tenantId: string): Promise<{ requests: WaitingRequest[]; unreadable: boolean }> {
  const client = await table();
  const requests: WaitingRequest[] = [];
  let unreadable = false;
  for await (const e of client.listEntities<RequestEntity>({ queryOptions: { filter: `PartitionKey eq ${quote(tenantId)}` } })) {
    if (isVoid(e as RequestEntity)) continue;
    const view = viewOf(e as RequestEntity);
    if (view) requests.push(view);
    else unreadable = true;
  }
  requests.sort((a, b) => b.requestedAt.localeCompare(a.requestedAt));
  return { requests, unreadable };
}

export async function listRequests(tenantIdIn?: string): Promise<WaitingRequest[]> {
  requireGrantsEnabled();
  return (await readAll(grantTenant(tenantIdIn))).requests;
}

/**
 * True when a request still waiting for the index covers `target`. While one
 * does, nothing here uses the target and no opt-in for it is sent. When the
 * requests can't be read, everything counts as held.
 */
export async function isHeld(tenantIdIn: string | undefined, target: IndexTarget): Promise<boolean> {
  requireGrantsEnabled();
  try {
    const { requests, unreadable } = await readAll(grantTenant(tenantIdIn));
    return unreadable || requests.some((r) => r.state === 'waiting' && covers(r.target, target));
  } catch {
    return true;
  }
}

/** Everything a waiting request covers, for search: the targets held, and whether the whole firm is. */
export async function heldTargets(tenantIdIn?: string): Promise<{ firm: boolean; targets: IndexTarget[] }> {
  requireGrantsEnabled();
  try {
    const { requests, unreadable } = await readAll(grantTenant(tenantIdIn));
    const waiting = requests.filter((r) => r.state === 'waiting');
    return { firm: unreadable || waiting.some((r) => r.target.kind === 'firm'), targets: waiting.map((r) => r.target) };
  } catch {
    return { firm: true, targets: [] };
  }
}

async function patch(tenantId: string, requestId: string, fields: Record<string, unknown>): Promise<void> {
  const client = await table();
  await client.updateEntity({ partitionKey: tenantId, rowKey: requestId, ...fields }, 'Merge');
}

/**
 * End what a stop covers on this side, before anything is sent: the grants in
 * this server's stop record, and the chosen sites. Each per-person stop is
 * noted under the request before it is written, under an id the request fixes,
 * to confirm once the index accepts. Safe to run again after a failure part
 * way: what was ended stays ended, what wasn't is ended now, and a stop an
 * earlier try wrote is found under the same id rather than written again.
 */
async function stopHere(tenantId: string, req: WaitingRequest): Promise<void> {
  const target = req.target;
  const reason: EndReason = req.requestedBy.kind === 'person' ? 'opted-out' : req.requestedBy.kind === 'system' ? 'webhook' : 'admin';
  const owners = target.kind === 'mailbox' ? [target.owner] : target.kind === 'firm' ? await listGrantOwners(tenantId) : [];
  const client = await table();
  const requestedAtMs = Date.parse(req.requestedAt);
  for (const owner of owners) {
    // The stop's id is fixed by the request and the person, and noted under
    // the request before the stop is written. A try that fails anywhere after
    // this leaves a note the next try finds again, so the stop it wrote is
    // confirmed when the index accepts, rather than left pending for good.
    const stopId = stopIdFor(req.requestId, owner, requestedAtMs);
    try {
      await client.createEntity({ partitionKey: stopsPartition(tenantId, req.requestId), rowKey: `${owner}_${stopId}`, owner, stopId });
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    await endGrant(tenantId, owner, reason, { stopId });
  }
  if (target.kind === 'site') await removeChosenSites(tenantId, target.site);
  if (target.kind === 'firm') await removeChosenSites(tenantId, null);
  await patch(tenantId, req.requestId, { stoppedHere: 'true' });
}

/**
 * Ask for a clear. `stop` is clear and stop, `rebuild` is clear and rebuild.
 * The request is kept, then sent once now; the retry loop sends it again
 * until the index records it. Returns what the console shows.
 *
 * With `notBefore` later than now, it is kept and held but not sent until
 * then: a webhook rebuild joined to a later slot. `requestId` fixes the
 * request's id, which the webhook noted before the request was kept, so a
 * call that loses its answer and tries again finds the same request. Calls
 * joined to one slot share the id; when two of them both find no request and
 * race to keep it, the one that loses finds the other's and answers it as its
 * own, releasing nothing. Throws GrantRefused(`try-again`) when whether it is
 * kept can't be told; nothing is released, and the id is still good. After
 * `record-unavailable` its hold may have been released, and the id must not
 * be used again: a hold is let go only once its id is voided, and a voided id
 * is refused `released`. When the id is kept for another clear, that one is
 * left as it is.
 *
 * Throws GrantRefused(`record-unavailable`) when the hold or the request
 * can't be kept here: then nothing was ended or asked, and the caller says
 * so. Once the request is kept, a failure ending a stop's grants or sending it
 * leaves it waiting, and the retry loop finishes it.
 */
export async function requestClear(input: {
  tenantId?: string;
  kind: ClearKind;
  target: IndexTarget;
  requestedBy: Requester;
  now?: number;
  notBefore?: number;
  requestId?: string;
}): Promise<ClearView> {
  requireGrantsEnabled();
  const tenantId = grantTenant(input.tenantId);
  const now = input.now ?? Date.now();
  const requestId = input.requestId ?? newClearRequestId();
  const notBefore = input.notBefore !== undefined && input.notBefore > now ? new Date(input.notBefore).toISOString() : '';
  if (input.requestId !== undefined) {
    // Kept by an earlier try of the same call, or by another call joined to
    // the same slot: answer what it is now. Anything but "no such request"
    // stops here, before anything is written, so the id stays good for the
    // next try. An id voided when its hold was let go is refused \`released\`.
    const kept = await keptAlready(tenantId, requestId, input);
    if (kept) return toView(kept);
  }

  // The hold first: from here the sync copy reads nothing the clear covers.
  await writeHold(tenantId, requestId, input.target, now);

  // Then the request, before anything is ended or sent, so whatever follows
  // can be finished by the next try.
  try {
    const client = await table();
    await client.createEntity({
      partitionKey: tenantId,
      rowKey: requestId,
      requestId,
      kind: input.kind,
      target: JSON.stringify(input.target),
      requestedBy: JSON.stringify(input.requestedBy),
      requestedAt: new Date(now).toISOString(),
      state: 'waiting',
      stoppedHere: input.kind === 'stop' ? 'false' : 'true',
      tries: '0',
      notBefore,
    });
  } catch (err) {
    // A fixed id is shared by every call joined to one rebuild slot, so the row
    // may have been kept by another of them between the read above and this
    // write: that is the clear this call asked for, kept, and its hold is the
    // other call's too. Only when the row is known not to be there was nothing
    // asked under the id. A 409 says it is there whatever the id, and any other
    // failed write may still have been stored, so it is read either way. Not
    // known, the hold stays, and the retry loop deals with it (releaseOrphanHolds).
    const kept = await keptAlready(tenantId, requestId, input, statusOf(err) === 409);
    if (kept && statusOf(err) === 409) return toView(kept);
    if (!kept) {
      // Proven not stored: nothing was asked. The id is voided before its hold is let go, so no try can keep a
      // request under it afterwards. If a request turns up under it first, that request holds the target.
      const voided = await letGo(tenantId, requestId, now).catch(() => null);
      if (voided === false) {
        const late = await keptAlready(tenantId, requestId, input, true);
        if (late) return toView(late);
      }
      throw new GrantRefused('record-unavailable', `the clear could not be kept: ${err instanceof Error ? err.message : String(err)}`);
    }
    // Stored, its answer lost: it goes on as kept.
  }
  logAccess({
    tenantId,
    userId: input.requestedBy.id,
    userEmail: '',
    operation: input.kind === 'stop' ? 'index.clear_stop' : 'index.clear_rebuild',
    resource: targetLabel(input.target),
    result: 'allowed',
    reason: `request ${requestId}${input.requestedBy.kind === 'system' ? ` from system ${input.requestedBy.id}` : ''}${notBefore ? `, joined to the slot at ${notBefore}` : ''}`,
    source: 'http',
  });

  let sent: WaitingRequest | null = null;
  if (!notBefore) {
    try {
      sent = await sendOnce(tenantId, requestId, now);
    } catch (err) {
      console.error(`[indexConsole] clear ${requestId} kept, not yet sent:`, err instanceof Error ? err.message : String(err));
    }
  }
  try {
    return toView(sent ?? (await getRequest(tenantId, requestId)));
  } catch {
    // Kept, and can't be read back just now: it is waiting.
    return toView({
      requestId, kind: input.kind, target: input.target, requestedBy: input.requestedBy, requestedAt: new Date(now).toISOString(),
      state: 'waiting', stoppedHere: input.kind !== 'stop', tries: 0, lastTryAt: null, lastCode: null, alertedAt: null,
      clearId: null, record: null, countBefore: null, countAfter: null, backupExpiresAt: null, indexState: null, refreshedAt: null,
      notBefore: notBefore || null,
    });
  }
}

/**
 * The request already kept under `requestId`, or null when there is none.
 * One kept for another kind of clear or another target is not this call's:
 * GrantRefused(`record-unavailable`), and nothing of it is touched. When the
 * row can't be read, or is known to exist (`exists`) and doesn't read back,
 * GrantRefused(`try-again`): nothing is released, and the id stays good.
 */
async function keptAlready(
  tenantId: string,
  requestId: string,
  input: { kind: ClearKind; target: IndexTarget },
  exists = false,
): Promise<WaitingRequest | null> {
  let kept: WaitingRequest;
  try {
    kept = await getRequest(tenantId, requestId);
  } catch (err) {
    if (statusOf(err) === 404 && !exists) return null;
    if (err instanceof GrantRefused && err.reason === 'released') throw err;
    throw new GrantRefused('try-again', 'the clear could not be read');
  }
  if (kept.kind !== input.kind || !covers(kept.target, input.target) || !covers(input.target, kept.target)) {
    throw new GrantRefused('record-unavailable', `request ${requestId} is kept for a different clear`);
  }
  return kept;
}

/** A new clear request id. */
export function newClearRequestId(): string {
  return `clr_${randomBytes(18).toString('base64url')}`;
}

function targetLabel(t: IndexTarget): string {
  return t.kind === 'mailbox' ? `mailbox:${t.owner}` : t.kind === 'site' ? `site:${t.site}` : 'firm';
}

export async function getRequest(tenantId: string, requestId: string): Promise<WaitingRequest> {
  const client = await table();
  const row = (await client.getEntity<RequestEntity>(tenantId, requestId)) as RequestEntity;
  if (isVoid(row)) throw new GrantRefused('released', 'this request id was let go without a clear kept under it');
  const view = viewOf(row);
  if (!view) throw new GrantRefused('record-unavailable', 'the request row could not be read');
  return view;
}

/** Confirm the stops a request wrote here, now that the index has recorded it. */
async function confirmStops(tenantId: string, requestId: string, now: number): Promise<void> {
  const client = await table();
  for await (const e of client.listEntities<RequestEntity>({ queryOptions: { filter: `PartitionKey eq ${quote(stopsPartition(tenantId, requestId))}` } })) {
    const row = e as RequestEntity;
    if (typeof row.stopId === 'string' && typeof row.owner === 'string') await confirmStop(tenantId, row.owner, row.stopId, now);
  }
}

/**
 * Send one waiting request to the index, once. A stop whose grants and sites
 * aren't all ended here yet is finished first, and isn't sent until they are.
 * Accepted only when the index answers with the entry's number and doesn't
 * say the entry is unfinished; then its hold is released. Anything else
 * leaves it waiting, counts the try, and alerts after five.
 */
async function sendOnce(tenantId: string, requestId: string, now: number): Promise<WaitingRequest | null> {
  const req = await getRequest(tenantId, requestId);
  if (req.state !== 'waiting') return req;
  if (req.notBefore && now < Date.parse(req.notBefore)) return req;
  if (!req.stoppedHere) {
    try {
      await stopHere(tenantId, req);
    } catch (err) {
      console.error(`[indexConsole] clear ${requestId}: the stop could not be finished here:`, err instanceof Error ? err.message : String(err));
      await noteFailedTry(tenantId, req, 'stop_not_kept', now);
      return getRequest(tenantId, requestId);
    }
  }
  const calls = indexConsoleCalls();
  const body = { requestId: req.requestId, target: req.target, requestedBy: req.requestedBy };
  const outcome = req.kind === 'stop' ? await calls.stop(body) : await calls.clear(body);
  const tries = req.tries + 1;

  if (outcome.ok && outcome.value.record !== null && outcome.value.state !== 'unfinished') {
    const v = outcome.value;
    await confirmStops(tenantId, requestId, now);
    await patch(tenantId, requestId, {
      state: 'accepted',
      tries: String(tries),
      lastTryAt: new Date(now).toISOString(),
      lastCode: '',
      clearId: v.clearId,
      record: String(v.record),
      countBefore: String(v.countBefore),
      countAfter: v.countAfter === null ? '' : String(v.countAfter),
      backupExpiresAt: v.backupExpiresAt ?? '',
      indexState: v.state,
    });
    // If this fails, the retry loop releases it (releaseOrphanHolds); until then the target stays held, which is safe.
    await releaseHold(tenantId, requestId, now).catch((err: unknown) => {
      console.error(`[indexConsole] clear ${requestId}: hold not released yet:`, err instanceof Error ? err.message : String(err));
    });
    return getRequest(tenantId, requestId);
  }

  const code = outcome.ok ? 'record_unwritten' : outcome.code;
  const extra: Record<string, unknown> = {};
  if (outcome.ok) {
    // The index answered, and couldn't write the entry: keep its clear id and counts for the console.
    extra.clearId = outcome.value.clearId;
    extra.countBefore = String(outcome.value.countBefore);
    extra.backupExpiresAt = outcome.value.backupExpiresAt ?? '';
    extra.indexState = outcome.value.state;
  }
  await noteFailedTry(tenantId, req, code, now, extra);
  return getRequest(tenantId, requestId);
}

/** Count a try that didn't get the request recorded, and alert once after five. */
async function noteFailedTry(tenantId: string, req: WaitingRequest, code: string, now: number, extra: Record<string, unknown> = {}): Promise<void> {
  const requestId = req.requestId;
  const tries = req.tries + 1;
  const fields: Record<string, unknown> = { tries: String(tries), lastTryAt: new Date(now).toISOString(), lastCode: code, ...extra };
  if (tries >= ALERT_AFTER_TRIES && !req.alertedAt) {
    fields.alertedAt = new Date(now).toISOString();
    // The operator's alert. It names the request and the kind of target, so a restore of this server can say which clears to repeat.
    console.error(`[indexConsole] ${ALERT_MARKER} after ${tries} tries: request=${requestId} kind=${req.kind} target=${req.target.kind} last=${code}`);
  }
  await patch(tenantId, requestId, fields);
}

/**
 * Release holds that no waiting request stands behind: one whose request the
 * index has recorded but whose release couldn't be written, and one whose
 * request couldn't be kept at all (older than ORPHAN_HOLD_MS, and only once
 * its id is voided, so a request being kept under it now either lands first
 * and keeps the hold or is refused). Nothing is released while any request
 * row can't be read.
 */
async function releaseOrphanHolds(tenantId: string, requests: readonly WaitingRequest[], unreadable: boolean, now: number): Promise<void> {
  if (unreadable) return;
  const byId = new Map(requests.map((r) => [r.requestId, r]));
  for (const hold of (await readControl(tenantId)).holds) {
    const req = byId.get(hold.requestId);
    if (req) {
      if (req.state === 'accepted') await releaseHold(tenantId, hold.requestId, now);
    } else if (now - (Date.parse(hold.at) || now) >= ORPHAN_HOLD_MS) {
      // No request in the list read above, but one may be being kept under the id right now: only
      // voiding the id first makes letting its hold go safe (letGo). A request kept first keeps its hold.
      await letGo(tenantId, hold.requestId, now);
    }
  }
}

/**
 * Send every request still waiting whose last try is at least a minute old.
 * Called by the retry loop. Never throws: a request that can't be sent stays
 * waiting for the next round.
 */
export async function retryWaiting(tenantIdIn?: string, now: number = Date.now()): Promise<number> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  let sent = 0;
  let requests: WaitingRequest[];
  let unreadable: boolean;
  try {
    ({ requests, unreadable } = await readAll(tenantId));
  } catch (err) {
    console.error('[indexConsole] waiting clears could not be read:', err instanceof Error ? err.message : String(err));
    return 0;
  }
  try {
    await releaseOrphanHolds(tenantId, requests, unreadable, now);
  } catch (err) {
    console.error('[indexConsole] holds could not be swept:', err instanceof Error ? err.message : String(err));
  }
  for (const r of [...requests].reverse()) {
    if (r.state !== 'waiting') continue;
    if (r.notBefore && now < Date.parse(r.notBefore)) continue;
    if (r.lastTryAt && now - Date.parse(r.lastTryAt) < RETRY_INTERVAL_MS) continue;
    try {
      await sendOnce(tenantId, r.requestId, now);
      sent++;
    } catch (err) {
      console.error(`[indexConsole] clear ${r.requestId} could not be sent:`, err instanceof Error ? err.message : String(err));
    }
  }
  return sent;
}

export function toView(r: WaitingRequest): ClearView {
  // A joined rebuild shows as joined until the index has written its entry, then as any other.
  let state: ClearView['state'] = r.notBefore ? 'joined' : 'not_cleared_yet';
  if (r.state === 'accepted') state = r.indexState === 'done' && r.countAfter === 0 ? 'done' : 'under_way';
  return {
    requestId: r.requestId,
    kind: r.kind,
    target: r.target,
    requestedAt: r.requestedAt,
    state,
    slotAt: state === 'joined' ? r.notBefore : null,
    tries: r.tries,
    lastCode: r.state === 'waiting' ? r.lastCode : null,
    countBefore: r.countBefore,
    countAfter: r.countAfter,
    backupExpiresAt: r.backupExpiresAt,
  };
}

/**
 * One clear as the console shows it. For an accepted clear that isn't done
 * yet, the index is asked for the counts now; if it can't answer, the last
 * counts it gave are shown.
 */
export async function clearView(tenantIdIn: string | undefined, requestId: string, now: number = Date.now()): Promise<ClearView | null> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  let req: WaitingRequest;
  try {
    req = await getRequest(tenantId, requestId);
  } catch (err) {
    if (statusOf(err) === 404 || (err instanceof GrantRefused && err.reason === 'released')) return null;
    throw err;
  }
  if (req.state === 'accepted' && req.clearId && toView(req).state !== 'done') {
    // Noted before asking, so a clear the index can't answer for still takes its turn and goes to the back of the list.
    await patch(tenantId, requestId, { refreshedAt: new Date(now).toISOString() }).catch(() => undefined);
    const outcome = await indexConsoleCalls().clearStatus({ clearId: req.clearId, requestId: req.requestId });
    // The answer is bound to this clear and this request (indexCalls.ts); it must also be the same kind of clear of the same target.
    if (outcome.ok && outcome.value.kind === req.kind && covers(outcome.value.target, req.target) && covers(req.target, outcome.value.target)) {
      const v = outcome.value;
      await patch(tenantId, requestId, {
        countBefore: String(v.countBefore),
        countAfter: v.countAfter === null ? '' : String(v.countAfter),
        backupExpiresAt: v.backupExpiresAt ?? '',
        indexState: v.state,
      });
      req = await getRequest(tenantId, requestId);
    }
  }
  return toView(req);
}

/** At most this many accepted clears are refreshed from the index each time the console lists them. */
export const REFRESH_PER_LIST = 10;

/**
 * The clears the console lists: those covering `target`, or every one when it
 * is null, newest first. Accepted clears that aren't done yet are refreshed
 * from the index (clearView), at most REFRESH_PER_LIST of them each time, so
 * the list moves from under way to done with its after-count and backup
 * expiry without opening each clear. They take turns: the ones asked about
 * longest ago (never, first) go first, and each is noted when asked, so every
 * clear under way is reached however many there are. One the index can't
 * answer for shows its last counts.
 */
export async function clearViews(tenantIdIn: string | undefined, target: IndexTarget | null, now: number = Date.now()): Promise<ClearView[]> {
  const requests = (await listRequests(tenantIdIn)).filter((r) => target === null || covers(r.target, target) || covers(target, r.target));
  const turn = new Set(
    requests
      .filter((r) => toView(r).state === 'under_way' && r.clearId)
      .sort((a, b) => (a.refreshedAt ?? '').localeCompare(b.refreshedAt ?? '') || a.requestedAt.localeCompare(b.requestedAt))
      .slice(0, REFRESH_PER_LIST)
      .map((r) => r.requestId),
  );
  const views: ClearView[] = [];
  for (const r of requests) {
    const view = toView(r);
    views.push(turn.has(r.requestId) ? ((await clearView(tenantIdIn, r.requestId, now).catch(() => null)) ?? view) : view);
  }
  return views;
}
