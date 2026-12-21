import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { logAccess } from '../auditLog.js';
import { GrantRefused, grantTenant, requireGrantsEnabled } from '../indexGrants/config.js';
import { endGrant, listGrantOwners, type EndReason } from '../indexGrants/grantStore.js';
import { confirmStop } from '../indexGrants/stopRecord.js';
import { removeChosenSites } from './chosenSites.js';
import { covers, indexConsoleCalls, type ClearKind, type ClearStatus, type IndexTarget, type Requester } from './indexCalls.js';

/**
 * Clears waiting for the index (docs/index-console.md, "Clearing").
 *
 * A clear counts only once the index has written it in its control record and
 * said so. Until then it is a waiting request here, in `IndexRequests`:
 *
 *  - it is kept before it is sent, so a crash or a restart of this server
 *    doesn't lose it;
 *  - the console shows it as **not cleared yet**;
 *  - nothing here uses the target: search leaves it out (enrolment.ts) and no
 *    opt-in covering it is sent (optIn.ts), so a late clear can't undo a newer
 *    choice;
 *  - it is sent again every minute, with the same request id, which the index
 *    answers with its first answer;
 *  - after five tries the operator is alerted, once, by a log line carrying
 *    `ALERT_MARKER` and the request id.
 *
 * Once the index answers with the entry's number, the request is accepted and
 * the console asks the index for the counts. Only a zero count makes it done.
 *
 * A stop is also this server's own: before it is sent, the grants it covers
 * are ended in this server's stop record (indexGrants/stopRecord.ts) and the
 * sites it covers are removed, so the sync copy stops reading at once,
 * whatever the index does. Those stops are confirmed when the index accepts
 * the request.
 */

const TABLE = 'IndexRequests';

/** A waiting request is sent again this long after its last try. */
export const RETRY_INTERVAL_MS = 60_000;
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
}

/** What the console shows for one clear. */
export interface ClearView {
  requestId: string;
  kind: ClearKind;
  target: IndexTarget;
  requestedAt: string;
  /** `not_cleared_yet` until the index has recorded it, `under_way` until its count is zero, then `done`. */
  state: 'not_cleared_yet' | 'under_way' | 'done';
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
  };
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
 * this server's stop record, and the chosen sites. Returns the per-person
 * stops written, to confirm once the index accepts.
 */
async function stopHere(tenantId: string, target: IndexTarget, reason: EndReason): Promise<Array<{ owner: string; stopId: string }>> {
  const owners = target.kind === 'mailbox' ? [target.owner] : target.kind === 'firm' ? await listGrantOwners(tenantId) : [];
  const stops: Array<{ owner: string; stopId: string }> = [];
  for (const owner of owners) {
    const { stopId } = await endGrant(tenantId, owner, reason);
    if (stopId) stops.push({ owner, stopId });
  }
  if (target.kind === 'site') await removeChosenSites(tenantId, target.site);
  if (target.kind === 'firm') await removeChosenSites(tenantId, null);
  return stops;
}

/**
 * Ask for a clear. `stop` is clear and stop, `rebuild` is clear and rebuild.
 * The request is kept, then sent once now; the retry loop sends it again
 * until the index records it. Returns what the console shows.
 *
 * Throws GrantRefused(`record-unavailable`) when the stop or the request
 * can't be kept here: then nothing was asked, and the caller says so.
 */
export async function requestClear(input: {
  tenantId?: string;
  kind: ClearKind;
  target: IndexTarget;
  requestedBy: Requester;
  now?: number;
}): Promise<ClearView> {
  requireGrantsEnabled();
  const tenantId = grantTenant(input.tenantId);
  const now = input.now ?? Date.now();
  const requestId = `clr_${randomBytes(18).toString('base64url')}`;

  let stops: Array<{ owner: string; stopId: string }> = [];
  if (input.kind === 'stop') {
    stops = await stopHere(tenantId, input.target, input.requestedBy.kind === 'person' ? 'opted-out' : 'admin');
  }

  try {
    const client = await table();
    for (const s of stops) {
      await client.createEntity({ partitionKey: stopsPartition(tenantId, requestId), rowKey: s.owner, stopId: s.stopId });
    }
    await client.createEntity({
      partitionKey: tenantId,
      rowKey: requestId,
      requestId,
      kind: input.kind,
      target: JSON.stringify(input.target),
      requestedBy: JSON.stringify(input.requestedBy),
      requestedAt: new Date(now).toISOString(),
      state: 'waiting',
      tries: '0',
    });
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the clear could not be kept: ${err instanceof Error ? err.message : String(err)}`);
  }
  logAccess({
    tenantId,
    userId: input.requestedBy.id,
    userEmail: '',
    operation: input.kind === 'stop' ? 'index.clear_stop' : 'index.clear_rebuild',
    resource: targetLabel(input.target),
    result: 'allowed',
    reason: `request ${requestId}`,
    source: 'http',
  });

  const sent = await sendOnce(tenantId, requestId, now);
  return toView(sent ?? (await getRequest(tenantId, requestId)));
}

function targetLabel(t: IndexTarget): string {
  return t.kind === 'mailbox' ? `mailbox:${t.owner}` : t.kind === 'site' ? `site:${t.site}` : 'firm';
}

async function getRequest(tenantId: string, requestId: string): Promise<WaitingRequest> {
  const client = await table();
  const view = viewOf((await client.getEntity<RequestEntity>(tenantId, requestId)) as RequestEntity);
  if (!view) throw new GrantRefused('record-unavailable', 'the request row could not be read');
  return view;
}

/** Confirm the stops a request wrote here, now that the index has recorded it. */
async function confirmStops(tenantId: string, requestId: string, now: number): Promise<void> {
  const client = await table();
  for await (const e of client.listEntities<RequestEntity>({ queryOptions: { filter: `PartitionKey eq ${quote(stopsPartition(tenantId, requestId))}` } })) {
    const row = e as RequestEntity;
    if (typeof row.stopId === 'string') await confirmStop(tenantId, row.rowKey, row.stopId, now);
  }
}

/**
 * Send one waiting request to the index, once. Accepted only when the index
 * answers with the entry's number and doesn't say the entry is unfinished.
 * Anything else leaves it waiting, counts the try, and alerts after five.
 */
async function sendOnce(tenantId: string, requestId: string, now: number): Promise<WaitingRequest | null> {
  const req = await getRequest(tenantId, requestId);
  if (req.state !== 'waiting') return req;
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
    return getRequest(tenantId, requestId);
  }

  const code = outcome.ok ? 'record_unwritten' : outcome.code;
  const fields: Record<string, unknown> = { tries: String(tries), lastTryAt: new Date(now).toISOString(), lastCode: code };
  if (outcome.ok) {
    // The index answered, and couldn't write the entry: keep its clear id and counts for the console.
    fields.clearId = outcome.value.clearId;
    fields.countBefore = String(outcome.value.countBefore);
    fields.backupExpiresAt = outcome.value.backupExpiresAt ?? '';
    fields.indexState = outcome.value.state;
  }
  if (tries >= ALERT_AFTER_TRIES && !req.alertedAt) {
    fields.alertedAt = new Date(now).toISOString();
    // The operator's alert. It names the request and the kind of target, so a restore of this server can say which clears to repeat.
    console.error(`[indexConsole] ${ALERT_MARKER} after ${tries} tries: request=${requestId} kind=${req.kind} target=${req.target.kind} last=${code}`);
  }
  await patch(tenantId, requestId, fields);
  return getRequest(tenantId, requestId);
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
  try {
    requests = (await readAll(tenantId)).requests;
  } catch (err) {
    console.error('[indexConsole] waiting clears could not be read:', err instanceof Error ? err.message : String(err));
    return 0;
  }
  for (const r of requests.reverse()) {
    if (r.state !== 'waiting') continue;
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

function toView(r: WaitingRequest): ClearView {
  let state: ClearView['state'] = 'not_cleared_yet';
  if (r.state === 'accepted') state = r.indexState === 'done' && r.countAfter === 0 ? 'done' : 'under_way';
  return {
    requestId: r.requestId,
    kind: r.kind,
    target: r.target,
    requestedAt: r.requestedAt,
    state,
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
export async function clearView(tenantIdIn: string | undefined, requestId: string): Promise<ClearView | null> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  let req: WaitingRequest;
  try {
    req = await getRequest(tenantId, requestId);
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
  if (req.state === 'accepted' && req.clearId && toView(req).state !== 'done') {
    const outcome = await indexConsoleCalls().clearStatus(req.clearId);
    if (outcome.ok) {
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

/** The clears the console lists: those covering `target`, or every one when it is null. */
export async function clearViews(tenantIdIn: string | undefined, target: IndexTarget | null): Promise<ClearView[]> {
  const requests = await listRequests(tenantIdIn);
  return requests.filter((r) => target === null || covers(r.target, target) || covers(target, r.target)).map(toView);
}
