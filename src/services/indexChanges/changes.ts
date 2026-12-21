import { createHash } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { logAccess } from '../auditLog.js';
import { GrantRefused, grantTenant } from '../indexGrants/config.js';
import type { OptInTarget } from '../indexConsole/indexCalls.js';
import { clearView, getRequest, newClearRequestId, requestClear, toView, type ClearView } from '../indexConsole/requests.js';
import { checkAsksFor, keepCheckAsks, planCheckAsks, type CheckAsk, type CheckTarget, type PartitionRef, type SourceRef } from './checkAsks.js';
import { ChangeRefused, isChangeAction, MAX_CLEAR_TARGETS, MAX_TARGETS, volumeAlertPerHour, type ChangeAction } from './config.js';
import { abandonSlot, claimRebuild } from './rebuildCap.js';
import type { SystemCredential } from './systems.js';

/**
 * What the webhook does with a call another system makes
 * (docs/index-changes.md). The route authenticates the caller (auth.ts) and
 * hands the credential and the body here.
 *
 *   { "requestId": "...", "action": "check" | "rebuild" | "stop", "targets": [...] }
 *
 * A target is a person's mailbox `{ kind: 'mailbox', owner }`, a site
 * `{ kind: 'site', site }`, or, for `check` only, an item
 * `{ kind: 'item', partition, source, itemId }` named the way the index names
 * it. Never the firm.
 *
 * Every target must be inside the credential's limits, and the action one it
 * may ask, or the whole call is refused and nothing is done.
 *
 * - `rebuild` and `stop` go through the console's own clear path
 *   (indexConsole/requests.ts): the target is held first, the request is kept,
 *   and it is sent to the index, which alone takes a clear. The call succeeds
 *   only once the index has written the entry; otherwise it answers an error
 *   and the request stays waiting, retried every minute. A rebuild first takes
 *   a slot under the rebuild cap (rebuildCap.ts) and may join a later one.
 * - `check` keeps asks for the sync copy to send as check_now
 *   (checkAsks.ts, indexSync/checkNow.ts). It hides nothing; the live read
 *   already refuses anything newly blocked.
 *
 * The same request id from the same system is the same request: it does the
 * work once and answers what that work's state is now. A different body
 * under a request id already used is refused. Each call is recorded in
 * `IndexChangeRequests` under an id the caller can look up.
 */

const TABLE = 'IndexChangeRequests';
const REQUEST_ID = /^[A-Za-z0-9._:-]{8,128}$/;
const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const CHANGE_ID = /^chg_[A-Za-z0-9_-]{32}$/;
/** A call found still being worked on by another request this long after it started is taken over. */
const OPEN_TAKEOVER_MS = 2 * 60_000;
export const VOLUME_ALERT_MARKER = 'ALERT index changes unusual volume';

export type ChangeTarget = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string } | { kind: 'item'; partition: PartitionRef; source: SourceRef; itemId: string };

export interface ChangeCall {
  requestId: string;
  action: ChangeAction;
  targets: ChangeTarget[];
}

/** What one target of a rebuild or stop came to. */
export interface ClearTargetView {
  target: OptInTarget;
  state: ClearView['state'] | 'rebuild_cap';
  slotAt: string | null;
  countBefore: number | null;
  countAfter: number | null;
  backupExpiresAt: string | null;
}

/** What one check_now call of a check came to. */
export interface CheckAskView {
  partition: PartitionRef;
  /** How many items it names; null for the whole partition. */
  items: number | null;
  state: CheckAsk['state'];
  marked: number | null;
}

export interface ChangeView {
  changeId: string;
  requestId: string;
  action: ChangeAction;
  /**
   * The call as a whole. For `rebuild` and `stop`: `rebuild_cap` when any
   * target is capped, `not_cleared_yet` when any is still waiting for the
   * index, `joined` when any waits for a later slot, otherwise `under_way`
   * until every count is zero and then `done`. For `check`: `queued` while
   * any ask waits for the sync copy, then `sent`.
   */
  state: 'rebuild_cap' | 'not_cleared_yet' | 'joined' | 'under_way' | 'done' | 'queued' | 'sent';
  clears?: ClearTargetView[];
  checks?: CheckAskView[];
}

// ── Parsing ──

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

function text(v: unknown, max: number): v is string {
  return typeof v === 'string' && v.length >= 1 && v.length <= max;
}

function parsePartition(v: unknown): PartitionRef | null {
  if (!isObject(v)) return null;
  if (v.kind === 'mailbox' && typeof v.owner === 'string' && OBJECT_ID.test(v.owner.toLowerCase())) return { kind: 'mailbox', owner: v.owner.toLowerCase() };
  if (v.kind === 'site' && text(v.site, 512)) return { kind: 'site', site: v.site };
  return null;
}

function parseSource(v: unknown, partition: PartitionRef): SourceRef | null {
  if (!isObject(v)) return null;
  if (partition.kind === 'mailbox' && v.kind === 'mail_folder' && text(v.folderId, 1024)) return { kind: 'mail_folder', folderId: v.folderId };
  if (partition.kind === 'site' && v.kind === 'drive' && text(v.driveId, 1024)) return { kind: 'drive', driveId: v.driveId };
  return null;
}

/** Read a call's body. Throws ChangeRefused(`invalid_request`) saying what doesn't fit. */
export function parseChangeCall(body: unknown): ChangeCall {
  const bad = (why: string) => new ChangeRefused('invalid_request', why);
  if (!isObject(body)) throw bad('the body must be a JSON object');
  if (typeof body.requestId !== 'string' || !REQUEST_ID.test(body.requestId)) throw bad('requestId must be 8 to 128 of A-Z a-z 0-9 . _ : -');
  if (!isChangeAction(body.action)) throw bad('action must be check, rebuild or stop');
  if (!Array.isArray(body.targets) || body.targets.length === 0) throw bad('targets must name at least one mailbox, site or item');
  const max = body.action === 'check' ? MAX_TARGETS : MAX_CLEAR_TARGETS;
  if (body.targets.length > max) throw bad(`targets may name at most ${max} for ${body.action}`);
  const targets: ChangeTarget[] = [];
  for (const raw of body.targets) {
    if (!isObject(raw)) throw bad('each target must be an object');
    if (raw.kind === 'firm') throw bad('the whole firm can\'t be named here');
    if (raw.kind === 'item') {
      if (body.action !== 'check') throw bad('items can be named only for check');
      const partition = parsePartition(raw.partition);
      if (!partition) throw bad('an item\'s partition must be a mailbox (owner) or a site (site)');
      const source = parseSource(raw.source, partition);
      if (!source) throw bad('an item\'s source must be a mail_folder in a mailbox or a drive in a site');
      if (!text(raw.itemId, 1024)) throw bad('an item needs an itemId');
      targets.push({ kind: 'item', partition, source, itemId: raw.itemId });
      continue;
    }
    const p = parsePartition(raw);
    if (!p) throw bad('a target must be a mailbox (owner), a site (site) or, for check, an item');
    // A mailbox or site named twice is one clear.
    if (!targets.some((t) => t.kind === p.kind && JSON.stringify(t) === JSON.stringify(p))) targets.push(p);
  }
  return { requestId: body.requestId, action: body.action, targets };
}

function partitionOf(t: ChangeTarget): PartitionRef {
  return t.kind === 'item' ? t.partition : t;
}

/** Throws ChangeRefused unless the credential may ask this action for every target. */
export function checkLimits(system: SystemCredential, call: ChangeCall): void {
  if (!system.limits.actions.includes(call.action)) throw new ChangeRefused('action_not_allowed', `this credential may not ask ${call.action}`);
  for (const t of call.targets) {
    const p = partitionOf(t);
    const inside = p.kind === 'mailbox' ? system.limits.mailboxes === 'any' || system.limits.mailboxes.includes(p.owner) : system.limits.sites.includes(p.site);
    if (!inside) throw new ChangeRefused('outside_limits', `a ${p.kind} named is outside this credential's limits`);
  }
}

// ── The record of calls ──

interface ChangeEntity {
  partitionKey: string;
  rowKey: string;
  etag?: string;
  [k: string]: unknown;
}

/**
 * What became of one target of a rebuild or stop, noted on the call's row
 * before its clear is kept, so a retry finds the same clear: its request id,
 * and for a rebuild joined to a slot this call opened, the slot. A capped
 * target is noted as such and tried again on a retry, so a retry after an
 * administrator's release goes through.
 */
type TargetResult = { requestId: string; slotAt?: number; notBefore?: number } | { capped: true };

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

export function resetChangesForTests(): void {
  tableReady = false;
}

/** The id a call is looked up by: fixed by the system and the request id, so a retry finds it. */
export function changeIdFor(systemId: string, requestId: string): string {
  return `chg_${createHash('sha256').update(`${systemId}\n${requestId}`).digest('base64url').slice(0, 32)}`;
}

export function isChangeId(v: unknown): v is string {
  return typeof v === 'string' && CHANGE_ID.test(v);
}

function digestOf(call: ChangeCall): string {
  return createHash('sha256').update(JSON.stringify({ action: call.action, targets: call.targets })).digest('base64url');
}

function readResults(v: unknown): Array<TargetResult | null> {
  if (typeof v !== 'string') return [];
  try {
    const parsed = JSON.parse(v) as unknown;
    if (!Array.isArray(parsed)) return [];
    return parsed.map((r): TargetResult | null => {
      if (!isObject(r)) return null;
      if (r.capped === true) return { capped: true };
      if (typeof r.requestId !== 'string') return null;
      const out: TargetResult = { requestId: r.requestId };
      if (typeof r.slotAt === 'number') out.slotAt = r.slotAt;
      if (typeof r.notBefore === 'number') out.notBefore = r.notBefore;
      return out;
    });
  } catch {
    return [];
  }
}

/** Tries at writing a call's volume row before the failure is logged. */
const VOLUME_WRITE_TRIES = 3;

/**
 * Count an accepted call against its system's hour, and alert the operator
 * once that hour when a system goes past the threshold. Never throws.
 *
 * Each call writes its own row, keyed by its change id, into the partition
 * for its system and hour, so concurrent calls never contend for one counter
 * and none of them is dropped by a lost race; a retried write of the same
 * call finds its row and counts once. The call then counts the hour's rows,
 * and the call that sees more than the threshold creates the hour's `alert`
 * row: that create succeeds once, and only the caller that made it logs.
 * However a burst interleaves, the call whose row landed last sees every
 * row, so a burst over the threshold always alerts.
 */
async function noteVolume(tenantId: string, system: SystemCredential, changeId: string, now: number): Promise<void> {
  try {
    const client = await table();
    const hour = Math.floor(now / 3_600_000);
    const partitionKey = `volume:${tenantId}:${system.systemId}:${hour}`;
    for (let i = 1; ; i++) {
      try {
        await client.createEntity({ partitionKey, rowKey: `call_${changeId}`, at: new Date(now).toISOString() });
        break;
      } catch (err) {
        if (statusOf(err) === 409) break;
        if (i >= VOLUME_WRITE_TRIES) throw err;
      }
    }
    try {
      await client.getEntity(partitionKey, 'alert');
      return;
    } catch (err) {
      if (statusOf(err) !== 404) throw err;
    }
    const threshold = volumeAlertPerHour();
    let count = 0;
    for await (const e of client.listEntities<{ rowKey?: string }>({ queryOptions: { filter: `PartitionKey eq '${partitionKey.replace(/'/g, "''")}'` } })) {
      if (String(e.rowKey).startsWith('call_') && ++count > threshold) break;
    }
    if (count <= threshold) return;
    try {
      await client.createEntity({ partitionKey, rowKey: 'alert', at: new Date(now).toISOString(), count: String(count) });
    } catch (err) {
      // Another call alerted this hour already. Any other failure still alerts: a second alert beats none.
      if (statusOf(err) === 409) return;
    }
    console.error(`[indexChanges] ${VOLUME_ALERT_MARKER}: system=${system.systemId} (${system.name}) made more than ${threshold} calls this hour`);
  } catch (err) {
    console.error('[indexChanges] call volume could not be counted:', err instanceof Error ? err.message : String(err));
  }
}

// ── Doing it ──

/**
 * Take a call: record it, then do it, once. Answers its view. Throws
 * ChangeRefused for `request_id_reused`, for `unavailable` when the call
 * can't be recorded, a clear can't be kept, or another request is working on
 * it right now, and for anything the targets or limits refuse.
 */
export async function takeChange(system: SystemCredential, call: ChangeCall, now: number = Date.now()): Promise<ChangeView> {
  checkLimits(system, call);
  const tenantId = grantTenant();
  const changeId = changeIdFor(system.systemId, call.requestId);
  const digest = digestOf(call);
  const client = await table();

  let prior: Array<TargetResult | null> = [];
  try {
    await client.createEntity({
      partitionKey: tenantId,
      rowKey: changeId,
      changeId,
      systemId: system.systemId,
      requestId: call.requestId,
      action: call.action,
      digest,
      createdAt: new Date(now).toISOString(),
      state: 'open',
      results: '[]',
    });
    await noteVolume(tenantId, system, changeId, now);
  } catch (err) {
    if (statusOf(err) !== 409) throw new ChangeRefused('unavailable', 'the call could not be recorded');
    let row: ChangeEntity;
    try {
      row = (await client.getEntity<ChangeEntity>(tenantId, changeId)) as ChangeEntity;
    } catch {
      throw new ChangeRefused('unavailable', 'the call could not be read');
    }
    if (row.digest !== digest || row.systemId !== system.systemId) throw new ChangeRefused('request_id_reused', 'this request id was used for a different call');
    prior = readResults(row.results);
    const capped = prior.some((r) => r !== null && 'capped' in r);
    if (row.state === 'kept' && !capped) return viewChange(system, changeId, now);
    // Another request is working on it now: ask the caller to come back, unless that one died part way.
    if (row.state === 'open' && now - Date.parse(String(row.updatedAt ?? row.createdAt)) < OPEN_TAKEOVER_MS) {
      throw new ChangeRefused('unavailable', 'this request is being worked on; try again shortly');
    }
  }

  try {
    return await doChange(client, tenantId, changeId, system, call, prior, now);
  } catch (err) {
    // Nobody is working on it any more: a retry carries on from what was noted.
    await client.updateEntity({ partitionKey: tenantId, rowKey: changeId, state: 'retry' }, 'Merge').catch(() => undefined);
    throw err;
  }
}

async function doChange(
  client: Awaited<ReturnType<typeof table>>,
  tenantId: string,
  changeId: string,
  system: SystemCredential,
  call: ChangeCall,
  prior: Array<TargetResult | null>,
  now: number,
): Promise<ChangeView> {
  logAccess({
    tenantId,
    userId: system.systemId,
    userEmail: '',
    operation: `index.change_${call.action}`,
    resource: `${call.targets.length} target(s)`,
    result: 'allowed',
    reason: `request ${call.requestId}, change ${changeId}, system ${system.name}`,
    source: 'http',
  });

  if (call.action === 'check') {
    const asks = planCheckAsks(call.targets.map((t): CheckTarget => (t.kind === 'item' ? t : { kind: 'partition', partition: t })));
    try {
      await keepCheckAsks(tenantId, changeId, asks, now);
    } catch {
      throw new ChangeRefused('unavailable', 'the check could not be kept');
    }
    await client.updateEntity({ partitionKey: tenantId, rowKey: changeId, state: 'kept' }, 'Merge');
    return viewChange(system, changeId, now);
  }

  const results: Array<TargetResult | null> = call.targets.map((_t, i) => prior.at(i) ?? null);
  const note = async (state: 'open' | 'retry' | 'kept'): Promise<void> => {
    try {
      await client.updateEntity({ partitionKey: tenantId, rowKey: changeId, results: JSON.stringify(results), state, updatedAt: new Date(now).toISOString() }, 'Merge');
    } catch {
      throw new ChangeRefused('unavailable', 'the call could not be recorded');
    }
  };
  const requestedBy = { kind: 'system' as const, id: system.systemId };
  for (const [i, t] of call.targets.entries()) {
    const target = t as OptInTarget;
    let result = results.at(i) ?? null;
    if (result === null || 'capped' in result) {
      if (call.action === 'stop') {
        result = { requestId: newClearRequestId() };
      } else {
        let verdict;
        try {
          verdict = await claimRebuild(tenantId, target, newClearRequestId, now);
        } catch {
          throw new ChangeRefused('unavailable', 'the rebuild cap could not be read');
        }
        if (verdict.verdict === 'capped') result = { capped: true };
        else if (verdict.verdict === 'now') result = { requestId: newClearRequestId(), slotAt: verdict.slotAt };
        // A slot another call opened is joined with its time too, so whichever keeps the clear first keeps it the same way.
        else result = { requestId: verdict.requestId, slotAt: verdict.opened ? verdict.slotAt : undefined, notBefore: verdict.slotAt };
      }
      // Noted before the clear is kept, so a retry finds this clear rather than keeping a second.
      results.splice(i, 1, result);
      await note('open');
    }
    if ('capped' in result) continue;
    // Keeps the clear, or finds it kept by an earlier try or by the call that opened its slot.
    try {
      await requestClear({ tenantId, kind: call.action, target, requestedBy, now, requestId: result.requestId, notBefore: result.notBefore });
    } catch (err) {
      if (!(err instanceof GrantRefused && err.reason === 'try-again')) {
        // The clear wasn't kept and its hold was let go, so its id is spent. Give back a slot this call
        // took for it, and forget it, so a retry starts afresh.
        if (result.slotAt !== undefined) await abandonSlot(tenantId, target, result.slotAt, result.notBefore !== undefined ? result.requestId : null);
        results.splice(i, 1, null);
        await note('retry').catch(() => undefined);
      }
      throw new ChangeRefused('unavailable', 'the clear could not be kept; nothing was ended or asked for it');
    }
  }
  await note('kept');
  return viewChange(system, changeId, now);
}

/**
 * A call as its system sees it now, or throws ChangeRefused(`not_found`) when
 * there is no such call for that system. An accepted clear not done yet is
 * asked about again, as the console does.
 */
export async function viewChange(system: SystemCredential, changeId: string, now: number = Date.now()): Promise<ChangeView> {
  const tenantId = grantTenant();
  if (!isChangeId(changeId)) throw new ChangeRefused('not_found', 'no such call');
  let row: ChangeEntity;
  try {
    row = (await (await table()).getEntity<ChangeEntity>(tenantId, changeId)) as ChangeEntity;
  } catch (err) {
    if (statusOf(err) === 404) throw new ChangeRefused('not_found', 'no such call');
    throw new ChangeRefused('unavailable', 'the call could not be read');
  }
  // Another system's call is not this one's to see.
  if (row.systemId !== system.systemId || !isChangeAction(row.action)) throw new ChangeRefused('not_found', 'no such call');
  const action = row.action;
  const base = { changeId, requestId: String(row.requestId), action };

  if (action === 'check') {
    const asks = await checkAsksFor(tenantId, changeId);
    const checks = asks.map((a) => ({ partition: a.partition, items: a.items === null ? null : a.items.length, state: a.state, marked: a.marked }));
    return { ...base, state: asks.some((a) => a.state === 'waiting') ? 'queued' : 'sent', checks };
  }

  const clears: ClearTargetView[] = [];
  let capped = false;
  let unread = false;
  for (const r of readResults(row.results)) {
    if (!r) continue;
    if ('capped' in r) {
      capped = true;
      continue;
    }
    let v: ClearView | null;
    try {
      v = await clearView(tenantId, r.requestId, now);
    } catch {
      v = await getRequest(tenantId, r.requestId).then(toView).catch(() => null);
    }
    if (!v || v.target.kind === 'firm') {
      unread = true;
      continue;
    }
    clears.push({ target: v.target, state: v.state, slotAt: v.slotAt, countBefore: v.countBefore, countAfter: v.countAfter, backupExpiresAt: v.backupExpiresAt });
  }
  const states = new Set(clears.map((c) => c.state));
  let state: ChangeView['state'];
  if (capped) state = 'rebuild_cap';
  else if (unread || row.state !== 'kept' || states.has('not_cleared_yet')) state = 'not_cleared_yet';
  else if (states.has('joined')) state = 'joined';
  else state = clears.length > 0 && [...states].every((s) => s === 'done') ? 'done' : 'under_way';
  return { ...base, state, clears };
}
