/**
 * The tripwire: before every sync cycle, the sync copy tries to open a site,
 * a mailbox and a OneDrive that are set aside and never granted.
 *
 * Under `Sites.Selected` alone Graph refuses all three with 403. If any one
 * opens, the identity holds more than it should, whatever the permission is
 * called: another site grant, a tenant-wide app role, or mail access through
 * Exchange. The sync copy then stops every chosen-site read, writes the trip
 * down so a restart doesn't forget it, and logs an alert. Only an
 * administrator clears it (docs/index-sites.md, "When the tripwire trips").
 *
 * It asks Graph what the identity can open. It never reads the identity's
 * token: Microsoft says the contents of a token issued for another resource
 * can change without notice, so a check built on the `roles` claim would
 * either stop for good or quietly stop seeing.
 *
 * Anything other than 403 for a set-aside item is not a pass. A 404 means the
 * item is gone and the tripwire tests nothing; a throttle, a 5xx or a network
 * failure means it didn't run. Either way the cycle doesn't run, so a tripwire
 * that has stopped working stops sync instead of looking like a pass.
 */

import { GraphError } from '@microsoft/microsoft-graph-client';
import { getTableClient } from '../storageClient.js';
import { encodeGraphId } from '../opaqueId.js';
import { logAccess } from '../auditLog.js';
import { SiteRefused, siteTenant, type TripwireTargets } from './config.js';
import type { GraphLike } from './siteGraph.js';

const TABLE = 'IndexSiteTripwire';
const ROW = 'state';

export type TripwireTarget = 'site' | 'mailbox' | 'onedrive';

export type TripwireResult =
  | { kind: 'passed' }
  | { kind: 'tripped'; opened: TripwireTarget[] }
  | { kind: 'unavailable'; detail: string };

interface StateEntity {
  partitionKey: string;
  rowKey: string;
  tripped?: string;
  trippedAt?: string;
  opened?: string;
  lastPassAt?: string;
}

function statusOf(err: unknown): number | undefined {
  if (err instanceof GraphError) return err.statusCode;
  return (err as { statusCode?: number } | null)?.statusCode;
}

let tableReady = false;
/** Set the moment a trip is seen, so this process stops even if the record can't be written. */
let trippedInProcess = false;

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

/** Test hook: forget the table and the in-process latch, as a fresh process would. */
export function resetTripwireForTests(): void {
  tableReady = false;
  trippedInProcess = false;
}

async function readState(tenant: string): Promise<StateEntity | null> {
  const client = await table();
  try {
    return await client.getEntity<StateEntity>(tenant, ROW);
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

/**
 * Refuse with `tripped` when the tripwire has opened something, in this
 * process or in the record, and with `record-unavailable` when the record
 * can't be read. Checked before every cycle and every read.
 */
export async function assertNotTripped(tenantId?: string): Promise<void> {
  if (trippedInProcess) throw new SiteRefused('tripped', 'the tripwire opened something set aside; every read is stopped');
  let state: StateEntity | null;
  try {
    state = await readState(siteTenant(tenantId));
  } catch {
    throw new SiteRefused('record-unavailable', 'the tripwire record could not be read');
  }
  if (state?.tripped === 'true') {
    trippedInProcess = true;
    throw new SiteRefused('tripped', `the tripwire opened ${state.opened ?? 'something set aside'} at ${state.trippedAt ?? 'an unknown time'}; every read is stopped`);
  }
}

/** One probe: 403 is the pass, a success is a trip, anything else means the tripwire didn't run. */
async function probe(graph: GraphLike, target: TripwireTarget, path: string): Promise<'refused' | 'opened' | string> {
  try {
    const req = graph.api(path);
    await (target === 'mailbox' ? req.top(1).select('id') : req.select('id')).get();
    return 'opened';
  } catch (err) {
    const status = statusOf(err);
    if (status === 403) return 'refused';
    if (status === 404) return `the set-aside ${target} was not found (404), so it tests nothing`;
    return `the ${target} probe failed (${status ?? 'no status'})`;
  }
}

/** Try the three set-aside items with the identity's unrestricted client. Reads nothing else. */
export async function probeSetAside(graph: GraphLike, targets: TripwireTargets): Promise<TripwireResult> {
  const results = await Promise.all([
    probe(graph, 'site', `/sites/${encodeGraphId(targets.siteId, 'siteId')}`),
    probe(graph, 'mailbox', `/users/${encodeGraphId(targets.mailboxUserId, 'userId')}/messages`),
    probe(graph, 'onedrive', `/users/${encodeGraphId(targets.oneDriveUserId, 'userId')}/drive`),
  ]);
  const names: TripwireTarget[] = ['site', 'mailbox', 'onedrive'];
  const opened = names.filter((_, i) => results.at(i) === 'opened');
  if (opened.length > 0) return { kind: 'tripped', opened };
  const failure = results.find((r) => r !== 'refused');
  if (failure) return { kind: 'unavailable', detail: failure };
  return { kind: 'passed' };
}

/**
 * Run the tripwire and act on it. Returns when it passed; throws SiteRefused
 * otherwise. A trip latches this process at once, then is written down and
 * alerted; a failure to write it down still stops this process.
 */
export async function runTripwire(graph: GraphLike, targets: TripwireTargets, now: number, tenantId?: string): Promise<void> {
  const tenant = siteTenant(tenantId);
  const result = await probeSetAside(graph, targets);
  if (result.kind === 'tripped') {
    trippedInProcess = true;
    const opened = result.opened.join(', ');
    console.error(`[siteIndex] ALERT site identity tripwire opened: ${opened}. The identity holds more than Sites.Selected on the chosen sites; every chosen-site read is stopped.`);
    logAccess({ tenantId: tenant, userId: 'site-identity', userEmail: '', operation: 'index.site_tripwire', resource: opened, result: 'denied', reason: 'tripwire opened a set-aside item', source: 'sync' });
    try {
      const client = await table();
      await client.upsertEntity({ partitionKey: tenant, rowKey: ROW, tripped: 'true', trippedAt: new Date(now).toISOString(), opened }, 'Merge');
    } catch (err) {
      console.error('[siteIndex] ALERT the tripwire could not record the trip; this process stays stopped:', err instanceof Error ? err.message : err);
    }
    throw new SiteRefused('tripped', `the tripwire opened ${opened}`);
  }
  if (result.kind === 'unavailable') {
    console.error(`[siteIndex] ALERT site identity tripwire could not run: ${result.detail}. No chosen site is read until it does.`);
    throw new SiteRefused('tripwire-unavailable', result.detail);
  }
  try {
    const client = await table();
    await client.upsertEntity({ partitionKey: tenant, rowKey: ROW, lastPassAt: new Date(now).toISOString() }, 'Merge');
  } catch {
    throw new SiteRefused('record-unavailable', 'the tripwire pass could not be recorded');
  }
  // The liveness signal: an alert on this line's absence notices a tripwire
  // that has stopped running (docs/index-sites.md).
  console.log('[siteIndex] site identity tripwire passed');
}
