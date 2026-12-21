import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { boundColumnsAad, decryptWithKey, encryptWithKey, envelopeAad } from '../credentialCrypto.js';
import { logAccess } from '../auditLog.js';
import {
  assertSyncCopy,
  grantExpiryMs,
  grantKey,
  GrantRefused,
  grantTenant,
  isGrantLifetime,
  indexGrantsEnabled,
  requireGrantsEnabled,
  type GrantLifetime,
} from './config.js';
import { consentRefreshToken, type RedeemedConsent } from './grantRegistration.js';
import { coveringStop, pendingStops, readStops, writeEndedWhileOff, writeStop, type StopKind } from './stopRecord.js';

/**
 * The grant store: one row per opted-in person, in a table of its own, with
 * the refresh token encrypted under the grant key (MCP_INDEX_GRANT_KEY), not
 * the session store's key.
 *
 * The answering copy creates, renews and ends grants here and never uses one.
 * It seals a refresh token from a fresh consent and never decrypts a stored
 * one: only the sync copy decrypts a refresh token (loadGrantSecret), and it
 * checks that it is the sync copy before it does.
 *
 * The lifetime is anchored on the time the person last chose it: at opt-in,
 * and again each time they renew or change it while signed in to the console.
 * Nothing the sync copy does moves the anchor, so using a grant never extends
 * it. The anchor, the lifetime, the opt-in number and the owner are bound into
 * the token's envelope, so editing any of them in storage makes the row fail
 * to decrypt rather than live longer.
 */

const TABLE = 'IndexGrants';
const COLUMN = 'refreshToken';

/** What anyone outside the sync copy sees of a grant. Never the token. */
export interface GrantView {
  grantId: string;
  tenantId: string;
  ownerId: string;
  ownerEmail: string;
  createdAt: string;
  lifetime: GrantLifetime;
  /** When the person last chose the lifetime. The expiry counts from here. */
  anchorAt: string;
  /** Null for `always`. */
  expiresAt: string | null;
  optInNumber: number;
  /** The last successful sync, or null before the first. */
  lastSyncAt: string | null;
}

interface GrantEntity {
  partitionKey: string;
  rowKey: string;
  grantId: string;
  ownerEmail: string;
  createdAt: string;
  lifetime: string;
  anchorAt: string;
  optInNumber: string;
  lastSyncAt?: string;
  ciphertext: string;
  iv: string;
  authTag: string;
  etag?: string;
}

/** Why a grant ended. The first four are stops the index must also record. */
export type EndReason =
  | 'opted-out'
  | 'admin'
  | 'webhook'
  | 'no-recent-sync'
  | 'signed-out'
  | 'refresh-refused'
  | 'expired'
  | 'opt-in-mismatch'
  | 'scope-refused'
  | 'replaced'
  | 'stopped'
  | 'index-stopped'
  | 'feature-off';

const STOP_REASONS: ReadonlySet<EndReason> = new Set(['opted-out', 'admin', 'webhook', 'no-recent-sync']);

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

/** Test hook: forget that the table was created, as after a storage wipe. */
export function resetGrantStoreForTests(): void {
  tableReady = false;
}

function aad(row: Pick<GrantEntity, 'partitionKey' | 'rowKey' | 'grantId' | 'ownerEmail' | 'createdAt' | 'lifetime' | 'anchorAt' | 'optInNumber'>): string {
  return boundColumnsAad(envelopeAad(TABLE, row.partitionKey, row.rowKey, COLUMN), [
    ['grantId', row.grantId],
    ['ownerEmail', row.ownerEmail],
    ['createdAt', row.createdAt],
    ['lifetime', row.lifetime],
    ['anchorAt', row.anchorAt],
    ['optInNumber', row.optInNumber],
  ]);
}

function seal(row: Omit<GrantEntity, 'ciphertext' | 'iv' | 'authTag'>, refreshToken: string): GrantEntity {
  return { ...row, ...encryptWithKey(grantKey(), refreshToken, aad(row)) };
}

function viewOf(row: GrantEntity): GrantView {
  if (!isGrantLifetime(row.lifetime)) throw new GrantRefused('record-unavailable', 'the grant row has an unknown lifetime');
  const optInNumber = Number(row.optInNumber);
  const expiry = grantExpiryMs(row.lifetime, Date.parse(row.anchorAt));
  return {
    grantId: row.grantId,
    tenantId: row.partitionKey,
    ownerId: row.rowKey,
    ownerEmail: row.ownerEmail,
    createdAt: row.createdAt,
    lifetime: row.lifetime,
    anchorAt: row.anchorAt,
    expiresAt: expiry === null ? null : new Date(expiry).toISOString(),
    optInNumber,
    lastSyncAt: row.lastSyncAt || null,
  };
}

async function readRow(tenantId: string, ownerId: string): Promise<GrantEntity | null> {
  try {
    return (await (await table()).getEntity<GrantEntity>(tenantId, ownerId)) as GrantEntity;
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw new GrantRefused('record-unavailable', `the grant could not be read: ${err instanceof Error ? err.message : String(err)}`);
  }
}

function assertOptInNumber(n: number): void {
  if (!Number.isSafeInteger(n) || n < 1) throw new Error('optInNumber must be a positive integer');
}

/** When the grant runs out, in ms, or null for `always`. */
export function grantExpiresAtMs(view: Pick<GrantView, 'lifetime' | 'anchorAt'>): number | null {
  return grantExpiryMs(view.lifetime, Date.parse(view.anchorAt));
}

/**
 * Record a grant for the person who just consented. `optInNumber` is the
 * record number the index gave their opt-in. Refused while a stop for them is
 * waiting for the index, and refused for a number a stop already covers: the
 * person opts in again and gets a newer one. A grant they already hold with an
 * older number is ended first.
 */
export async function createGrant(input: {
  tenantId?: string;
  owner: { userId: string; email: string };
  consent: RedeemedConsent;
  lifetime: GrantLifetime;
  optInNumber: number;
  now?: number;
}): Promise<GrantView> {
  requireGrantsEnabled();
  const now = input.now ?? Date.now();
  const tenantId = grantTenant(input.tenantId);
  assertOptInNumber(input.optInNumber);
  if (!isGrantLifetime(input.lifetime)) throw new Error('unknown grant lifetime');
  const refreshToken = consentRefreshToken(input.consent);
  if (!refreshToken) throw new GrantRefused('identity-mismatch', 'the consent was not redeemed by this server');
  if (input.consent.ownerId !== input.owner.userId || input.consent.tenantId !== tenantId) {
    throw new GrantRefused('identity-mismatch', 'the consent belongs to someone else');
  }

  const stops = await readStops(tenantId, input.owner.userId);
  if (pendingStops(stops).length) throw new GrantRefused('stopped', 'a stop for this person is still waiting for the index');
  if (coveringStop(stops, input.optInNumber)) throw new GrantRefused('stopped', 'this opt-in is older than a stop; opt in again');

  const existing = await readRow(tenantId, input.owner.userId);
  if (existing) {
    if (Number(existing.optInNumber) >= input.optInNumber) throw new GrantRefused('opt-in-mismatch', 'a grant with the same or a newer opt-in already exists');
    await endGrant(tenantId, input.owner.userId, 'replaced', { now });
  }

  const at = new Date(now).toISOString();
  const row = seal({
    partitionKey: tenantId,
    rowKey: input.owner.userId,
    grantId: `ig1_${randomBytes(24).toString('base64url')}`,
    ownerEmail: input.owner.email,
    createdAt: at,
    lifetime: input.lifetime,
    anchorAt: at,
    optInNumber: String(input.optInNumber),
  }, refreshToken);
  try {
    await (await table()).createEntity(row);
  } catch (err) {
    if (statusOf(err) === 409) throw new GrantRefused('try-again', 'another grant for this person was written at the same moment');
    throw new GrantRefused('record-unavailable', `the grant could not be stored: ${err instanceof Error ? err.message : String(err)}`);
  }
  logAccess({ tenantId, userId: input.owner.userId, userEmail: input.owner.email, operation: 'index.grant_create', resource: row.grantId, result: 'allowed', reason: `lifetime ${input.lifetime}, opt-in ${input.optInNumber}`, source: 'http' });
  return viewOf(row);
}

/**
 * Renew or change a grant's lifetime. Only the person, signed in to the
 * console, can: `by` is their console session, and an agent key is refused.
 * The lifetime counts again from now, so a shorter choice takes effect at
 * once. A renewal is a new entry in the index's record, so it carries a newer
 * opt-in number. An expired grant can't be renewed; the person opts in again.
 *
 * Renewal runs in the answering copy, which never opens a stored grant. So the
 * person consents again (`consent`, from redeemGrantConsent) and the row is
 * sealed afresh around that new refresh token. The stored token is replaced
 * without being decrypted: only the sync copy decrypts a grant
 * (loadGrantSecret).
 */
export async function renewGrant(input: {
  tenantId?: string;
  by: { userId: string; agentKey?: unknown };
  ownerId: string;
  consent: RedeemedConsent;
  lifetime: GrantLifetime;
  optInNumber: number;
  now?: number;
}): Promise<GrantView> {
  requireGrantsEnabled();
  const now = input.now ?? Date.now();
  const tenantId = grantTenant(input.tenantId);
  if (input.by.agentKey || input.by.userId !== input.ownerId) throw new GrantRefused('identity-mismatch', 'only the person, signed in, can renew their grant');
  assertOptInNumber(input.optInNumber);
  if (!isGrantLifetime(input.lifetime)) throw new Error('unknown grant lifetime');
  const refreshToken = consentRefreshToken(input.consent);
  if (!refreshToken) throw new GrantRefused('identity-mismatch', 'the consent was not redeemed by this server');
  if (input.consent.ownerId !== input.ownerId || input.consent.tenantId !== tenantId) {
    throw new GrantRefused('identity-mismatch', 'the consent belongs to someone else');
  }

  const row = await readRow(tenantId, input.ownerId);
  if (!row) throw new GrantRefused('not-found', 'no grant to renew');
  const view = viewOf(row);
  const expiry = grantExpiresAtMs(view);
  if (expiry !== null && now >= expiry) {
    await endGrant(tenantId, input.ownerId, 'expired', { now });
    throw new GrantRefused('expired', 'the grant has run out; opt in again');
  }
  if (input.optInNumber <= view.optInNumber) throw new GrantRefused('opt-in-mismatch', 'a renewal carries a newer opt-in number');
  const stops = await readStops(tenantId, input.ownerId);
  if (coveringStop(stops, view.optInNumber) || coveringStop(stops, input.optInNumber)) throw new GrantRefused('stopped', 'the grant has been stopped');

  const next = seal({
    partitionKey: row.partitionKey,
    rowKey: row.rowKey,
    grantId: row.grantId,
    ownerEmail: row.ownerEmail,
    createdAt: row.createdAt,
    lifetime: input.lifetime,
    anchorAt: new Date(now).toISOString(),
    optInNumber: String(input.optInNumber),
    ...(row.lastSyncAt ? { lastSyncAt: row.lastSyncAt } : {}),
  }, refreshToken);
  try {
    await (await table()).updateEntity(next, 'Replace', { etag: row.etag });
  } catch (err) {
    if (statusOf(err) === 412 || statusOf(err) === 404) throw new GrantRefused('try-again', 'the grant changed while it was being renewed');
    throw new GrantRefused('record-unavailable', `the grant could not be renewed: ${err instanceof Error ? err.message : String(err)}`);
  }
  logAccess({ tenantId, userId: input.ownerId, userEmail: row.ownerEmail, operation: 'index.grant_renew', resource: row.grantId, result: 'allowed', reason: `lifetime ${input.lifetime}, opt-in ${input.optInNumber}`, source: 'http' });
  return viewOf(next);
}

/**
 * End a person's grant. The stop record is written first, then the row is
 * deleted, so a failure part way leaves a stop that the sync copy refuses on
 * rather than a grant with no stop. Safe to repeat. The stop names the grant,
 * and the sync copy deletes its change feed cursors the next time it is asked
 * to read for the person (grantUse.ts); the answering copy never touches them.
 *
 * `coversThrough` lets a stop cover opt-ins newer than the grant this server
 * holds, as one the index reports does. `stopId` names the stop row, for a
 * caller that must find it again on a later try (a clear and stop); a row
 * already written under that id stands as written.
 *
 * `only` ends the grant only while the row is still that grant at that opt-in
 * number, for a caller that judged a view it read earlier. A renewal keeps the
 * grant id and advances the number, so without it an ending judged on the old
 * view would delete the person's fresh grant. When the row has moved on (or is
 * gone), nothing is written: the grant that was judged no longer exists.
 */
export async function endGrant(
  tenantIdIn: string | undefined,
  ownerId: string,
  reason: EndReason,
  opts: { coversThrough?: number; source?: 'server' | 'index'; now?: number; stopId?: string; only?: { grantId: string; optInNumber: number } } = {},
): Promise<{ ended: boolean; stopId: string }> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  const now = opts.now ?? Date.now();
  const row = await readRow(tenantId, ownerId);
  if (opts.only && (!row || row.grantId !== opts.only.grantId || Number(row.optInNumber) !== opts.only.optInNumber)) {
    return { ended: false, stopId: '' };
  }
  const kind: StopKind = STOP_REASONS.has(reason) ? 'stop' : 'ended';
  const coversThrough = Math.max(row ? Number(row.optInNumber) || 0 : 0, opts.coversThrough ?? 0);
  // Nothing to end and nothing the index needs to hear: no row to write.
  if (!row && kind === 'ended' && opts.coversThrough === undefined) return { ended: false, stopId: '' };
  const stopId = await writeStop(tenantId, ownerId, { kind, reason, source: opts.source ?? 'server', coversThrough, grantId: row?.grantId, stopId: opts.stopId }, now);
  if (!row || Number(row.optInNumber) > coversThrough) return { ended: false, stopId };
  try {
    await (await table()).deleteEntity(tenantId, ownerId, { etag: row.etag });
  } catch (err) {
    const s = statusOf(err);
    // 412: the row changed since it was read. The stop already covers the
    // number read; a newer grant written since is not this one.
    if (s !== 404 && s !== 412) throw new GrantRefused('record-unavailable', `the grant could not be deleted: ${err instanceof Error ? err.message : String(err)}`);
  }
  logAccess({ tenantId, userId: ownerId, userEmail: row.ownerEmail, operation: 'index.grant_end', resource: row.grantId, result: 'allowed', reason, source: opts.source === 'index' ? 'sync' : 'http' });
  return { ended: true, stopId };
}

/**
 * Sign-out everywhere: end the person's grant along with their sessions. The
 * logout route calls this before it deletes the sessions, so a failure here
 * leaves the person signed in to try again rather than signed out with a
 * grant still live.
 */
export async function endGrantsForOwner(tenantId: string | undefined, ownerId: string): Promise<void> {
  requireGrantsEnabled();
  await endGrant(tenantId, ownerId, 'signed-out');
}

/**
 * The index reported the person's mail stopped at record number
 * `recordNumber`. Written here at once, whatever this server held, so after a
 * restore of either side a stop in either record holds. Ends the grant when
 * its opt-in is older than the stop.
 */
export async function recordIndexStop(tenantId: string | undefined, ownerId: string, recordNumber: number, now: number = Date.now()): Promise<{ ended: boolean }> {
  requireGrantsEnabled();
  assertOptInNumber(recordNumber);
  const { ended } = await endGrant(tenantId, ownerId, 'index-stopped', { coversThrough: recordNumber - 1, source: 'index', now });
  return { ended };
}

/** A person's grant as the console shows it, or null. Never the token. */
export async function describeGrant(tenantId: string | undefined, ownerId: string): Promise<GrantView | null> {
  requireGrantsEnabled();
  const row = await readRow(grantTenant(tenantId), ownerId);
  return row ? viewOf(row) : null;
}

/**
 * Sync copy only: a grant with its refresh token. The caller has already
 * passed assertSyncCopy; this checks again, since the token must never be
 * decrypted anywhere else. A row whose bound columns were edited fails here.
 */
export async function loadGrantSecret(tenantId: string, ownerId: string): Promise<{ view: GrantView; refreshToken: string; etag: string | undefined } | null> {
  requireGrantsEnabled();
  assertSyncCopy();
  const row = await readRow(tenantId, ownerId);
  if (!row) return null;
  let refreshToken: string;
  try {
    refreshToken = decryptWithKey(grantKey(), row, aad(row));
  } catch (err) {
    if (err instanceof GrantRefused) throw err;
    throw new GrantRefused('record-unavailable', 'the grant row failed authentication');
  }
  return { view: viewOf(row), refreshToken, etag: row.etag };
}

/** Sync copy only: keep the refresh token Entra rotated to. Nothing else on the row changes. */
export async function storeRotatedToken(tenantId: string, ownerId: string, grantId: string, etag: string | undefined, refreshToken: string): Promise<string | undefined> {
  requireGrantsEnabled();
  assertSyncCopy();
  const row = await readRow(tenantId, ownerId);
  if (!row || row.grantId !== grantId || row.etag !== etag) throw new GrantRefused('try-again', 'the grant changed while it was in use');
  const { ciphertext: _c, iv: _i, authTag: _a, etag: _e, ...plain } = row;
  const next = seal(plain, refreshToken);
  try {
    await (await table()).updateEntity(next, 'Replace', { etag });
  } catch (err) {
    if (statusOf(err) === 412 || statusOf(err) === 404) throw new GrantRefused('try-again', 'the grant changed while it was in use');
    throw new GrantRefused('record-unavailable', `the rotated token could not be stored: ${err instanceof Error ? err.message : String(err)}`);
  }
  return (await readRow(tenantId, ownerId))?.etag;
}

/**
 * Sync copy only: note a successful sync, which the 14-day stop counts from.
 * It doesn't move the lifetime's anchor.
 */
export async function noteGrantSyncSucceeded(tenantId: string | undefined, ownerId: string, grantId: string, now: number = Date.now()): Promise<void> {
  requireGrantsEnabled();
  assertSyncCopy();
  const t = grantTenant(tenantId);
  const row = await readRow(t, ownerId);
  if (!row || row.grantId !== grantId) return;
  try {
    await (await table()).updateEntity({ partitionKey: t, rowKey: ownerId, lastSyncAt: new Date(now).toISOString() }, 'Merge', { etag: row.etag });
  } catch (err) {
    if (statusOf(err) !== 412 && statusOf(err) !== 404) throw err;
  }
}

/**
 * Sync copy only: the people whose grant has ended, as this server holds them
 * now. A person is on the list when the stop record has a row for them and no
 * grant is held whose opt-in number every row leaves uncovered. The index is
 * sent the whole list on every ask (`due`), so that a partition whose grant
 * ended isn't counted as stale while its items expire by age.
 *
 * Reads both tables whole. Throws GrantRefused(`record-unavailable`) when
 * either can't be read; the caller then doesn't ask the index for work.
 */
export async function endedGrantOwners(tenantIdIn?: string): Promise<string[]> {
  requireGrantsEnabled();
  assertSyncCopy();
  const tenantId = grantTenant(tenantIdIn);
  const prefix = `mail:${tenantId}:`;
  const covered = new Map<string, number>();
  const live = new Map<string, number>();
  try {
    await table();
    for await (const e of getTableClient('IndexGrantStops').listEntities<{ coversThrough?: unknown }>()) {
      const pk = String(e.partitionKey ?? '');
      if (!pk.startsWith(prefix) || !String(e.rowKey ?? '').startsWith('stop_')) continue;
      const owner = pk.slice(prefix.length);
      const raw = typeof e.coversThrough === 'string' && /^\d{1,16}$/.test(e.coversThrough) ? Number(e.coversThrough) : Number.MAX_SAFE_INTEGER;
      covered.set(owner, Math.max(covered.get(owner) ?? 0, raw));
    }
    const filter = `PartitionKey eq '${tenantId.replace(/'/g, "''")}'`;
    for await (const e of getTableClient(TABLE).listEntities<{ optInNumber?: unknown }>({ queryOptions: { filter } })) {
      live.set(String(e.rowKey), Number(e.optInNumber) || 0);
    }
  } catch (err) {
    if (err instanceof GrantRefused) throw err;
    throw new GrantRefused('record-unavailable', `the grants could not be listed: ${err instanceof Error ? err.message : String(err)}`);
  }
  const ended: string[] = [];
  for (const [owner, through] of covered) {
    const optIn = live.get(owner);
    if (optIn === undefined || optIn <= through) ended.push(owner);
  }
  return ended.sort();
}

/**
 * Every person holding a grant in the tenant, by object id. Reads no token.
 * Used by a whole-firm stop, which ends every grant.
 */
export async function listGrantOwners(tenantId: string | undefined): Promise<string[]> {
  requireGrantsEnabled();
  const t = grantTenant(tenantId);
  const owners: string[] = [];
  try {
    for await (const e of (await table()).listEntities<{ rowKey: string }>({ queryOptions: { filter: `PartitionKey eq '${t.replace(/'/g, "''")}'`, select: ['RowKey'] } })) {
      owners.push((e as { rowKey: string }).rowKey);
    }
  } catch (err) {
    throw new GrantRefused('record-unavailable', `the grants could not be listed: ${err instanceof Error ? err.message : String(err)}`);
  }
  return owners;
}

/**
 * Turning the feature off ends every grant (threat review C8, and C10: no
 * grants while it is off). The answering copy calls this when it runs with the
 * feature off (indexConsole/retryLoop.ts). Each grant gets an `ended` row in
 * the stop record, `feature-off`, and its row is deleted, so turning the
 * feature back on brings none back: each person opts in again with a new
 * consent. The index isn't told; with no grant here nothing is read for it,
 * and the sync copy refuses to start while the feature is off.
 *
 * A deployment that never turned the feature on has no table: nothing is
 * created or written. Refuses to run while the feature is on. Throws when a
 * grant can't be ended; the caller tries again. Returns how many were ended.
 */
export async function endEveryGrantWhileOff(now: number = Date.now()): Promise<number> {
  if (indexGrantsEnabled()) throw new Error('only while index grants are off');
  const client = getTableClient(TABLE);
  const rows: GrantEntity[] = [];
  try {
    for await (const e of client.listEntities<GrantEntity>()) rows.push(e as GrantEntity);
  } catch (err) {
    if (statusOf(err) === 404) return 0;
    throw err;
  }
  for (const row of rows) {
    const optIn = Number(row.optInNumber);
    await writeEndedWhileOff(row.partitionKey, row.rowKey, { reason: 'feature-off', coversThrough: Number.isSafeInteger(optIn) && optIn >= 0 ? optIn : Number.MAX_SAFE_INTEGER, grantId: row.grantId }, now);
    try {
      await client.deleteEntity(row.partitionKey, row.rowKey, { etag: row.etag });
    } catch (err) {
      // 412: the row changed since it was listed. Throw, so the next try lists it again.
      if (statusOf(err) !== 404) throw err;
    }
    logAccess({ tenantId: row.partitionKey, userId: row.rowKey, userEmail: row.ownerEmail, operation: 'index.grant_end', resource: row.grantId, result: 'allowed', reason: 'feature-off', source: 'http' });
  }
  return rows.length;
}
