/**
 * Opaque cursors for the change feed.
 *
 * Graph's place in a feed is an absolute URL. The server keeps that URL here,
 * encrypted, and hands the index a random handle instead. The index stores the
 * handle and gives it back; it never sees or supplies a URL.
 *
 * A handle is bound to one grant and one source:
 *
 *  - it is stored under its grant's partition, so a handle issued to another
 *    grant is simply not found;
 *  - its row names the source it was issued for, and a call that names another
 *    source is refused;
 *  - the URL is encrypted with AES-GCM under the grant key
 *    (MCP_INDEX_GRANT_KEY), with the table, grant, handle, source, owner and
 *    parent bound in as additional data, so a row edited or copied in storage
 *    fails to decrypt. Not the session store's data key: the sync copy, which
 *    uses the feed, must not hold that one (indexGrants/config.ts).
 *
 * A handle also carries a tag keyed under the grant key over its grant, owner
 * and source, so the server can tell one it issued for that grant and source
 * from anything else without its row. That matters once a row is gone: an
 * expired handle whose row was deleted is still refused as expired, so the
 * caller walks the source again, while a handle it never issued for them is
 * refused as invalid and never leads to a walk (docs/index-change-feed.md).
 *
 * A handle stays valid until 8 days after its successor is first used. Until
 * then a sync pass that crashed can repeat a step, and an index restored from
 * a backup can carry on from where the backup stopped. Using a handle also
 * starts the same clock on the other handles its predecessor produced (a step
 * that was repeated leaves one each time), so abandoned branches age out too.
 * Expired rows are deleted when the grant next uses the feed, and all of a
 * grant's rows go when the grant ends (deleteGrantCursors).
 */

import { createHmac, randomBytes, timingSafeEqual } from 'crypto';
import { odata } from '@azure/data-tables';
import { getTableClient } from '../storageClient.js';
import { boundColumnsAad, decryptWithKey, encryptWithKey, envelopeAad } from '../credentialCrypto.js';
import { grantKey } from '../indexGrants/config.js';
import { ChangeFeedRefused } from './config.js';

const TABLE = 'IndexChangeCursors';
const COLUMN = 'link';

/** How long a handle stays valid once its successor has been used. */
export const CURSOR_RETENTION_MS = 8 * 24 * 60 * 60 * 1000;

/** Handles issued before they carried a tag. Still read; a missing row can't be told apart from a forgery. */
const LEGACY_HANDLE_RE = /^cf1_[A-Za-z0-9_-]{43}$/;
const HANDLE_PREFIX = 'cf2_';
/** The prefix, 32 random bytes and a 16-byte tag, base64url. */
const HANDLE_RE = /^cf2_([A-Za-z0-9_-]{43})([A-Za-z0-9_-]{22})$/;
const TAG_LABEL = 'm365-mcp/v1/IndexChangeCursors/handle-tag';

export type LinkKind = 'next' | 'delta';

export interface CursorScope {
  grantId: string;
  ownerId: string;
  /** Stable name of the source: `mail:{folderId}` or `drive:{siteId}:{driveId}`. */
  source: string;
}

interface CursorEntity {
  partitionKey: string;
  rowKey: string;
  source: string;
  ownerId: string;
  parent: string;
  linkKind: string;
  ciphertext: string;
  iv: string;
  authTag: string;
  createdAt: string;
  retireAt?: string;
}

export interface StoredCursor {
  handle: string;
  link: string;
  kind: LinkKind;
  parent: string;
}

/** True for a string shaped like a handle this module issues, or issued before handles carried a tag. */
export function isHandleShaped(value: unknown): value is string {
  return typeof value === 'string' && (HANDLE_RE.test(value) || LEGACY_HANDLE_RE.test(value));
}

/** The tag that binds a handle's random part to its grant, owner and source. */
function handleTag(scope: CursorScope, nonce: string): Buffer {
  const key = createHmac('sha256', grantKey()).update(TAG_LABEL).digest();
  return createHmac('sha256', key).update(JSON.stringify([scope.grantId, scope.ownerId, scope.source, nonce])).digest().subarray(0, 16);
}

/** True when `handle` carries the tag this server would give it for `scope`. */
function issuedFor(scope: CursorScope, handle: string): boolean {
  const m = HANDLE_RE.exec(handle);
  if (!m) return false;
  const tag = Buffer.from(m[2], 'base64url');
  // Base64url decoding ignores the final character's padding bits, so several spellings decode to one tag. Only the one this server writes is issued.
  if (tag.toString('base64url') !== m[2]) return false;
  const expected = handleTag(scope, m[1]);
  return tag.length === expected.length && timingSafeEqual(tag, expected);
}

function aad(grantId: string, handle: string, row: Pick<CursorEntity, 'source' | 'ownerId' | 'parent' | 'linkKind'>): string {
  return boundColumnsAad(envelopeAad(TABLE, grantId, handle, COLUMN), [
    ['source', row.source],
    ['ownerId', row.ownerId],
    ['parent', row.parent],
    ['linkKind', row.linkKind],
  ]);
}

async function ensureTable(): Promise<void> {
  try {
    await getTableClient(TABLE).createTable();
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode !== 409) throw err;
  }
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number }).statusCode;
}

/** Store `link` and return a new handle for it. `parent` is the handle used to reach it, or ''. */
export async function mintCursor(scope: CursorScope, link: string, kind: LinkKind, parent: string, now: number): Promise<string> {
  await ensureTable();
  const nonce = randomBytes(32).toString('base64url');
  const handle = HANDLE_PREFIX + nonce + handleTag(scope, nonce).toString('base64url');
  const bound = { source: scope.source, ownerId: scope.ownerId, parent, linkKind: kind };
  const envelope = encryptWithKey(grantKey(), link, aad(scope.grantId, handle, bound));
  const entity: CursorEntity = {
    partitionKey: scope.grantId,
    rowKey: handle,
    ...bound,
    ...envelope,
    createdAt: new Date(now).toISOString(),
  };
  await getTableClient(TABLE).createEntity(entity);
  return handle;
}

/**
 * The link behind `handle`, when it was issued to this grant for this source
 * and has not expired. Refuses otherwise, before anything reaches Graph: a
 * handle issued for them whose row is gone as expired, anything else as invalid.
 */
export async function loadCursor(scope: CursorScope, handle: unknown, now: number): Promise<StoredCursor> {
  if (!isHandleShaped(handle)) {
    throw new ChangeFeedRefused('cursor-invalid', 'the cursor is not a handle this server issued');
  }
  const tagged = HANDLE_RE.test(handle);
  if (tagged && !issuedFor(scope, handle)) {
    throw new ChangeFeedRefused('cursor-invalid', 'the cursor was not issued to this grant for this source');
  }
  let row: CursorEntity;
  try {
    row = await getTableClient(TABLE).getEntity<CursorEntity>(scope.grantId, handle);
  } catch (err) {
    const status = statusOf(err);
    // Its tag says this server issued it for this grant and source, so a missing row was deleted: expired, or the grant's ended.
    if (status === 404 && tagged) throw new ChangeFeedRefused('cursor-expired', 'the cursor has expired; start the source again');
    if (status === 404) throw new ChangeFeedRefused('cursor-invalid', 'the cursor was not issued to this grant');
    throw err;
  }
  if (row.source !== scope.source || row.ownerId !== scope.ownerId) {
    throw new ChangeFeedRefused('cursor-invalid', 'the cursor was issued for another source');
  }
  if (row.retireAt && Date.parse(row.retireAt) <= now) {
    await getTableClient(TABLE).deleteEntity(scope.grantId, handle).catch(() => undefined);
    throw new ChangeFeedRefused('cursor-expired', 'the cursor has expired; start the source again');
  }
  if (row.linkKind !== 'next' && row.linkKind !== 'delta') {
    throw new ChangeFeedRefused('cursor-invalid', 'the cursor row is malformed');
  }
  let link: string;
  try {
    link = decryptWithKey(grantKey(), { ciphertext: row.ciphertext, iv: row.iv, authTag: row.authTag }, aad(scope.grantId, handle, row));
  } catch {
    throw new ChangeFeedRefused('cursor-invalid', 'the cursor failed authentication');
  }
  return { handle, link, kind: row.linkKind, parent: row.parent };
}

async function retire(grantId: string, handle: string, until: string): Promise<void> {
  const client = getTableClient(TABLE);
  try {
    const row = await client.getEntity<CursorEntity>(grantId, handle);
    if (row.retireAt && row.retireAt <= until) return;
    await client.updateEntity({ partitionKey: grantId, rowKey: handle, retireAt: until }, 'Merge', { etag: row.etag });
  } catch (err) {
    // Gone already, or changed under us by another retirement: either way it has a clock or no row.
    if (statusOf(err) !== 404 && statusOf(err) !== 412) throw err;
  }
}

/**
 * Record that `used` was used: start the retention clock on its predecessor
 * and on the predecessor's other successors. The earliest clock wins.
 */
export async function noteCursorUsed(scope: CursorScope, used: StoredCursor, now: number): Promise<void> {
  if (!used.parent) return;
  const until = new Date(now + CURSOR_RETENTION_MS).toISOString();
  await retire(scope.grantId, used.parent, until);
  const siblings = getTableClient(TABLE).listEntities<CursorEntity>({
    queryOptions: { filter: odata`PartitionKey eq ${scope.grantId} and parent eq ${used.parent}`, select: ['rowKey'] },
  });
  for await (const s of siblings) {
    if (s.rowKey && s.rowKey !== used.handle) await retire(scope.grantId, s.rowKey, until);
  }
}

/** Delete this grant's expired handles. */
export async function purgeExpiredCursors(grantId: string, now: number): Promise<number> {
  const client = getTableClient(TABLE);
  const cutoff = new Date(now).toISOString();
  let deleted = 0;
  // The grant's partition is small: the handles of the sources it syncs.
  const rows = client.listEntities<CursorEntity>({
    queryOptions: { filter: odata`PartitionKey eq ${grantId}`, select: ['rowKey', 'retireAt'] },
  });
  for await (const r of rows) {
    if (!r.rowKey || !r.retireAt || r.retireAt > cutoff) continue;
    await client.deleteEntity(grantId, r.rowKey).catch((err) => {
      if (statusOf(err) !== 404) throw err;
    });
    deleted++;
  }
  return deleted;
}

/** Delete every handle a grant holds, when the grant ends. */
export async function deleteGrantCursors(grantId: string): Promise<number> {
  const client = getTableClient(TABLE);
  let deleted = 0;
  try {
    const rows = client.listEntities<CursorEntity>({ queryOptions: { filter: odata`PartitionKey eq ${grantId}`, select: ['rowKey'] } });
    for await (const r of rows) {
      if (!r.rowKey) continue;
      await client.deleteEntity(grantId, r.rowKey).catch((err) => {
        if (statusOf(err) !== 404) throw err;
      });
      deleted++;
    }
  } catch (err) {
    if (statusOf(err) === 404) return deleted;
    throw err;
  }
  return deleted;
}
