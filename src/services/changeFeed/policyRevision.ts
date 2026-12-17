/**
 * The policy revision number: one counter for the instance that goes up
 * whenever a rule that decides what the index may hold changes.
 *
 * A rule change is not a change to any item, so a Graph delta feed never
 * reports it. The index learns of it from this number instead: every page of
 * the change feed carries the revision that was current when the page's rules
 * were read, and a revision the index has not seen tells it to recheck what it
 * holds.
 *
 * It goes up on every settings write that can narrow what is readable: the
 * global and per-user deny lists (folders and blocked labels both), the
 * enabled services, the site allow-list, per-user service overrides, the
 * per-user mail-indexing switch, and a settings restore. The deployment
 * defaults read from the environment are folded in as a digest, so a restart
 * with a different default raises it too. An edit made directly in storage,
 * around the server, does not; the index's own deadline for rechecking every
 * item covers that case.
 *
 * Reading the revision before the rules (readChanges does) means a page can
 * only understate it: a change that lands mid-page shows up as a new revision
 * on the next page, never as a page judged by the new rules under the old
 * number.
 */

import { createHash } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { DENY_LIST_TYPES, getDefaultDenyPaths } from '../denyList.js';
import { isChangeFeedEnabled } from './config.js';

const TABLE = 'IndexPolicyRevision';
const PARTITION = 'policy';
const ROW = 'revision';
const ATTEMPTS = 8;

/** Settings writes (withSettingsWrite operation names) that raise the revision. */
export const POLICY_OPERATIONS: ReadonlySet<string> = new Set([
  'GlobalDenyList',
  'UserDenyList',
  'serviceSettings.enabledServices',
  'serviceSettings.allowedSites',
  'UserServiceOverrides',
  'UserMailConfig',
  'policy.settings.restore',
]);

interface RevisionRow {
  revision: number;
  envDigest: string;
  etag?: string;
}

/** A digest of the deny-list and blocked-label defaults the environment sets. */
export function defaultsDigest(): string {
  const defaults = DENY_LIST_TYPES.map((type) => [type, getDefaultDenyPaths(type)] as const);
  return createHash('sha256').update(JSON.stringify(defaults)).digest('hex');
}

async function ensureTable(): Promise<void> {
  try {
    await getTableClient(TABLE).createTable();
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode !== 409) throw err;
  }
}

async function readRow(): Promise<RevisionRow | null> {
  try {
    const e = await getTableClient(TABLE).getEntity<{ revision: number; envDigest: string }>(PARTITION, ROW);
    return { revision: Number(e.revision), envDigest: String(e.envDigest ?? ''), etag: e.etag };
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode === 404) return null;
    throw err;
  }
}

function isConflict(err: unknown): boolean {
  const status = (err as { statusCode?: number }).statusCode;
  return status === 409 || status === 412;
}

/**
 * Write `next(current)` over the row, conditional on the ETag read, retrying a
 * write that lost to another replica. Returns the revision now stored.
 */
async function update(next: (row: RevisionRow | null) => RevisionRow | null): Promise<number> {
  await ensureTable();
  const client = getTableClient(TABLE);
  for (let attempt = 1; ; attempt++) {
    const row = await readRow();
    const want = next(row);
    if (!want) return row!.revision;
    try {
      const entity = { partitionKey: PARTITION, rowKey: ROW, revision: want.revision, envDigest: want.envDigest };
      if (row) await client.updateEntity(entity, 'Replace', { etag: row.etag });
      else await client.createEntity(entity);
      return want.revision;
    } catch (err) {
      if (!isConflict(err) || attempt >= ATTEMPTS) throw err;
    }
  }
}

/**
 * The current revision. Creates it at 1 the first time, and raises it when the
 * environment's defaults differ from the ones it was last raised for. Throws
 * when storage can't be read; the feed refuses the page.
 */
export async function getPolicyRevision(): Promise<number> {
  const digest = defaultsDigest();
  const row = await readRow();
  if (row && row.envDigest === digest) return row.revision;
  return update((current) => {
    if (!current) return { revision: 1, envDigest: digest };
    if (current.envDigest === digest) return null;
    return { revision: current.revision + 1, envDigest: digest };
  });
}

/** Raise the revision by one. Throws when storage can't be written. */
export async function bumpPolicyRevision(): Promise<number> {
  const digest = defaultsDigest();
  return update((current) => ({ revision: (current?.revision ?? 0) + 1, envDigest: digest }));
}

/** Marker logged when a policy change could not raise the revision. */
export const REVISION_ALERT_MARKER = 'ALERT policy revision not raised';

/**
 * Called after a settings write. Raises the revision when the feed is on and
 * the write is one that can narrow what is readable. Never throws: the
 * settings write has already happened and must not be reported as failed. A
 * failure is logged with REVISION_ALERT_MARKER; the index's recheck deadline
 * still removes anything the change refuses.
 */
export async function notePolicyChanged(operation: string): Promise<void> {
  if (!isChangeFeedEnabled() || !POLICY_OPERATIONS.has(operation)) return;
  try {
    await bumpPolicyRevision();
  } catch (err) {
    console.error(`[changeFeed] ${REVISION_ALERT_MARKER} after ${operation}:`, err instanceof Error ? err.message : err);
  }
}
