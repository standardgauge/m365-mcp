import { getTableClient } from '../storageClient.js';
import { grantExpiryMs, indexGrantsEnabled, isGrantLifetime, requireGrantsEnabled, type GrantLifetime } from '../indexGrants/config.js';

/**
 * The shared sites an administrator picked for the index, one row per site,
 * in `IndexChosenSites`. The answering copy writes it from the admin console;
 * the sync copy only reads it (syncTables.ts).
 *
 * A site is in only after the index has recorded its `site_added` entry: the
 * row carries that entry's number, and a row is written only once the index
 * has answered with it. The length of the reading is picked from the same
 * menu people pick from, and counts from the moment it was picked. A removed
 * site's row is deleted; it comes back only by being picked again, which is a
 * new entry with a newer number.
 */

const TABLE = 'IndexChosenSites';

export interface ChosenSite {
  siteId: string;
  name: string;
  lifetime: GrantLifetime;
  /** When the length was last picked. The expiry counts from here. */
  anchorAt: string;
  /** Null for `always`. */
  expiresAt: string | null;
  /** The index's record number for the entry that turned it on. */
  optInNumber: number;
  addedBy: string;
}

interface SiteEntity {
  partitionKey: string;
  rowKey: string;
  siteId?: unknown;
  name?: unknown;
  lifetime?: unknown;
  anchorAt?: unknown;
  optInNumber?: unknown;
  addedBy?: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

/** Graph site ids carry commas and can carry characters a row key may not, so the key is the id in base64url. */
function rowKeyOf(siteId: string): string {
  return Buffer.from(siteId, 'utf8').toString('base64url');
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
export function resetChosenSitesForTests(): void {
  tableReady = false;
}

function viewOf(e: SiteEntity): ChosenSite | null {
  if (typeof e.siteId !== 'string' || !isGrantLifetime(e.lifetime) || typeof e.anchorAt !== 'string') return null;
  // A row whose key isn't its own site id's was moved or edited. Clearing the
  // site deletes the row under the site's key, so this one would outlive the
  // clear: it chooses nothing, here or in the sync copy (siteIndex/chosenSites.ts).
  if (e.rowKey !== rowKeyOf(e.siteId)) return null;
  const optInNumber = Number(e.optInNumber);
  if (!Number.isSafeInteger(optInNumber) || optInNumber < 1) return null;
  const expiry = grantExpiryMs(e.lifetime, Date.parse(e.anchorAt));
  return {
    siteId: e.siteId,
    name: typeof e.name === 'string' ? e.name : e.siteId,
    lifetime: e.lifetime,
    anchorAt: e.anchorAt,
    expiresAt: expiry === null ? null : new Date(expiry).toISOString(),
    optInNumber,
    addedBy: typeof e.addedBy === 'string' ? e.addedBy : '',
  };
}

/** Every chosen site for the tenant, expired ones included. A row this build can't read is left out. */
export async function listChosenSites(tenantId: string): Promise<ChosenSite[]> {
  requireGrantsEnabled();
  const out: ChosenSite[] = [];
  const client = await table();
  for await (const e of client.listEntities<SiteEntity>({ queryOptions: { filter: `PartitionKey eq '${tenantId.replace(/'/g, "''")}'` } })) {
    const view = viewOf(e as SiteEntity);
    if (view) out.push(view);
  }
  return out.sort((a, b) => a.name.localeCompare(b.name));
}

/** True when the site's chosen length has run out at `now`. */
export function siteExpired(site: Pick<ChosenSite, 'expiresAt'>, now: number = Date.now()): boolean {
  return site.expiresAt !== null && now >= Date.parse(site.expiresAt);
}

/**
 * Record a site the index has accepted, or renew one. A row with a newer
 * number is never replaced by an older one.
 */
export async function putChosenSite(tenantId: string, site: { siteId: string; name: string; lifetime: GrantLifetime; optInNumber: number; addedBy: string }, now: number = Date.now()): Promise<ChosenSite> {
  requireGrantsEnabled();
  if (!Number.isSafeInteger(site.optInNumber) || site.optInNumber < 1) throw new Error('optInNumber must be a positive integer');
  const client = await table();
  const rowKey = rowKeyOf(site.siteId);
  let existing: SiteEntity | null = null;
  try {
    existing = (await client.getEntity<SiteEntity>(tenantId, rowKey)) as SiteEntity;
  } catch (err) {
    if (statusOf(err) !== 404) throw err;
  }
  if (existing && Number(existing.optInNumber) >= site.optInNumber) {
    const view = viewOf(existing);
    if (view) return view;
  }
  const entity = {
    partitionKey: tenantId,
    rowKey,
    siteId: site.siteId,
    name: site.name,
    lifetime: site.lifetime,
    anchorAt: new Date(now).toISOString(),
    optInNumber: String(site.optInNumber),
    addedBy: site.addedBy,
  };
  await client.upsertEntity(entity, 'Replace');
  return viewOf(entity) as ChosenSite;
}

/** Remove one site, or every site when `siteId` is null. Removing one that isn't there is not an error. */
export async function removeChosenSites(tenantId: string, siteId: string | null): Promise<void> {
  requireGrantsEnabled();
  const client = await table();
  const keys: string[] = [];
  if (siteId !== null) keys.push(rowKeyOf(siteId));
  else {
    // Every row, including any this build can't read: a whole-firm stop leaves none.
    for await (const e of client.listEntities<SiteEntity>({ queryOptions: { filter: `PartitionKey eq '${tenantId.replace(/'/g, "''")}'` } })) keys.push((e as SiteEntity).rowKey);
  }
  for (const rowKey of keys) {
    try {
      await client.deleteEntity(tenantId, rowKey);
    } catch (err) {
      if (statusOf(err) !== 404) throw err;
    }
  }
}

/**
 * Turning the feature off removes every chosen site, in every tenant, along
 * with every grant (grantStore.endEveryGrantWhileOff): turning it back on
 * brings none back, and an administrator picks sites again. A deployment that
 * never turned the feature on has no table, and nothing is created or written.
 * Refuses to run while the feature is on. Returns how many were removed.
 */
export async function removeEveryChosenSiteWhileOff(): Promise<number> {
  if (indexGrantsEnabled()) throw new Error('only while index grants are off');
  const client = getTableClient(TABLE);
  const keys: Array<{ partitionKey: string; rowKey: string }> = [];
  try {
    for await (const e of client.listEntities<SiteEntity>()) keys.push({ partitionKey: (e as SiteEntity).partitionKey, rowKey: (e as SiteEntity).rowKey });
  } catch (err) {
    if (statusOf(err) === 404) return 0;
    throw err;
  }
  for (const k of keys) {
    try {
      await client.deleteEntity(k.partitionKey, k.rowKey);
    } catch (err) {
      if (statusOf(err) !== 404) throw err;
    }
  }
  return keys.length;
}
