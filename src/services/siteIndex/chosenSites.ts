/**
 * The chosen list: the shared sites an administrator picked for the index,
 * each with how long the reading lasts.
 *
 * The answering copy writes it from the admin console; only the sync copy
 * reads a site because of it. A site must be on the allow-list to be chosen,
 * and the administrator must confirm, on each pick, that everything in the
 * site will be indexed, including folders most people there can't open. The
 * console shows that notice before the pick (CHOSEN_SITE_NOTICE), and the
 * store refuses a pick that doesn't carry the confirmation, so no other client
 * can skip it.
 *
 * Choosing a site here grants nothing. The identity reads a site only once an
 * administrator has also granted it, with their own sign-in
 * (docs/site-identity-script.md), and the audit there compares the two.
 */

import { createHash } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { getAllowedSites } from '../serviceSettings.js';
import { grantExpiryMs, isGrantLifetime, type GrantLifetime } from '../indexGrants/config.js';
import { assertOpaqueId, ValidationError } from '../opaqueId.js';
import { requireSiteIndexEnabled, SiteRefused, siteTenant } from './config.js';

const TABLE = 'IndexChosenSites';

/** What the administrator is shown, and confirms, when picking a site. */
export const CHOSEN_SITE_NOTICE =
  'Everything in this site will be indexed, including folders and files most people in it cannot open. ' +
  'Those files are never shown to anyone who cannot open them, but their contents are stored in the index as vectors. ' +
  'Deny a folder on the deny list, or leave the site out, to keep it out of the index.';

export interface ChosenSite {
  siteId: string;
  name: string;
  lifetime: GrantLifetime;
  chosenAt: string;
  chosenBy: string;
  /** Null for `always`. */
  expiresAt: string | null;
}

interface ChosenEntity {
  partitionKey: string;
  rowKey: string;
  siteId: string;
  name: string;
  lifetime: string;
  chosenAt: string;
  chosenBy: string;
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

/** Test hook: forget that the table was created. */
export function resetChosenSitesForTests(): void {
  tableReady = false;
}

/** Site ids carry commas and dots; the row key is a hash so no character in one can matter. */
function rowKeyOf(siteId: string): string {
  return createHash('sha256').update(siteId).digest('hex');
}

function viewOf(row: ChosenEntity): ChosenSite {
  if (!isGrantLifetime(row.lifetime)) throw new SiteRefused('record-unavailable', 'a chosen-site row has an unknown lifetime');
  const chosenMs = Date.parse(row.chosenAt);
  if (!Number.isFinite(chosenMs)) throw new SiteRefused('record-unavailable', 'a chosen-site row has no valid time');
  const expiry = grantExpiryMs(row.lifetime, chosenMs);
  return {
    siteId: row.siteId,
    name: row.name,
    lifetime: row.lifetime,
    chosenAt: row.chosenAt,
    chosenBy: row.chosenBy,
    expiresAt: expiry === null ? null : new Date(expiry).toISOString(),
  };
}

/** Every chosen site, expired ones included. Throws SiteRefused('record-unavailable') when storage can't be read. */
export async function listChosenSites(tenantId?: string): Promise<ChosenSite[]> {
  requireSiteIndexEnabled();
  const tenant = siteTenant(tenantId);
  try {
    const client = await table();
    const out: ChosenSite[] = [];
    for await (const row of client.listEntities<ChosenEntity>({ queryOptions: { filter: `PartitionKey eq '${tenant.replace(/'/g, "''")}'` } })) {
      // A row whose key doesn't match its site id was moved or edited; it chooses nothing.
      if (typeof row.siteId !== 'string' || row.rowKey !== rowKeyOf(row.siteId)) continue;
      out.push(viewOf(row as ChosenEntity));
    }
    return out.sort((a, b) => a.name.localeCompare(b.name));
  } catch (err) {
    if (err instanceof SiteRefused) throw err;
    throw new SiteRefused('record-unavailable', 'the chosen list could not be read');
  }
}

/** The chosen site with this id while its lifetime lasts, or null. */
export async function activeChosenSite(siteId: string, now: number, tenantId?: string): Promise<ChosenSite | null> {
  const site = (await listChosenSites(tenantId)).find((s) => s.siteId === siteId);
  if (!site) return null;
  if (site.expiresAt !== null && now >= Date.parse(site.expiresAt)) return null;
  return site;
}

/**
 * Pick a site. The site must be on the allow-list, and `acknowledged` must be
 * true: the administrator has seen CHOSEN_SITE_NOTICE. Picking a site already
 * chosen restarts its lifetime from now.
 */
export async function chooseSite(input: {
  tenantId?: string;
  siteId: string;
  lifetime: unknown;
  acknowledged: unknown;
  chosenBy: string;
  now?: number;
}): Promise<ChosenSite> {
  requireSiteIndexEnabled();
  const tenant = siteTenant(input.tenantId);
  if (input.acknowledged !== true) {
    throw new SiteRefused('not-acknowledged', 'confirm that everything in the site will be indexed');
  }
  try {
    assertOpaqueId(input.siteId, 'siteId');
  } catch (err) {
    if (err instanceof ValidationError) throw new SiteRefused('site-not-allowed', err.message);
    throw err;
  }
  if (!isGrantLifetime(input.lifetime)) throw new SiteRefused('misconfigured', 'pick a lifetime from the menu');
  const allowed = await getAllowedSites(tenant);
  const site = allowed.find((s) => s.id === input.siteId);
  if (!site) throw new SiteRefused('site-not-allowed', 'only a site on the allow-list can be chosen');
  const row: ChosenEntity = {
    partitionKey: tenant,
    rowKey: rowKeyOf(site.id),
    siteId: site.id,
    name: site.name,
    lifetime: input.lifetime,
    chosenAt: new Date(input.now ?? Date.now()).toISOString(),
    chosenBy: input.chosenBy,
  };
  const client = await table();
  await client.upsertEntity(row, 'Replace');
  return viewOf(row);
}

/** Take a site off the chosen list. Returns false when it wasn't on it. */
export async function removeChosenSite(siteId: string, tenantId?: string): Promise<boolean> {
  requireSiteIndexEnabled();
  const tenant = siteTenant(tenantId);
  const client = await table();
  try {
    await client.deleteEntity(tenant, rowKeyOf(siteId));
    return true;
  } catch (err) {
    if (statusOf(err) === 404) return false;
    throw err;
  }
}
