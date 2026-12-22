/**
 * The chosen list, as the sync copy reads it: the shared sites an
 * administrator picked for the index, each with how long the reading lasts.
 *
 * There is one chosen list, and the search index console owns it
 * (services/indexConsole/chosenSites.ts, docs/index-console.md). The console
 * shows the administrator that everything in the site will be indexed and
 * refuses a pick without that confirmation; it writes the row only once the
 * index has recorded the site, and it deletes the row when the site is
 * cleared and stopped, per site or for the whole firm. A clear and rebuild
 * keeps the row, so the site stays chosen without being picked again. This
 * module writes nothing. It reads the console's rows through the
 * console's own reader, so a site the console shows is the site read here,
 * and a site the console stops is gone here at the next operation.
 *
 * Choosing a site grants nothing. The identity reads a site only once an
 * administrator has also granted it, with their own sign-in
 * (docs/site-identity-script.md), and the audit there compares the two.
 */

import { GrantRefused } from '../indexGrants/config.js';
import { listChosenSites as listConsoleChosenSites, siteExpired, type ChosenSite } from '../indexConsole/chosenSites.js';
import { requireSiteIndexEnabled, SiteRefused, siteTenant } from './config.js';

export type { ChosenSite };

/**
 * Every chosen site, expired ones included. A row the console's reader can't
 * read chooses nothing. Throws SiteRefused('disabled') while index grants are
 * off, since the console that picks sites is off with them, and
 * SiteRefused('record-unavailable') when storage can't be read.
 */
export async function listChosenSites(tenantId?: string): Promise<ChosenSite[]> {
  requireSiteIndexEnabled();
  const tenant = siteTenant(tenantId);
  try {
    return await listConsoleChosenSites(tenant);
  } catch (err) {
    if (err instanceof GrantRefused && err.reason === 'disabled') throw new SiteRefused('disabled', 'index grants are off, so no site is chosen');
    throw new SiteRefused('record-unavailable', 'the chosen list could not be read');
  }
}

/** The chosen site with this id while its lifetime lasts, or null. */
export async function activeChosenSite(siteId: string, now: number, tenantId?: string): Promise<ChosenSite | null> {
  const site = (await listChosenSites(tenantId)).find((s) => s.siteId === siteId);
  if (!site || siteExpired(site, now)) return null;
  return site;
}

/** The ids of chosen sites whose lifetime has run out at `now`. */
export async function expiredChosenSites(now: number, tenantId?: string): Promise<string[]> {
  return (await listChosenSites(tenantId)).filter((s) => siteExpired(s, now)).map((s) => s.siteId);
}
