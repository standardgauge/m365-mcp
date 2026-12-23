/**
 * Reading chosen sites: the sync copy's loop, and nothing else.
 *
 * startSiteCycle is the one way in. Nothing under functions/ or mcp/ imports
 * this module (src/__tests__/siteIndexNoSurface.test.ts holds that), and it
 * refuses to run anywhere but the sync copy, so no request can reach the
 * site identity: there is no route, no tool and no bearer.
 *
 * Starting a cycle checks, in order: chosen sites are on; this is the sync
 * copy and holds neither session store key; an administrator hasn't suspended
 * the sync copy (the switch in the stop record); the tripwire has never opened
 * anything; both permission alert rules are live (alertGate.ts); the tripwire
 * passes now (tripwire.ts); and, while any label is blocked, label support is
 * proved (labelProof.ts), with an audit row written before each read of the
 * proof site. A cycle lasts CYCLE_MS. After that it refuses every read and the
 * loop starts a new one, which runs the tripwire again. The first two checks
 * run again before every openSite and every operation, so turning chosen sites
 * off stops a running cycle before its next Graph call. So does the label
 * policy, in a cycle that started with no label blocked and so proved nothing:
 * once a label is blocked, it refuses every read until a new cycle proves
 * label support.
 *
 * A cycle opens one chosen site at a time. The sync copy must not be
 * suspended, and no clear covering the site or the whole firm may be waiting for the index (the holds in the stop record), and
 * the site must be on the chosen
 * list within its lifetime, under the opt-in number the index named, and on
 * the allow-list, and Graph must let the
 * identity list its drives, every page of them; the audit row naming the
 * site is written before that list is asked for. Its session offers three operations, each on one
 * of the site's own drives: the change feed, the batch read and the batch
 * check. Before each one it checks that chosen sites are still on and this is
 * still the sync copy, then the cycle, the tripwire record, the switch, the holds and the
 * chosen list again, under the opt-in number the site was opened with, and writes its audit row naming the site; any of those
 * failing refuses it. Each runs through a Graph client that reads only that
 * site's drives (siteGraph.ts), never through what the index sent, and under
 * the same allow-list, deny-list and blocked labels as every other read. The
 * deny lists and labels are the administrator's: the identity is nobody, so no
 * personal list applies to it.
 */

import { createHash } from 'crypto';
import { logAccessStrict } from '../auditLog.js';
import { readChanges, type ChangePage, type FeedGrant } from '../changeFeed/changeFeed.js';
import { batchCheck, batchRead, type CheckOutcome, type IndexBatchContext, type ReadOutcome } from '../indexBatch.js';
import { loadBlockedLabelIds } from '../labelPolicy.js';
import { GrantRefused } from '../indexGrants/config.js';
import { holdCoveringSite, readControl, type ControlState } from '../indexGrants/stopRecord.js';
import { encodeGraphId } from '../opaqueId.js';
import { getAllowedSites } from '../serviceSettings.js';
import { activeChosenSite } from './chosenSites.js';
import {
  alertRules,
  assertSiteSyncCopy,
  CYCLE_MS,
  labelProofSettings,
  requireSiteIndexEnabled,
  SITE_DENY_SUBJECT,
  SiteRefused,
  siteTenant,
  syncIdentity,
  tripwireTargets,
} from './config.js';
import { assertAlertsLive } from './alertGate.js';
import { proveLabelSupport } from './labelProof.js';
import { identityGraph, restrictToSite, type GraphLike } from './siteGraph.js';
import { assertNotTripped, runTripwire } from './tripwire.js';

/** One drive of a chosen site, by Graph drive id. */
export interface SiteDrive { driveId: string }

/** What the sync loop holds while it reads one chosen site. */
export interface SiteSession {
  readonly siteId: string;
  readonly driveIds: readonly string[];
  /** One change feed page for a drive, of at most `pageSize` items when given. */
  readChanges(drive: SiteDrive, cursor?: string, pageSize?: number): Promise<ChangePage>;
  /** Clean chunks for up to 20 files in a drive. */
  batchRead(drive: SiteDrive, itemIds: readonly string[]): Promise<ReadOutcome[]>;
  /** Allowed or removed for up to 20 files in a drive. */
  batchCheck(drive: SiteDrive, itemIds: readonly string[], labelChecks?: ReadonlyMap<string, string>): Promise<CheckOutcome[]>;
}

/** One sync cycle: every gate has passed, for CYCLE_MS. */
export interface SiteCycle {
  readonly startedAt: number;
  readonly endsAt: number;
  /**
   * Open a chosen site for one work, under the opt-in number the index named.
   * The site's chosen row must carry that number at the open and before every
   * operation, so a renewal while the work runs refuses its next read.
   */
  openSite(siteId: string, optInNumber: number): Promise<SiteSession>;
}

/** The id the change feed keys a site's cursors and lease on. Not a grant: nothing is stored under it but cursors. */
export function siteFeedId(siteId: string): string {
  return `site-${createHash('sha256').update(siteId).digest('hex').slice(0, 32)}`;
}

async function audit(tenantId: string, operation: string, resource: string): Promise<void> {
  try {
    await logAccessStrict({ tenantId, userId: SITE_DENY_SUBJECT, userEmail: '', operation, resource, result: 'allowed', reason: 'site identity', source: 'sync' });
  } catch (err) {
    throw new SiteRefused('audit-unavailable', `the audit row could not be written: ${err instanceof Error ? err.message : String(err)}`);
  }
}

/** Most pages of the site's drive list one cycle follows before it refuses the site. */
export const MAX_DRIVE_PAGES = 50;

function drivePath(url: string): string | null {
  try {
    return decodeURIComponent(new URL(url, 'https://graph.microsoft.com').pathname).replace(/^\/v1\.0(?=\/)/, '');
  } catch {
    return null;
  }
}

/**
 * The site's own drive ids, as Graph lists them to the identity. The list is a
 * Graph collection and may come in pages (https://learn.microsoft.com/en-us/graph/paging):
 * every `@odata.nextLink` is followed until a page arrives without one. A list
 * that can't be proved complete refuses the site, since the administrator
 * confirmed that everything in it is indexed: a page without a `value` list, a
 * drive without an id, a next link that leaves the list or repeats a page, and
 * a walk that runs out of pages. A next link that is present but null, empty or
 * not Graph v1.0 refuses too.
 */
async function siteDrives(raw: GraphLike, siteId: string): Promise<Set<string>> {
  const client = restrictToSite(raw, siteId, null);
  const first = `/sites/${encodeGraphId(siteId, 'siteId')}/drives`;
  const collection = drivePath(first);
  const incomplete = (why: string) => new SiteRefused('record-unavailable', `the site's drives could not be listed in full: ${why}`);
  const ids = new Set<string>();
  const seen = new Set<string>();
  let next: string = first;
  for (let page = 0; page < MAX_DRIVE_PAGES; page++) {
    seen.add(next);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    let res: any;
    try {
      res = page === 0 ? await client.api(first).select('id').get() : await client.api(next).get();
    } catch (err) {
      if (err instanceof SiteRefused) throw err;
      const status = (err as { statusCode?: number } | null)?.statusCode;
      if (status === 403 || status === 404) throw new SiteRefused('site-not-granted', 'Graph refuses the site to the identity; grant it first');
      throw new SiteRefused('record-unavailable', `the site's drives could not be listed (${status ?? 'error'})`);
    }
    if (!Array.isArray(res?.value)) throw incomplete(`page ${page + 1} has no value list`);
    for (const d of res.value) {
      if (typeof d?.id !== 'string' || !d.id) throw incomplete(`page ${page + 1} has a drive without an id`);
      ids.add(d.id);
    }
    // Absent ends the list; a next link present but null isn't Graph's shape and refuses below.
    if (!Object.prototype.hasOwnProperty.call(res, '@odata.nextLink')) return ids;
    const link: unknown = res['@odata.nextLink'];
    if (typeof link !== 'string' || !link.startsWith('https://graph.microsoft.com/v1.0/')) throw incomplete(`page ${page + 1} has a next link that isn't Graph v1.0`);
    if (drivePath(link) !== collection) throw incomplete(`page ${page + 1}'s next link leaves the drive list`);
    if (seen.has(link)) throw incomplete(`page ${page + 1}'s next link repeats a page already read`);
    next = link;
  }
  throw incomplete(`still paging after ${MAX_DRIVE_PAGES} pages`);
}

/**
 * The stop record's control rows, read once for the switch and the holds.
 * Index grants off means no site is chosen; rows that can't be read refuse.
 */
async function readSiteControl(tenantId: string): Promise<ControlState> {
  try {
    return await readControl(tenantId);
  } catch (err) {
    if (err instanceof GrantRefused && err.reason === 'disabled') throw new SiteRefused('disabled', 'index grants are off, so no site is chosen');
    throw new SiteRefused('record-unavailable', 'the stop record\'s switch and holds could not be read');
  }
}

/** Refuse while an administrator has suspended the sync copy. A switch row this build can't read counts as suspended (stopRecord.ts). */
function refuseIfSuspended(control: ControlState): void {
  if (control.suspend.suspended) throw new SiteRefused('suspended', 'an administrator has suspended the sync copy');
}

/**
 * The sync copy isn't suspended, and no clear covering the site, or the whole
 * firm, is waiting for the index. Suspend is the administrator's containment
 * switch (docs/index-console.md, "Suspend and end all"): while it is on no
 * site is read, and the chosen row is kept, so Resume brings the reads back
 * without the site being chosen again. The console writes a hold before
 * anything else and releases it only once the index has recorded the clear
 * (indexConsole/requests.ts), so until then the site is read by nobody. A
 * rebuild keeps the site's chosen row, so this is the only thing that stops
 * its reads meanwhile. A hold row this build can't read covers everything
 * (stopRecord.ts), and control rows that can't be read at all refuse the read.
 */
async function requireNotSuspendedOrHeld(tenantId: string, siteId: string): Promise<void> {
  const control = await readSiteControl(tenantId);
  refuseIfSuspended(control);
  if (holdCoveringSite(control.holds, siteId)) throw new SiteRefused('held', 'a clear covering this site is waiting for the index');
}

/** The sync copy isn't suspended, no clear holds the site, it is chosen and within its lifetime, under `optInNumber` when given, and on the allow-list. */
async function requireChosenAndAllowed(tenantId: string, siteId: string, now: number, optInNumber?: number): Promise<void> {
  await requireNotSuspendedOrHeld(tenantId, siteId);
  const chosen = await activeChosenSite(siteId, now, tenantId);
  if (!chosen) throw new SiteRefused('site-not-chosen', 'the site is not chosen, or its lifetime has run out');
  if (optInNumber !== undefined && chosen.optInNumber !== optInNumber) {
    throw new SiteRefused('opt-in-mismatch', `the work was named under opt-in ${optInNumber}, the site is chosen under ${chosen.optInNumber}`);
  }
  let allowed: Array<{ id: string }>;
  try {
    allowed = await getAllowedSites(tenantId);
  } catch {
    throw new SiteRefused('record-unavailable', 'the allow-list could not be read');
  }
  if (!allowed.some((s) => s.id === siteId)) throw new SiteRefused('site-not-allowed', 'the site is not on the allow-list');
}

/**
 * Start a sync cycle. Throws SiteRefused naming the first gate that failed;
 * nothing is read from any chosen site unless every gate passes.
 */
export async function startSiteCycle(input: { tenantId?: string; now?: () => number } = {}): Promise<SiteCycle> {
  requireSiteIndexEnabled();
  assertSiteSyncCopy();
  // Settings first, so a deployment missing one refuses before anything is called.
  const identity = syncIdentity();
  const targets = tripwireTargets();
  const rules = alertRules();
  const proof = labelProofSettings();
  const clock = input.now ?? Date.now;
  const tenantId = siteTenant(input.tenantId);

  // Suspended: nothing runs, not even the tripwire's reads, until Resume.
  refuseIfSuspended(await readSiteControl(tenantId));
  await assertNotTripped(tenantId);
  await assertAlertsLive({ clientId: identity.clientId, principalId: identity.principalId, rules, now: clock() });
  const raw = identityGraph(identity.clientId);
  await runTripwire(raw, targets, clock(), tenantId);

  const loadBlocked = async (): Promise<ReadonlySet<string>> => {
    try {
      return await loadBlockedLabelIds(tenantId, SITE_DENY_SUBJECT);
    } catch {
      throw new SiteRefused('record-unavailable', 'the blocked-label policy could not be read');
    }
  };
  // Whether this cycle proved label support. A cycle that started with no
  // label blocked didn't, so it reads the policy again before every operation
  // and stops once a label is blocked; only a new cycle can prove support.
  const labelsProved = (await loadBlocked()).size > 0;
  if (labelsProved) {
    if (!proof) throw new SiteRefused('label-proof-missing', 'a label is blocked and no label proof is configured');
    await requireChosenAndAllowed(tenantId, proof.siteId, clock()).catch((err: unknown) => {
      throw new SiteRefused('label-proof-missing', `the proof files' site can't be read: ${err instanceof Error ? err.message : String(err)}`);
    });
    // The proof reads the proof site too, so each read is audited before it is sent.
    await audit(tenantId, 'index.label_proof', `site:${proof.siteId}`);
    const drives = await siteDrives(raw, proof.siteId);
    if (!drives.has(proof.driveId)) throw new SiteRefused('label-proof-missing', 'the proof drive is not one of the proof site\'s drives');
    for (const itemId of [proof.wordItemId, proof.pdfItemId]) {
      await audit(tenantId, 'index.label_proof_read', `site:${proof.siteId}/drive:${proof.driveId}/item:${itemId}`);
    }
    await proveLabelSupport(restrictToSite(raw, proof.siteId, drives), proof);
  }

  // In a cycle without a proof: the blocked labels, refusing once there are any.
  const unprovedLabels = async (): Promise<ReadonlySet<string>> => {
    const blocked = await loadBlocked();
    if (blocked.size > 0) {
      throw new SiteRefused('label-proof-missing', 'a label was blocked after this cycle started without a label proof; start a new cycle');
    }
    return blocked;
  };

  const startedAt = clock();
  const endsAt = startedAt + CYCLE_MS;
  // Every operation rechecks the switch and the copy, so turning chosen sites
  // off, or a session store key appearing, stops a running cycle at its next
  // operation rather than when the cycle ends. A cycle without a label proof
  // rechecks the label policy the same way.
  const live = async (): Promise<number> => {
    requireSiteIndexEnabled();
    assertSiteSyncCopy();
    const now = clock();
    if (now >= endsAt) throw new SiteRefused('cycle-ended', 'the cycle\'s tripwire is too old; start a new cycle');
    await assertNotTripped(tenantId);
    if (!labelsProved) await unprovedLabels();
    return now;
  };

  return Object.freeze({
    startedAt,
    endsAt,
    async openSite(siteId: string, optInNumber: number): Promise<SiteSession> {
      if (typeof siteId !== 'string' || !siteId) throw new SiteRefused('site-not-chosen', 'name a chosen site');
      if (!Number.isSafeInteger(optInNumber)) throw new SiteRefused('opt-in-mismatch', 'name the opt-in number the site is chosen under');
      await requireChosenAndAllowed(tenantId, siteId, await live(), optInNumber);
      // Listing the drives is the first read of the site, so the row comes first.
      await audit(tenantId, 'index.site_open', `site:${siteId}`);
      const drives = await siteDrives(raw, siteId);
      const graph = restrictToSite(raw, siteId, drives);

      const before = async (operation: string, drive: SiteDrive): Promise<string> => {
        const driveId = drive?.driveId;
        if (typeof driveId !== 'string' || !drives.has(driveId)) throw new SiteRefused('drive-refused', 'the drive is not one of the chosen site\'s own');
        await requireChosenAndAllowed(tenantId, siteId, await live(), optInNumber);
        await audit(tenantId, operation, `site:${siteId}/drive:${driveId}`);
        return driveId;
      };
      // The check before each operation and the operation's own label read
      // are separate reads, and a label can be blocked between them. So in a
      // cycle without a proof the operation reads the policy through
      // unprovedLabels too, before its first Graph call, and its label gate
      // judges by that same read: the operation refuses, or runs with no label
      // blocked, never under a blocked set the cycle didn't check.
      const labelPolicy = labelsProved ? undefined : unprovedLabels;
      const feedGrant: FeedGrant = { grantId: siteFeedId(siteId), tenantId, ownerId: SITE_DENY_SUBJECT, ownerEmail: '', graph, labelPolicy };
      const batchCtx: IndexBatchContext = { graph, tenantId, owner: { userId: SITE_DENY_SUBJECT, email: '' }, labelPolicy };

      return Object.freeze({
        siteId,
        driveIds: Object.freeze([...drives]),
        async readChanges(drive: SiteDrive, cursor?: string, pageSize?: number) {
          const driveId = await before('index.site_changes', drive);
          return readChanges(feedGrant, { kind: 'drive', siteId, driveId }, cursor, clock(), pageSize === undefined ? {} : { pageSize });
        },
        async batchRead(drive: SiteDrive, itemIds: readonly string[]) {
          const driveId = await before('index.site_read', drive);
          return batchRead(batchCtx, { kind: 'drive', siteId, driveId }, itemIds);
        },
        async batchCheck(drive: SiteDrive, itemIds: readonly string[], labelChecks?: ReadonlyMap<string, string>) {
          const driveId = await before('index.site_check', drive);
          return batchCheck(batchCtx, { kind: 'drive', siteId, driveId }, itemIds, labelChecks);
        },
      });
    },
  });
}
