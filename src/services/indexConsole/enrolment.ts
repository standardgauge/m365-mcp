import { indexGrantsEnabled } from '../indexGrants/config.js';
import { describeGrant, grantExpiresAtMs } from '../indexGrants/grantStore.js';
import type { IndexEnrolment } from '../meaningSearch.js';
import { listChosenSites, siteExpired } from './chosenSites.js';
import { covers } from './indexCalls.js';
import { heldTargets } from './requests.js';

/**
 * What search may send to the index, from what the console recorded
 * (meaningSearch.ts, IndexEnrolment).
 *
 *  - A person's mailbox: they hold a grant that hasn't run out, and no clear
 *    covering it is waiting for the index.
 *  - A site: an administrator chose it, its length hasn't run out, and no clear
 *    covering it is waiting.
 *
 * With grants off this enrols nothing, exactly as before the console existed.
 * When anything here can't be read, nothing is enrolled: the answer is by
 * keyword, never a search over a target that might be being cleared.
 */
export const consoleEnrolment: IndexEnrolment = {
  async mailboxEnrolled(tenantId, userId) {
    if (!indexGrantsEnabled()) return false;
    try {
      const target = { kind: 'mailbox', owner: userId.toLowerCase() } as const;
      const held = await heldTargets(tenantId);
      if (held.firm || held.targets.some((t) => covers(t, target))) return false;
      const grant = await describeGrant(tenantId, userId);
      if (!grant) return false;
      const expiry = grantExpiresAtMs(grant);
      return expiry === null || Date.now() < expiry;
    } catch {
      return false;
    }
  },
  async enrolledSites(tenantId) {
    if (!indexGrantsEnabled()) return [];
    try {
      const held = await heldTargets(tenantId);
      if (held.firm) return [];
      const now = Date.now();
      return (await listChosenSites(tenantId))
        .filter((s) => !siteExpired(s, now))
        .map((s) => s.siteId)
        .filter((site) => !held.targets.some((t) => covers(t, { kind: 'site', site })));
    } catch {
      return [];
    }
  },
};
