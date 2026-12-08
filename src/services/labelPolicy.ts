/**
 * The sensitivity labels an agent may not read, for one request.
 *
 * Blocked labels are deny entries of type `label` (denyList.ts), so they come
 * from the same three places as every other deny entry: the deployment default
 * (`DEFAULT_BLOCKED_SENSITIVITY_LABELS`), the administrator's global list, and
 * the per-user lists of every subject the request acts for, which include the
 * agent key it authenticated with. A user or a key can add labels; only an
 * administrator can remove the global ones.
 *
 * Its own module so the label gate (sensitivityLabels.ts) can be pointed at a
 * fixed policy in tests without replacing the whole deny-list module.
 */

import { loadDeniedPaths, normalizeLabelId, type DenySubject } from './denyList.js';

/**
 * Lower-case label ids blocked for this tenant and these subjects. Throws when
 * storage can't be read; the caller fails closed. Entries that are not GUIDs
 * (only possible from the env default, since the routes refuse them) are dropped
 * with a warning rather than matched.
 */
export async function loadBlockedLabelIds(tenantId: string, subject: DenySubject): Promise<ReadonlySet<string>> {
  const raw = await loadDeniedPaths(tenantId, subject, 'label');
  const ids = new Set<string>();
  for (const value of raw) {
    const id = normalizeLabelId(value);
    if (id) ids.add(id);
    else console.warn(`[labelPolicy] Ignoring blocked-label entry that is not a label id: ${JSON.stringify(value)}`);
  }
  return ids;
}
