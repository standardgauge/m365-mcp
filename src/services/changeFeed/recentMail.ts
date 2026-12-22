/**
 * The newest messages in one folder that changed inside a window, by id, for
 * the index's weekly presence check (docs/index-sync.md, "The weekly presence
 * check").
 *
 * One request, one page: the folder's messages whose last change falls in the
 * window and that were received inside the grant's mail window, newest first,
 * ids and times only. Nothing else about a message is read here, and nothing
 * at all about mail received before the grant's window (threat model 20.9).
 * A message received long ago changes whenever it is flagged or moved, so the
 * change window alone would list it. Whether policy allows it and whether it has text is
 * the batch read's call (indexBatch.ts), made afterwards on the ids this
 * returns. Ids are immutable ids, the kind the change feed hands the index.
 */

import { ChangeFeedRefused } from './config.js';
import { withImmutableIds, type GraphLike } from '../immutableIds.js';
import { encodeGraphId } from '../opaqueId.js';
import { isInWindow, type MailBounds } from '../mailBounds.js';

/** Most ids one call returns: one batch read's worth. */
export const RECENT_MAIL_MAX = 20;

/** Changed at or after `changedAfter` and at or before `changedBefore`, both UTC ISO 8601. */
export interface ChangeWindow {
  changedAfter: string;
  changedBefore: string;
}

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

/**
 * Up to `top` ids of messages in `folderId` that changed inside `window` and
 * were received on or after `bounds.receivedOnOrAfter`, newest first. A row
 * Graph returns outside either window, or without an id, a change time or a
 * received time, is left out rather than trusted. A page that isn't a list
 * throws ChangeFeedRefused (`graph-malformed`); a failed request throws what
 * Graph threw.
 */
export async function recentMail(
  graph: GraphLike,
  folderId: string,
  window: ChangeWindow,
  top: number,
  bounds: Pick<MailBounds, 'receivedOnOrAfter'>,
): Promise<string[]> {
  if (!Number.isSafeInteger(top) || top < 1 || top > RECENT_MAIL_MAX) throw new Error(`top must be 1 to ${RECENT_MAIL_MAX}`);
  const after = Date.parse(window.changedAfter);
  const before = Date.parse(window.changedBefore);
  if (Number.isNaN(after) || Number.isNaN(before) || after > before) throw new Error('the window must be two times, the earlier first');
  const oldest = Date.parse(bounds?.receivedOnOrAfter ?? '');
  if (Number.isNaN(oldest)) throw new Error('the grant\'s mail window must be a time');
  const from = new Date(after).toISOString();
  const to = new Date(before).toISOString();
  const received = new Date(oldest).toISOString();
  // Graph takes $orderby with $filter only when the ordered property is filtered on first, as here.
  const page: unknown = await withImmutableIds(graph)
    .api(`/me/mailFolders/${encodeGraphId(folderId, 'folderId')}/messages`)
    .select('id,lastModifiedDateTime,receivedDateTime')
    .filter(`lastModifiedDateTime ge ${from} and lastModifiedDateTime le ${to} and receivedDateTime ge ${received}`)
    .orderby('lastModifiedDateTime desc')
    .top(top)
    .get();
  if (!isObject(page) || !Array.isArray(page.value)) throw new ChangeFeedRefused('graph-malformed', 'Graph returned a message page with no list of messages');
  const ids: string[] = [];
  const seen = new Set<string>();
  for (const row of page.value) {
    if (!isObject(row) || typeof row.id !== 'string' || !row.id || row.id.length > 1024 || seen.has(row.id)) continue;
    const changed = typeof row.lastModifiedDateTime === 'string' ? Date.parse(row.lastModifiedDateTime) : NaN;
    if (Number.isNaN(changed) || changed < after || changed > before) continue;
    if (!isInWindow({ excludedFolderIds: new Set(), receivedOnOrAfter: received }, row.receivedDateTime)) continue;
    seen.add(row.id);
    ids.push(row.id);
    if (ids.length === top) break;
  }
  return ids;
}
