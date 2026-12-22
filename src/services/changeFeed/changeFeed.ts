/**
 * The change feed: what changed in one mail folder or one SharePoint drive
 * since a cursor, for the server's own index sync and nothing else.
 *
 * It is not a tool and not a route. Nothing under functions/ or mcp/ imports
 * this module (src/__tests__/changeFeedNoSurface.test.ts holds that), so the
 * only caller is code running inside the server process.
 *
 * Each call returns one Graph page:
 *
 *  - `upsert`: the item exists and passed every rule this server applies to
 *    the matching live read, as the grant's owner, when the page was read;
 *  - `removed`: Graph reported it deleted (or moved out of the folder), or it
 *    changed and a rule now refuses it. The two look the same, so a rule is
 *    never revealed by the feed;
 *  - `cursor`: a handle for the next page, bound to this grant and source;
 *  - `complete`: true when the cursor is Graph's delta link, so the source is
 *    caught up and the next call returns only new changes;
 *  - `policyRevision`: the revision current when this page's rules were read.
 *
 * Every rule is applied before an id leaves. A rule that refuses the whole
 * source (service off, site not on the allow-list, a deny-listed folder, mail
 * indexing off for the owner) refuses the call, and no id comes back. A rule
 * that refuses one changed item turns it into `removed`. A rule that can't be
 * read refuses the call rather than judge without it.
 *
 * Mail is the grant owner's own mailbox only. The source binds the folder, not
 * a mailbox: there is no way to ask for another person's mail through it.
 * Mail ids are immutable ids throughout (immutableIds.ts).
 */

import { GraphError } from '@microsoft/microsoft-graph-client';
import { assertOpaqueId, encodeGraphId } from '../opaqueId.js';
import { loadDeniedPaths, matchesDenyList, matchesSearchDenyList } from '../denyList.js';
import { loadBlockedLabelIds } from '../labelPolicy.js';
import { LabelGate } from '../sensitivityLabels.js';
import { getAllowedSites, getEnabledServices } from '../serviceSettings.js';
import { isServiceDisabledForUser } from '../userServiceOverrides.js';
import { getMailConfig } from '../userMailConfig.js';
import { ChangeFeedRefused, isChangeFeedEnabled } from './config.js';
import { loadCursor, mintCursor, noteCursorUsed, purgeExpiredCursors, type CursorScope, type LinkKind } from './cursorStore.js';
import { checkFeedLink, initialFeedLink, type BoundSource } from './feedLink.js';
import { preferHeader, withImmutableIds, type GraphLike } from '../immutableIds.js';
import { getPolicyRevision } from './policyRevision.js';
import { GRANT_CONCURRENCY, limitToGrant } from './grantLimiter.js';
import { holdGrant } from './grantLease.js';
import { isExcludedFolder, isInWindow, type MailBounds } from '../mailBounds.js';

/**
 * An index grant: a narrowed, read-only session the sync loop acts through for
 * one person or reader account. `graph` must be a client holding that owner's
 * own delegated token.
 */
export interface FeedGrant {
  grantId: string;
  tenantId: string;
  ownerId: string;
  ownerEmail: string;
  graph: GraphLike;
  /**
   * The grant's own limits on the owner's mail: excluded folders are refused
   * whole and mail outside the window is reported `removed`. Set by the grant
   * (indexGrants/grantUse.ts), never by what the index sent.
   */
  bounds?: MailBounds;
  /**
   * Reads the blocked-label policy for this page in place of the feed's own
   * read, and may refuse the page by throwing. The site identity's cycle sets
   * it (siteIndex/siteUse.ts) so that its decision about the labels and the
   * page's label gate rest on the one read.
   */
  labelPolicy?: () => Promise<ReadonlySet<string>>;
}

export type FeedSource =
  | { kind: 'mailFolder'; folderId: string }
  | { kind: 'drive'; siteId: string; driveId: string };

export interface FeedChange {
  id: string;
  change: 'upsert' | 'removed';
  /** For an upsert, when Graph says the item last changed. */
  lastModified?: string;
  /** For a mail upsert, when it was received, so the sync loop can apply its own window. */
  received?: string;
}

export interface ChangePage {
  changes: FeedChange[];
  cursor: string;
  complete: boolean;
  policyRevision: number;
}

const MAIL_SELECT = 'id,lastModifiedDateTime,receivedDateTime';
const DRIVE_SELECT = 'id,name,file,folder,deleted,root,lastModifiedDateTime,parentReference';
/** Items per Graph page. Small enough that a page's per-item checks finish quickly. */
const PAGE_SIZE = 50;
/** The smallest and largest page a caller may ask for. */
const MIN_PAGE_SIZE = 1;
const MAX_PAGE_SIZE = 200;
/**
 * The width of this page's own worker pools. The limit itself is the grant's
 * shared limiter (grantLimiter.ts), which every Graph request below goes
 * through; sizing the pools to it only keeps them from queueing requests that
 * would wait for a slot anyway.
 */
const ITEM_CONCURRENCY = GRANT_CONCURRENCY;
/** The operation named on audit rows the label gate writes for the feed. */
export const FEED_AUDIT_OPERATION = 'index.change_feed';

function sourceKey(source: FeedSource): string {
  return source.kind === 'mailFolder' ? `mail:${source.folderId}` : `drive:${source.siteId}:${source.driveId}`;
}

function validate(grant: FeedGrant, source: FeedSource): void {
  try {
    assertOpaqueId(grant.grantId, 'grantId');
    assertOpaqueId(grant.ownerId, 'ownerId');
    assertOpaqueId(grant.tenantId, 'tenantId');
    if (source.kind === 'mailFolder') assertOpaqueId(source.folderId, 'folderId');
    else if (source.kind === 'drive') {
      assertOpaqueId(source.siteId, 'siteId');
      assertOpaqueId(source.driveId, 'driveId');
    } else throw new Error('unknown source kind');
  } catch (err) {
    throw new ChangeFeedRefused('source-refused', err instanceof Error ? err.message : 'invalid source');
  }
}

async function mapLimit<T, R>(items: T[], limit: number, fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into local arrays
      out[i] = await fn(items[i]);
    }
  });
  await Promise.all(workers);
  return out;
}

/** Read a policy, refusing the page when it can't be read. */
async function policy<T>(what: string, read: () => Promise<T>): Promise<T> {
  try {
    return await read();
  } catch (err) {
    if (err instanceof ChangeFeedRefused) throw err;
    throw new ChangeFeedRefused('policy-unavailable', `${what} could not be read`);
  }
}

async function assertServiceOn(grant: FeedGrant, service: 'mail' | 'sharepoint'): Promise<void> {
  const enabled = await policy('the enabled services', () => getEnabledServices(grant.tenantId));
  if (!enabled.includes(service)) throw new ChangeFeedRefused('source-refused', `the ${service} service is off`);
  const off = await policy('the owner\'s service overrides', () => isServiceDisabledForUser(grant.tenantId, grant.ownerId, service));
  if (off) throw new ChangeFeedRefused('source-refused', `the ${service} service is off for the grant's owner`);
}

function graphStatus(err: unknown): number | undefined {
  if (err instanceof GraphError) return err.statusCode;
  return (err as { statusCode?: number }).statusCode;
}

/**
 * Whole-source rules for a mail folder, checked on every page. Returns the
 * ids the folder may appear under in a Graph link.
 */
async function bindMailFolder(grant: FeedGrant, graph: GraphLike, folderId: string): Promise<BoundSource> {
  await assertServiceOn(grant, 'mail');
  // Read strictly, not through isMailIndexingDisabled: that reads a storage
  // failure as "off", which here would stop the source instead of retrying it.
  const mailConfig = await policy('the owner\'s mail indexing switch', () => getMailConfig(grant.tenantId, grant.ownerId));
  if (mailConfig.disable_mail_indexing === true) {
    throw new ChangeFeedRefused('source-refused', 'mail is off for the grant\'s owner');
  }
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  let folder: any;
  try {
    folder = await graph.api(`/me/mailFolders/${encodeGraphId(folderId, 'folderId')}`).select('id,displayName').get();
  } catch (err) {
    const status = graphStatus(err);
    if (status === 404 || status === 403) throw new ChangeFeedRefused('source-refused', 'the folder could not be read');
    throw err;
  }
  if (grant.bounds && isExcludedFolder(grant.bounds, folderId, typeof folder?.id === 'string' ? folder.id : undefined)) {
    throw new ChangeFeedRefused('source-refused', 'the folder is one a grant never reads');
  }
  const name = typeof folder?.displayName === 'string' ? folder.displayName : '';
  // Read fresh each page, not from the tools' name cache: a folder renamed into
  // a denied name is refused from its next page. Read strictly, as above:
  // isPathDenied reads a storage failure as denied.
  const denied = await policy('the mail deny list', () => loadDeniedPaths(grant.tenantId, grant.ownerId, 'mail'));
  if (!name || matchesDenyList(name, denied)) {
    throw new ChangeFeedRefused('source-refused', 'the folder is not readable under the deny list');
  }
  const ids = [folderId];
  if (typeof folder?.id === 'string' && folder.id !== folderId) ids.push(folder.id);
  return { kind: 'mailFolder', ownerId: grant.ownerId, folderIds: ids };
}

/** Whole-source rules for a SharePoint drive, checked on every page. */
async function bindDrive(grant: FeedGrant, graph: GraphLike, siteId: string, driveId: string): Promise<BoundSource> {
  await assertServiceOn(grant, 'sharepoint');
  // An index reads only sites an administrator put on the allow-list. An empty
  // list lets the live tools see every site; it lets the feed see none.
  const allowed = await policy('the site allow-list', () => getAllowedSites(grant.tenantId));
  if (!allowed.some((s) => s.id === siteId)) {
    throw new ChangeFeedRefused('source-refused', 'the site is not on the allow-list');
  }
  try {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const drive: any = await graph.api(`/sites/${encodeGraphId(siteId, 'siteId')}/drives/${encodeGraphId(driveId, 'driveId')}`).select('id').get();
    if (drive?.id !== driveId) throw new ChangeFeedRefused('source-refused', 'the drive is not in that site');
  } catch (err) {
    if (err instanceof ChangeFeedRefused) throw err;
    const status = graphStatus(err);
    if (status === 404 || status === 403) throw new ChangeFeedRefused('source-refused', 'the drive is not in that site');
    throw err;
  }
  return { kind: 'drive', driveId };
}

/**
 * The page's label gate, holding the blocked labels this page already read.
 * The gate never reads the policy again, so it can't fail mid-page and turn
 * every changed item into a removal.
 */
function labelGate(grant: FeedGrant, blocked: ReadonlySet<string>): LabelGate {
  return new LabelGate({
    tenantId: grant.tenantId,
    session: { tenantId: grant.tenantId, userId: grant.ownerId, email: grant.ownerEmail },
    subject: grant.ownerId,
    operation: FEED_AUDIT_OPERATION,
    source: 'sync',
    blocked,
    concurrency: ITEM_CONCURRENCY,
  });
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type GraphItem = any;

async function judgeMail(grant: FeedGrant, gate: LabelGate, graph: GraphLike, items: GraphItem[]): Promise<FeedChange[]> {
  const changes: FeedChange[] = [];
  const candidates: GraphItem[] = [];
  for (const item of items) {
    if (typeof item?.id !== 'string' || item.id === '') continue;
    if (item['@removed']) changes.push({ id: item.id, change: 'removed' });
    // Outside the grant's window: reported as gone, and its label isn't read.
    else if (grant.bounds && !isInWindow(grant.bounds, item.receivedDateTime)) changes.push({ id: item.id, change: 'removed' });
    else candidates.push(item);
  }
  const kept = new Set((await gate.filterOutlookItems(graph, '/me/messages', candidates)).map((m) => m.id));
  for (const m of candidates) {
    if (kept.has(m.id)) changes.push({ id: m.id, change: 'upsert', lastModified: m.lastModifiedDateTime, received: m.receivedDateTime });
    else changes.push({ id: m.id, change: 'removed' });
  }
  return changes;
}

async function judgeDrive(grant: FeedGrant, gate: LabelGate, graph: GraphLike, driveId: string, items: GraphItem[]): Promise<FeedChange[]> {
  const denied = await policy('the SharePoint deny list', () => loadDeniedPaths(grant.tenantId, grant.ownerId, 'sharepoint'));
  const drivePath = `/drives/${encodeGraphId(driveId, 'driveId')}`;
  const changes: FeedChange[] = [];
  const files: GraphItem[] = [];
  for (const item of items) {
    if (typeof item?.id !== 'string' || item.id === '') continue;
    if (item.deleted) changes.push({ id: item.id, change: 'removed' });
    else if (item.file && !item.root) files.push(item);
    // Folders and the root carry nothing to index and are not reported.
  }
  // Delta does not return a path, and the deny list is path-based, so each
  // changed file is read once for its place in the drive.
  const located = await mapLimit(files, ITEM_CONCURRENCY, async (item): Promise<GraphItem | null> => {
    try {
      const meta: GraphItem = await graph.api(`${drivePath}/items/${encodeGraphId(item.id, 'itemId')}`).select('id,name,file,size,parentReference').get();
      if (meta?.id !== item.id || !meta.file || meta.parentReference?.driveId !== driveId) return null;
      const path = `${meta.parentReference?.path ?? ''}/${meta.name ?? ''}`;
      if (!meta.parentReference?.path || !meta.name) return null;
      if (matchesSearchDenyList(path, denied) || matchesDenyList(meta.name, denied)) return null;
      return { ...item, name: meta.name, size: meta.size };
    } catch (err) {
      const status = graphStatus(err);
      // Gone or no longer readable by the owner: refused. Anything else is
      // transient; the page fails and the same cursor is tried again.
      if (status === 404 || status === 403) return null;
      throw err;
    }
  });
  const allowedByPath = located.filter((x): x is GraphItem => x !== null);
  // Judged as a listing: the label Graph reports, without reading each file's
  // bytes. The feed hands back ids only, and the batch read judges the label
  // inside a file before any of its content reaches the index (index-batch.md).
  const kept = new Set((await gate.filterDriveItems(graph, allowedByPath, (it: GraphItem) => `${drivePath}/items/${encodeGraphId(it.id, 'itemId')}`, 'listing')).map((f) => f.id));
  for (const f of files) {
    if (kept.has(f.id)) changes.push({ id: f.id, change: 'upsert', lastModified: f.lastModifiedDateTime });
    else changes.push({ id: f.id, change: 'removed' });
  }
  return changes;
}

/**
 * One page of changes for `source`, as `grant`'s owner. Pass no cursor to
 * start the source from the beginning (a full walk), and the returned cursor
 * after that. `pageSize` asks Graph for at most that many items a page; the
 * sync loop asks for no more than one index write takes, so a page is never
 * split across writes.
 */
export async function readChanges(grant: FeedGrant, source: FeedSource, cursor?: string, now: number = Date.now(), opts: { pageSize?: number } = {}): Promise<ChangePage> {
  if (!isChangeFeedEnabled()) throw new ChangeFeedRefused('disabled', 'the change feed is off on this instance');
  validate(grant, source);
  const pageSize = opts.pageSize ?? PAGE_SIZE;
  if (!Number.isSafeInteger(pageSize) || pageSize < MIN_PAGE_SIZE || pageSize > MAX_PAGE_SIZE) throw new Error('pageSize must be a whole number from 1 to 200');
  const scope: CursorScope = { grantId: grant.grantId, ownerId: grant.ownerId, source: sourceKey(source) };

  // The cursor first: a substituted cursor is refused before any Graph call.
  const stored = cursor === undefined ? null : await loadCursor(scope, cursor, now);

  // One process reads a grant at a time, across replicas, before any Graph call.
  const { fence, release } = await holdGrant(grant.grantId);
  try {
    // The revision before the rules, so a page never claims a newer one than it was judged by.
    const policyRevision = await policy('the policy revision', () => getPolicyRevision());
    // Every Graph request this page sends, from any phase, holds one of the
    // grant's two slots, shared with every other page read for the grant, and
    // goes only while this process holds the grant's lease.
    const limited = limitToGrant(grant.graph, grant.grantId, fence);
    const graph = withImmutableIds(limited);
    // The label policy is read once up front, before any Graph call, and
    // handed to the gate, so an unreadable policy refuses the page instead of
    // turning every changed item into a removal.
    const blocked = grant.labelPolicy
      ? await grant.labelPolicy()
      : await policy('the blocked-label policy', () => loadBlockedLabelIds(grant.tenantId, grant.ownerId));
    const bound = source.kind === 'mailFolder'
      ? await bindMailFolder(grant, graph, source.folderId)
      : await bindDrive(grant, graph, source.siteId, source.driveId);
    const gate = labelGate(grant, blocked);

    const raw = stored ? stored.link : initialFeedLink(bound, source.kind === 'mailFolder' ? MAIL_SELECT : DRIVE_SELECT);
    const link = checkFeedLink(raw, bound);
    if (!link) throw new ChangeFeedRefused('link-refused', 'the stored link is not this source\'s delta feed on Graph');

    let page: GraphItem;
    try {
      page = await limited.api(link).header('Prefer', preferHeader(`odata.maxpagesize=${pageSize}`)).get();
    } catch (err) {
      const status = graphStatus(err);
      if (status === 410) throw new ChangeFeedRefused('resync-required', 'Graph no longer recognises this position');
      throw err;
    }

    const nextRaw = page?.['@odata.nextLink'] ?? page?.['@odata.deltaLink'];
    const kind: LinkKind = page?.['@odata.nextLink'] ? 'next' : 'delta';
    const next = checkFeedLink(nextRaw, bound);
    if (!next) throw new ChangeFeedRefused('link-refused', 'Graph returned a link that is not this source\'s delta feed');

    const items: GraphItem[] = Array.isArray(page?.value) ? page.value : [];
    const changes = source.kind === 'mailFolder'
      ? await judgeMail(grant, gate, graph, items)
      : await judgeDrive(grant, gate, graph, source.driveId, items);

    // A request the fence held back may have been read as a refused item on
    // the way (the label gate does that), which would report it removed.
    // The fence remembers, so the page is refused here instead.
    fence.assertCanSend();
    const handle = await mintCursor(scope, next, kind, stored?.handle ?? '', now);
    if (stored) await noteCursorUsed(scope, stored, now);
    await purgeExpiredCursors(grant.grantId, now);
    return { changes, cursor: handle, complete: kind === 'delta', policyRevision };
  } finally {
    await release();
  }
}
