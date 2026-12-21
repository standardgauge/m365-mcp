/**
 * The mail folders an index grant walks for its owner's mailbox, after
 * policy: the whole list the sync loop sends the index before it writes
 * anything for a mailbox (docs/index-sync.md).
 *
 * A folder is on the list only when every rule the change feed applies to it
 * as a whole source passes now, so the list never names a folder the feed
 * would refuse:
 *
 *  - the `mail` service is on for the tenant and not off for the owner;
 *  - the owner's mail indexing switch is not off;
 *  - the folder is not one a grant never reads (Junk Email, Deleted Items,
 *    Drafts), by Graph's well-known name or the mailbox's own id for it;
 *  - the folder's display name is not on the mail deny list.
 *
 * Folders under an excluded or denied folder are not listed either, so
 * nothing is read from inside one, not even its children's ids. That is
 * narrower than the live tools, which judge each folder by its own name.
 *
 * Every rule is read strictly: one that can't be read refuses the whole list
 * (`policy-unavailable`) rather than send a list judged without it, because a
 * list that is short by a folder reads to the index as that folder gone. Graph's
 * answer is read the same way: a page with no `value` array, or a folder with
 * no id, no name or an unreadable child count, refuses the whole list
 * (`graph-malformed`) rather than leave that folder off it. So does a
 * continuation that is there but unusable (null, not a string, empty, one the
 * walk was already given, or one that leads to any listing but the one being
 * paged), or a walk that runs past its page bound: a list cut short by a bad
 * link is as wrong as one with a bad row, a link that repeats would otherwise
 * be followed for ever, and a link into another listing would read that
 * listing's folders as the rest of this one.
 *
 * `beforePage`, when given, runs before every page is requested, the first
 * and each continuation alike, so a caller's deadline or stop ends the walk
 * before its next read rather than after the whole traversal returns.
 */

import { GraphError } from '@microsoft/microsoft-graph-client';
import { encodeGraphId } from '../opaqueId.js';
import { loadDeniedPaths, matchesDenyList } from '../denyList.js';
import { getEnabledServices } from '../serviceSettings.js';
import { isServiceDisabledForUser } from '../userServiceOverrides.js';
import { getMailConfig } from '../userMailConfig.js';
import { isExcludedFolder, type MailBounds } from '../mailBounds.js';
import { ChangeFeedRefused } from './config.js';
import type { GraphLike } from './immutableIds.js';

/** Folders per Graph page. */
const PAGE_SIZE = 100;

const GRAPH_ORIGIN = 'https://graph.microsoft.com';
const GRAPH_BASE = `${GRAPH_ORIGIN}/v1.0`;

export type MailSourceList =
  | { overLimit: false; folderIds: string[] }
  /** More folders than `limit` pass policy. No ids: the index is told the list is over its limit and nothing else. */
  | { overLimit: true };

interface FolderRow {
  id: string;
  displayName: string;
  childFolderCount: number;
}

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}

function malformed(detail: string): ChangeFeedRefused {
  return new ChangeFeedRefused('graph-malformed', detail);
}

/** A page's rows, every one whole, or a refusal. Never a shorter list. */
function rowsOf(page: unknown): FolderRow[] {
  const value = (page as { value?: unknown } | null)?.value;
  if (!Array.isArray(value)) throw malformed('Graph returned a folder page with no value list');
  return value.map((row: unknown) => {
    const r = (row ?? {}) as { id?: unknown; displayName?: unknown; childFolderCount?: unknown };
    if (typeof r.id !== 'string' || r.id === '') throw malformed('Graph returned a folder with no id');
    if (typeof r.displayName !== 'string' || r.displayName === '') throw malformed('Graph returned a folder with no name');
    // The count is selected, so a folder without one would hide its children from the list.
    const count = r.childFolderCount;
    if (typeof count !== 'number' || !Number.isSafeInteger(count) || count < 0) throw malformed('Graph returned a folder with an unreadable child count');
    return { id: r.id, displayName: r.displayName, childFolderCount: count };
  });
}

async function strictly<T>(what: string, read: () => Promise<T>): Promise<T> {
  try {
    return await read();
  } catch {
    throw new ChangeFeedRefused('policy-unavailable', `${what} could not be read`);
  }
}

function statusOf(err: unknown): number | undefined {
  if (err instanceof GraphError) return err.statusCode;
  return (err as { statusCode?: number } | null)?.statusCode;
}

/** What one walk shares across its listings: the links followed, the pages read, and the caller's check. */
interface Walk {
  readonly links: Set<string>;
  pagesLeft: number;
  readonly beforePage: () => Promise<void>;
}

async function readPage(walk: Walk, read: () => Promise<unknown>): Promise<unknown> {
  if (walk.pagesLeft <= 0) throw malformed('Graph returned more folder pages than the list can need');
  walk.pagesLeft--;
  await walk.beforePage();
  return read();
}

/** Which listing a folder path names: the top-level list, or one folder's children. */
type Listing = { folder: null } | { folder: string };

/**
 * The listing a Graph URL names, or null when it names anything else. The
 * mailbox may be `/me` or the owner's own `/users/{id}`, and a folder
 * `mailFolders/{id}` or `mailFolders('{id}')`, the form Graph writes in its own
 * links. The query (Graph's paging state) is not judged here.
 */
function listingOf(link: string, ownerId: string): Listing | null {
  let segments: string[];
  try {
    const u = new URL(link);
    if (u.origin !== GRAPH_ORIGIN || u.username || u.password || u.port || u.hash) return null;
    if (!u.pathname.startsWith('/v1.0/')) return null;
    segments = u.pathname.slice('/v1.0/'.length).split('/').map((x) => decodeURIComponent(x));
  } catch {
    return null;
  }
  let rest: string[];
  if (segments[0] === 'me') rest = segments.slice(1);
  else if (segments[0] === 'users' && segments[1] === ownerId) rest = segments.slice(2);
  else return null;
  const keyed = /^mailFolders\('(.+)'\)$/.exec(rest[0] ?? '');
  const parts = keyed ? ['mailFolders', keyed[1].replace(/''/g, "'"), ...rest.slice(1)] : rest;
  if (parts.length === 1 && parts[0] === 'mailFolders') return { folder: null };
  if (parts.length === 3 && parts[0] === 'mailFolders' && parts[1] !== '' && parts[2] === 'childFolders') return { folder: parts[1] };
  return null;
}

/**
 * Every page of a folder listing. Only Graph's own continuation is followed,
 * only back into the listing being paged, and never to a page the walk already
 * asked for, its own first page included: a link into another listing would
 * read its folders as this one's, and a link that repeats or cycles would read
 * until the walk's page bound, so either refuses the list at once. A page is
 * checked whole, its next link included, before any of its rows is used.
 */
async function* pages(graph: GraphLike, path: string, ownerId: string, walk: Walk): AsyncGenerator<FolderRow[]> {
  const first = `${GRAPH_BASE}${path}`;
  const listing = listingOf(first, ownerId);
  if (!listing) throw new Error(`not a folder listing: ${path}`);
  if (walk.links.has(first)) throw malformed('Graph listed a folder the list had already read');
  walk.links.add(first);
  let page = await readPage(walk, () => graph.api(path).select('id,displayName,childFolderCount').top(PAGE_SIZE).get());
  for (;;) {
    if (!isObject(page)) throw malformed('Graph returned a folder page that is not an object');
    // Graph leaves the link out once paging is done. Anything else present, null included,
    // is not that, so it can't be read as the last page.
    const next = page['@odata.nextLink'];
    if (next !== undefined && (typeof next !== 'string' || next === '')) throw malformed('Graph returned a folder page with a next link that is not a link');
    if (typeof next === 'string') {
      if (!next.startsWith(`${GRAPH_BASE}/`)) throw new ChangeFeedRefused('link-refused', 'Graph returned a folder link off its own host');
      const to = listingOf(next, ownerId);
      if (!to || to.folder !== listing.folder) throw malformed('Graph returned a folder link to a different listing');
      if (walk.links.has(next)) throw malformed('Graph returned a folder link the list had already followed');
    }
    yield rowsOf(page);
    if (typeof next !== 'string') return;
    walk.links.add(next);
    page = await readPage(walk, () => graph.api(next).get());
  }
}

/**
 * The owner's folders after policy, walked breadth first. Stops reading as
 * soon as more than `limit` folders have passed, and says only that.
 */
export async function listMailSources(
  graph: GraphLike,
  input: { tenantId: string; ownerId: string; bounds: MailBounds; limit: number; beforePage?: () => Promise<void> },
): Promise<MailSourceList> {
  const { tenantId, ownerId, bounds, limit } = input;
  const enabled = await strictly('the enabled services', () => getEnabledServices(tenantId));
  if (!enabled.includes('mail')) throw new ChangeFeedRefused('source-refused', 'the mail service is off');
  const off = await strictly('the owner\'s service overrides', () => isServiceDisabledForUser(tenantId, ownerId, 'mail'));
  if (off) throw new ChangeFeedRefused('source-refused', 'the mail service is off for the grant\'s owner');
  const mailConfig = await strictly('the owner\'s mail indexing switch', () => getMailConfig(tenantId, ownerId));
  if (mailConfig.disable_mail_indexing === true) throw new ChangeFeedRefused('source-refused', 'mail is off for the grant\'s owner');
  const denied = await strictly('the mail deny list', () => loadDeniedPaths(tenantId, ownerId, 'mail'));

  const kept: string[] = [];
  const seen = new Set<string>();
  const queue: string[] = ['/me/mailFolders'];
  // One listing per kept folder with children plus the root, each needing a second page only
  // past PAGE_SIZE rows: twice that is more than a real mailbox under `limit` can ask for.
  const walk: Walk = { links: new Set(), pagesLeft: 2 * (limit + 1), beforePage: input.beforePage ?? (async () => {}) };
  while (queue.length > 0) {
    const path = queue.shift() as string;
    try {
      for await (const rows of pages(graph, path, ownerId, walk)) {
        for (const row of rows) {
          if (seen.has(row.id)) continue;
          seen.add(row.id);
          if (isExcludedFolder(bounds, row.id)) continue;
          if (matchesDenyList(row.displayName, denied)) continue;
          kept.push(row.id);
          if (kept.length > limit) return { overLimit: true };
          if (row.childFolderCount > 0) {
            queue.push(`/me/mailFolders/${encodeGraphId(row.id, 'folderId')}/childFolders`);
          }
        }
      }
    } catch (err) {
      if (err instanceof ChangeFeedRefused) throw err;
      // A folder deleted while the list was read has no children to list.
      if (path !== '/me/mailFolders' && statusOf(err) === 404) continue;
      throw err;
    }
  }
  return { overLimit: false, folderIds: kept };
}
