/**
 * Using a grant: the sync copy's loop, and nothing else.
 *
 * openGrantForSync is the one way to read through a grant. Nothing under
 * functions/ or mcp/ imports this module (src/__tests__/indexGrantsNoSurface.test.ts
 * holds that), and it refuses to run anywhere but the sync copy, so no request
 * can reach a grant: there is no route, no tool and no bearer.
 *
 * Opening a grant checks, in order: grants are on; this is the sync copy and
 * holds neither session store key; an administrator hasn't suspended the sync
 * copy and no clear covering the mailbox is waiting for the index (both
 * refused, and the grant kept); this server's stop record covers no part
 * of the grant; the opt-in number matches the one the index named; the
 * lifetime hasn't run out; a sync has succeeded in the last 14 days. Only then
 * is the refresh token redeemed, and only for `Mail.Read`. A grant that fails
 * one of the checks is ended, not just refused, with one exception: a grant
 * renewed since the number was named carries a newer one, and is refused as
 * `renewed` without being ended. An ending deletes only the row that was
 * judged, never one a renewal wrote since.
 *
 * The session it returns offers the folder list and four operations, each
 * on one folder of the owner's mailbox: the change feed, the batch read, the
 * batch check and the list of recently changed messages the weekly presence
 * check picks from. Before each one it reads the stop record and the grant
 * again, reserves the operation against the person's daily cap and writes its
 * audit row; any of those failing refuses it. Each runs with the grant's own
 * bounds (the window and the excluded folders) and through a Graph client that
 * sends only GET requests, only for the owner's mail.
 *
 * That client also reads the stop record and the grant again before every
 * request it sends, the opening lookups included, so a grant ended part way
 * through an operation (page 2 of the folder list, item 7 of a batch read, the
 * next page of the feed) stops before its next request, not only before its
 * next operation. The check sits on the client rather than on the operations
 * because the operations send many requests each, and a new one would
 * otherwise need someone to remember it. Once a check refuses, the session
 * stays refused: every later request and operation throws the same refusal,
 * and the operation it ended throws it too, rather than a failed item. The raw
 * client and the token never leave this module.
 */

import { Client } from '@microsoft/microsoft-graph-client';
import { logAccessStrict } from '../auditLog.js';
import { readChanges, type ChangePage, type FeedGrant } from '../changeFeed/changeFeed.js';
import { deleteGrantCursors } from '../changeFeed/cursorStore.js';
import { ChangeFeedRefused } from '../changeFeed/config.js';
import { holdGrant, type GrantFence } from '../changeFeed/grantLease.js';
import { limitToGrant } from '../changeFeed/grantLimiter.js';
import { listMailSources, type MailSourceList } from '../changeFeed/mailSources.js';
import { recentMail, type ChangeWindow } from '../changeFeed/recentMail.js';
import { batchCheck, batchRead, type CheckOutcome, type ReadOutcome } from '../indexBatch.js';
import { EXCLUDED_WELL_KNOWN_FOLDERS, isExcludedFolder, type MailBounds } from '../mailBounds.js';
import {
  assertSyncCopy,
  GrantRefused,
  grantRegistration,
  grantTenant,
  requireGrantsEnabled,
  mailWindowDays,
  NO_SYNC_STOP_MS,
  dailyOperationCap,
  grantKey,
} from './config.js';
import { refreshGrantToken } from './grantRegistration.js';
import { endGrant, grantExpiresAtMs, loadGrantSecret, storeRotatedToken, type EndReason, type GrantView } from './grantStore.js';
import { coveringStop, holdCoveringMailbox, readControl, readStops, type StopEntry } from './stopRecord.js';
import { reserveGrantOperation } from './usage.js';

const DAY_MS = 24 * 60 * 60 * 1000;
const GRAPH_ORIGIN = 'https://graph.microsoft.com';

type GraphLike = Pick<Client, 'api'>;

/** Makes a Graph client from a grant's access token. Replaced in tests. */
type GraphFactory = (accessToken: string) => GraphLike;

const defaultFactory: GraphFactory = (accessToken) =>
  Client.initWithMiddleware({ authProvider: { getAccessToken: () => Promise.resolve(accessToken) } });

let graphFactory: GraphFactory = defaultFactory;

/** Test hook: build Graph clients with `fn`. No argument restores the real client. */
export function setGrantGraphFactoryForTests(fn?: GraphFactory): void {
  graphFactory = fn ?? defaultFactory;
}

// ── The grant's Graph client ──

/** Request methods that send nothing but a read. */
const READ_METHODS: ReadonlySet<string> = new Set(['get', 'getStream']);
/** Request methods that send a write. Refused before anything is sent. */
const WRITE_METHODS: ReadonlySet<string> = new Set(['post', 'put', 'patch', 'update', 'delete', 'del', 'create', 'putStream']);

/** `delta`, `microsoft.graph.delta`, or either with Graph's `(token='…')` argument list. */
function isDeltaSegment(segment: string): boolean {
  const name = segment.startsWith('microsoft.graph.') ? segment.slice('microsoft.graph.'.length) : segment;
  if (!name.startsWith('delta')) return false;
  const rest = name.slice('delta'.length);
  return rest === '' || (rest.startsWith('(') && rest.endsWith(')'));
}

/**
 * Whether `path` is the owner's own mail: the folder list, a mail folder, its
 * child folders, its messages or its delta feed, or a message, under `/me` or
 * the owner's own `/users/{id}`.
 * Absolute URLs (delta links) must be Graph's own v1.0 host. Anything else,
 * `$batch`, another person, files, calendar or the directory, is refused.
 */
function mailPath(path: string, ownerId: string): { ok: true; folder?: string } | { ok: false } {
  let pathname: string;
  try {
    const u = new URL(path, `${GRAPH_ORIGIN}/v1.0/`);
    if (/^https?:/i.test(path)) {
      if (u.origin !== GRAPH_ORIGIN || u.username || u.password || u.port || !u.pathname.startsWith('/v1.0/')) return { ok: false };
      pathname = u.pathname.slice('/v1.0'.length);
    } else {
      if (!path.startsWith('/')) return { ok: false };
      pathname = u.pathname.replace(/^\/v1\.0/, '');
    }
  } catch {
    return { ok: false };
  }
  const segments = pathname.split('/').filter(Boolean).map((s) => decodeURIComponent(s));
  let rest: string[];
  if (segments[0] === 'me') rest = segments.slice(1);
  else if (segments[0] === 'users' && segments[1] === ownerId) rest = segments.slice(2);
  else return { ok: false };
  // mailFolders('id') is the form Graph writes in its own links.
  const head = rest[0]?.replace(/^mailFolders\('(.+)'\)$/, 'mailFolders/$1') ?? '';
  const parts = head.includes('/') ? [...head.split('/'), ...rest.slice(1)] : rest;
  if (parts[0] === 'messages' && parts.length <= 2 && !parts.some((p) => p.startsWith('$'))) return { ok: true };
  // The mailbox's top-level folder list, for the list of folders the sync loop walks.
  if (parts[0] === 'mailFolders' && parts.length === 1) return { ok: true };
  if (parts[0] === 'mailFolders' && parts.length >= 2) {
    const tail = parts.slice(2);
    const allowed = tail.length === 0
      || (tail.length === 1 && tail[0] === 'childFolders')
      || (tail[0] === 'messages' && (tail.length === 1 || (tail.length === 2 && isDeltaSegment(tail[1]))));
    return allowed ? { ok: true, folder: parts[1] } : { ok: false };
  }
  return { ok: false };
}

/**
 * Wrap a Graph client so it sends only reads of the owner's mail, and never
 * names an excluded folder. A request that breaks the rule throws before it
 * is built, so nothing reaches Graph.
 */
export function restrictToOwnMail(graph: GraphLike, ownerId: string, excluded: ReadonlySet<string> = new Set(), authorize?: () => Promise<void>): GraphLike {
  return guard(graph, ownerId, excluded, authorize);
}

/**
 * The guard itself. `excluded` null skips the folder check, for the one
 * lookup that finds the excluded folders' ids (excludedFolderIds) and reads
 * nothing but each folder's id. `authorize`, when given, runs before every
 * read is sent; what it throws refuses the read before it reaches Graph.
 */
function guard(graph: GraphLike, ownerId: string, excluded: ReadonlySet<string> | null, authorize?: () => Promise<void>): GraphLike {
  return {
    api(path: string) {
      const checked = mailPath(path, ownerId);
      if (!checked.ok) throw new GrantRefused('service-refused', 'a grant reads only its owner\'s mail');
      if (excluded && checked.folder && (excluded.has(checked.folder) || (EXCLUDED_WELL_KNOWN_FOLDERS as readonly string[]).includes(checked.folder.toLowerCase()))) {
        throw new GrantRefused('folder-refused', 'a grant never reads Junk, Deleted Items or Drafts');
      }
      const request = graph.api(path);
      const proxy: object = new Proxy(request as object, {
        get(target, prop, receiver) {
          if (typeof prop === 'string' && WRITE_METHODS.has(prop)) {
            return () => {
              throw new GrantRefused('write-refused', 'a grant is read-only');
            };
          }
          const value = Reflect.get(target, prop, receiver) as unknown;
          if (typeof value !== 'function') return value;
          if (authorize && typeof prop === 'string' && READ_METHODS.has(prop)) {
            // The read is built only once the grant is confirmed still live, as of sending.
            return (...args: unknown[]) => authorize().then(() => (value as (...a: unknown[]) => unknown).apply(target, args));
          }
          return (...args: unknown[]) => {
            const out = (value as (...a: unknown[]) => unknown).apply(target, args);
            // Builder methods return the request itself; keep returning the guard.
            if (out === target) return proxy;
            if (typeof prop === 'string' && !READ_METHODS.has(prop) && out && typeof (out as Promise<unknown>).then === 'function') {
              throw new GrantRefused('write-refused', 'a grant sends only reads');
            }
            return out;
          };
        },
      });
      return proxy as ReturnType<GraphLike['api']>;
    },
  };
}

// ── Opening a grant ──

/** One folder of the grant owner's mailbox, by Graph folder id. */
export interface GrantFolder { folderId: string }

/** What the sync loop holds while it reads one person's mail. */
export interface GrantSession {
  readonly grantId: string;
  readonly ownerId: string;
  readonly optInNumber: number;
  /**
   * Every folder the grant walks, after policy, or only that there are more than `limit`.
   * `beforePage` runs before every folder page is requested; what it throws ends the listing.
   */
  listFolders(limit: number, beforePage?: () => Promise<void>): Promise<MailSourceList>;
  /** One change feed page for a folder, of at most `pageSize` items when given. */
  readChanges(folder: GrantFolder, cursor?: string, pageSize?: number): Promise<ChangePage>;
  /** Clean chunks for up to 20 messages in a folder. */
  batchRead(folder: GrantFolder, itemIds: readonly string[]): Promise<ReadOutcome[]>;
  /** Allowed or removed for up to 20 messages in a folder. */
  batchCheck(folder: GrantFolder, itemIds: readonly string[]): Promise<CheckOutcome[]>;
  /** Ids of up to `top` (at most 20) messages in a folder that changed inside `window`, newest first. No content. */
  recentItems(folder: GrantFolder, window: ChangeWindow, top: number): Promise<string[]>;
}

async function end(view: GrantView, reason: EndReason, refusal: GrantRefused, now: number): Promise<never> {
  try {
    // Only the row judged: a renewal that landed since is the person's fresh grant, not this one.
    await endGrant(view.tenantId, view.ownerId, reason, { now, only: { grantId: view.grantId, optInNumber: view.optInNumber } });
  } catch (err) {
    console.error(`[indexGrants] Could not end a grant (${reason}):`, err instanceof Error ? err.message : err);
  }
  throw refusal;
}

/**
 * Delete the change feed cursors of grants the stop record says have ended.
 * The answering copy ends grants and never touches cursors, so this is where
 * they go. Best effort: an ended grant can't be opened whatever its cursors.
 */
async function dropEndedCursors(stops: readonly StopEntry[], keep?: string): Promise<void> {
  const ended = new Set(stops.map((s) => s.grantId).filter((g): g is string => g !== null && g !== keep));
  for (const grantId of ended) {
    try {
      await deleteGrantCursors(grantId);
    } catch (err) {
      console.error('[indexGrants] Could not delete an ended grant\'s cursors:', err instanceof Error ? err.message : err);
    }
  }
}

/** Every check that ends a grant, run before the token is redeemed and before each operation. */
async function judge(view: GrantView, expectedOptIn: number, now: number): Promise<void> {
  // Suspended, or held by a clear the index hasn't recorded yet: refuse, and
  // keep the grant. Checked first, so nothing else is decided while either is on.
  const control = await readControl(view.tenantId);
  if (control.suspend.suspended) throw new GrantRefused('suspended', 'an administrator has suspended the sync copy');
  if (holdCoveringMailbox(control.holds, view.ownerId)) throw new GrantRefused('held', 'a clear covering this mailbox is waiting for the index');
  const stops = await readStops(view.tenantId, view.ownerId);
  if (coveringStop(stops, view.optInNumber)) {
    await end(view, 'stopped', new GrantRefused('stopped', 'the grant has been stopped'), now);
  }
  if (view.optInNumber > expectedOptIn) {
    // A renewal keeps the grant id and advances the number. The session (or the
    // index's work) was cut for the older one, so it is refused; the newer grant
    // is the person's fresh choice and is not ended.
    throw new GrantRefused('renewed', `the grant was renewed to opt-in ${view.optInNumber} since opt-in ${expectedOptIn} was named`);
  }
  if (view.optInNumber !== expectedOptIn) {
    await end(view, 'opt-in-mismatch', new GrantRefused('opt-in-mismatch', `the index named opt-in ${expectedOptIn}, the grant carries ${view.optInNumber}`), now);
  }
  const expiry = grantExpiresAtMs(view);
  if (expiry !== null && now >= expiry) {
    await end(view, 'expired', new GrantRefused('expired', 'the lifetime the person picked has run out'), now);
  }
  const lastSuccess = Math.max(Date.parse(view.lastSyncAt ?? '') || 0, Date.parse(view.anchorAt));
  if (now - lastSuccess > NO_SYNC_STOP_MS) {
    await end(view, 'no-recent-sync', new GrantRefused('no-recent-sync', 'no successful sync for 14 days'), now);
  }
}

async function audit(view: GrantView, operation: string, resource: string): Promise<void> {
  try {
    await logAccessStrict({ tenantId: view.tenantId, userId: view.ownerId, userEmail: view.ownerEmail, operation, resource, result: 'allowed', reason: `grant ${view.grantId}`, source: 'sync' });
  } catch (err) {
    throw new GrantRefused('audit-unavailable', `the audit row could not be written: ${err instanceof Error ? err.message : String(err)}`);
  }
}

/** The canonical ids of the folders a grant never reads, as this mailbox names them. */
async function excludedFolderIds(graph: GraphLike): Promise<Set<string>> {
  const ids = new Set<string>();
  for (const name of EXCLUDED_WELL_KNOWN_FOLDERS) {
    try {
      const folder = (await graph.api(`/me/mailFolders/${name}`).select('id').get()) as { id?: unknown };
      if (typeof folder?.id === 'string' && folder.id) ids.add(folder.id);
    } catch (err) {
      const status = (err as { statusCode?: number } | null)?.statusCode;
      // A mailbox without one of them has nothing to exclude there.
      if (status === 404) continue;
      throw new GrantRefused('try-again', `the excluded folders could not be resolved (${status ?? 'error'})`);
    }
  }
  return ids;
}

/**
 * Run the opening lookups holding the grant's lease. Another replica holding
 * it, or the lease lost part way, refuses the open as `try-again` before or
 * instead of any request beyond the two shared slots.
 */
async function underLease<T>(grantId: string, work: (fence: GrantFence) => Promise<T>): Promise<T> {
  let lease: { fence: GrantFence; release: () => Promise<void> };
  try {
    lease = await holdGrant(grantId);
  } catch (err) {
    if (err instanceof ChangeFeedRefused) throw new GrantRefused('try-again', `the grant could not be held to open it (${err.reason})`);
    throw err;
  }
  try {
    const out = await work(lease.fence);
    try {
      lease.fence.assertCanSend();
    } catch (err) {
      if (err instanceof ChangeFeedRefused) throw new GrantRefused('try-again', `the grant was not held through its opening (${err.reason})`);
      throw err;
    }
    return out;
  } finally {
    await lease.release();
  }
}

/**
 * The folder id the operation names, refused up front when it is an excluded
 * folder. The Graph client refuses one too, but the batch read turns a failed
 * request into a per-item outcome, so the refusal is made here as well.
 */
function validFolder(folder: GrantFolder, excluded: ReadonlySet<string>): string {
  if (!folder || typeof folder.folderId !== 'string' || !folder.folderId) throw new GrantRefused('service-refused', 'a grant reads one mail folder at a time');
  if (isExcludedFolder({ excludedFolderIds: excluded, receivedOnOrAfter: '' }, folder.folderId)) {
    throw new GrantRefused('folder-refused', 'a grant never reads Junk, Deleted Items or Drafts');
  }
  return folder.folderId;
}

/**
 * Open a person's grant for one sync pass. `optInNumber` is the one the index
 * named for their partition. Throws GrantRefused, having ended the grant
 * where the refusal means it is over.
 */
export async function openGrantForSync(input: { tenantId?: string; ownerId: string; optInNumber: number; now?: () => number }): Promise<GrantSession> {
  requireGrantsEnabled();
  assertSyncCopy();
  // Settings first, so a deployment missing one refuses before anything is read.
  grantKey();
  grantRegistration();
  const windowDays = mailWindowDays();
  dailyOperationCap();
  const clock = input.now ?? Date.now;
  const tenantId = grantTenant(input.tenantId);

  const loaded = await loadGrantSecret(tenantId, input.ownerId);
  await dropEndedCursors(await readStops(tenantId, input.ownerId), loaded?.view.grantId);
  if (!loaded) throw new GrantRefused('not-found', 'no grant for this person');
  const { view } = loaded;
  await judge(view, input.optInNumber, clock());
  await audit(view, 'index.grant_open', `opt-in ${view.optInNumber}`);

  let refreshed;
  try {
    refreshed = await refreshGrantToken(loaded.refreshToken);
  } catch (err) {
    if (err instanceof GrantRefused && (err.reason === 'refresh-refused' || err.reason === 'scope-refused')) {
      await end(view, err.reason, err, clock());
    }
    throw err;
  }
  if (refreshed.refreshToken !== loaded.refreshToken) {
    await storeRotatedToken(tenantId, view.ownerId, view.grantId, loaded.etag, refreshed.refreshToken);
  }

  /** What ended this session, once something has. Every later request and operation throws it. */
  let ended: { err: unknown } | null = null;

  /**
   * The grant is still this one and nothing has ended it, as of now. Run
   * before every operation and before every Graph request the session sends.
   */
  const live = async (): Promise<void> => {
    if (ended) throw ended.err;
    try {
      const current = await loadGrantSecret(tenantId, view.ownerId);
      if (!current || current.view.grantId !== view.grantId) throw new GrantRefused('stopped', 'the grant has ended');
      // A renewal since the session opened is refused as `renewed` by judge, without ending it.
      await judge(current.view, input.optInNumber, clock());
    } catch (err) {
      // A record that can't be read is not a live grant either: the session ends on it too.
      ended ??= { err };
      throw ended.err;
    }
  };

  /**
   * `run`'s result, unless the session ended while it ran. The batch read turns
   * a refused request into a failed item and the opening lookups into
   * `try-again`, so the refusal that ended the session is thrown here instead.
   */
  const settle = async <T>(run: () => Promise<T>): Promise<T> => {
    let out: T;
    try {
      out = await run();
    } catch (err) {
      if (ended) throw ended.err;
      throw err;
    }
    if (ended) throw ended.err;
    return out;
  };

  const raw = graphFactory(refreshed.accessToken);
  // The opening lookups are an operation like any other: counted against the day's cap,
  // and sent holding the grant's lease, through its two shared slots (threat model 19.4).
  await reserveGrantOperation(tenantId, view.ownerId, clock());
  const excluded = await settle(() => underLease(view.grantId, (fence) => excludedFolderIds(limitToGrant(guard(raw, view.ownerId, null, live), view.grantId, fence))));
  const graph = restrictToOwnMail(raw, view.ownerId, excluded, live);
  const owner = { userId: view.ownerId, email: view.ownerEmail };

  /** The checks every operation passes, in order, before it reads anything. */
  const before = async (operation: string, folderId: string): Promise<MailBounds> => {
    await live();
    const now = clock();
    await reserveGrantOperation(tenantId, view.ownerId, now);
    await audit(view, operation, `mail:${folderId}`);
    return { excludedFolderIds: excluded, receivedOnOrAfter: new Date(now - windowDays * DAY_MS).toISOString() };
  };

  const feedGrant = (bounds: MailBounds): FeedGrant => ({ grantId: view.grantId, tenantId, ownerId: view.ownerId, ownerEmail: view.ownerEmail, graph, bounds });

  /**
   * Run `work` holding the grant's lease, with every Graph request it sends
   * taking one of the grant's two shared slots, as the change feed does. So
   * the folder list, the batch read and the batch check count against the
   * same two requests in flight per mailbox as the feed, across replicas.
   */
  const limited = async <T>(work: (g: GraphLike) => Promise<T>): Promise<T> => {
    const { fence, release } = await holdGrant(view.grantId);
    try {
      const out = await settle(() => work(limitToGrant(graph, view.grantId, fence)));
      // A request the fence held back reads as a failed item; refuse the whole call instead.
      fence.assertCanSend();
      return out;
    } finally {
      await release();
    }
  };

  return Object.freeze({
    grantId: view.grantId,
    ownerId: view.ownerId,
    optInNumber: view.optInNumber,
    async listFolders(limit: number, beforePage?: () => Promise<void>) {
      if (!Number.isSafeInteger(limit) || limit < 0) throw new Error('limit must be a non-negative whole number');
      const bounds = await before('index.grant_folders', 'all');
      return limited((g) => listMailSources(g, { tenantId, ownerId: view.ownerId, bounds, limit, beforePage }));
    },
    async readChanges(folder: GrantFolder, cursor?: string, pageSize?: number) {
      const folderId = validFolder(folder, excluded);
      const bounds = await before('index.grant_changes', folderId);
      return settle(() => readChanges(feedGrant(bounds), { kind: 'mailFolder', folderId }, cursor, clock(), pageSize === undefined ? {} : { pageSize }));
    },
    async batchRead(folder: GrantFolder, itemIds: readonly string[]) {
      const folderId = validFolder(folder, excluded);
      const bounds = await before('index.grant_read', folderId);
      return limited((g) => batchRead({ graph: g, tenantId, owner, bounds }, { kind: 'mail_folder', folderId }, itemIds));
    },
    async batchCheck(folder: GrantFolder, itemIds: readonly string[]) {
      const folderId = validFolder(folder, excluded);
      const bounds = await before('index.grant_check', folderId);
      return limited((g) => batchCheck({ graph: g, tenantId, owner, bounds }, { kind: 'mail_folder', folderId }, itemIds));
    },
    async recentItems(folder: GrantFolder, window: ChangeWindow, top: number) {
      const folderId = validFolder(folder, excluded);
      const bounds = await before('index.grant_recent', folderId);
      return limited((g) => recentMail(g, folderId, window, top, bounds));
    },
  });
}
