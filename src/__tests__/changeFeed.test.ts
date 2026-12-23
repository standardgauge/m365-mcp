/**
 * The index change feed (services/changeFeed): one mail folder or one drive,
 * an opaque cursor bound to its grant and source, a policy revision, and every
 * rule applied before an id leaves.
 *
 * The substituted-cursor cases come first: a URL in place of a handle, a handle
 * from another grant, and a handle used against another source are each refused
 * before any Graph request is made.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = 'tenant-a';
process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
process.env.MCP_INDEX_GRANT_KEY = randomBytes(32).toString('hex');

import { memoryTables } from './fixtures/memoryTables';
import { readChanges, type FeedGrant, type FeedSource } from '../services/changeFeed/changeFeed.js';
import { ChangeFeedRefused, CHANGE_FEED_ENV } from '../services/changeFeed/config.js';
import { CURSOR_RETENTION_MS, mintCursor, deleteGrantCursors } from '../services/changeFeed/cursorStore.js';
import { checkFeedLink } from '../services/changeFeed/feedLink.js';
import { IMMUTABLE_ID_PREFERENCE } from '../services/immutableIds.js';
import { activeGrantLimiters, limitToGrant } from '../services/changeFeed/grantLimiter.js';
import { GRANT_LEASE_TTL_MS, SEND_MARGIN_MS, heldGrantLeases, holdGrant, setGrantLeaseAttemptsForTests, setGrantLeaseHeartbeatMsForTests } from '../services/changeFeed/grantLease.js';
import { getTableClient } from '../services/storageClient.js';
import { getPolicyRevision } from '../services/changeFeed/policyRevision.js';
import { addGlobalDenyEntry, addUserDenyEntry } from '../services/denyList.js';
import { setAllowedSites, setEnabledServices, setReadOnlyServices } from '../services/serviceSettings.js';
import { setMailConfig } from '../services/userMailConfig.js';
import { MSIP_LABELS_PROPERTY_ID } from '../services/sensitivityLabels.js';

const G = 'https://graph.microsoft.com/v1.0';
const OWNER = '11111111-1111-1111-1111-111111111111';
const OTHER_OWNER = '22222222-2222-2222-2222-222222222222';
const BLOCKED = 'aaaaaaaa-0000-0000-0000-000000000001';
const T0 = Date.parse('2026-12-01T00:00:00Z');
const DAY = 24 * 60 * 60 * 1000;

interface Call { path: string; method: string; headers: Record<string, string> }
type Route = (path: string, method: string) => unknown;

/** A Graph client that answers from `route` and records every request with its headers. */
function fakeGraph(route: Route, calls: Call[]): FeedGrant['graph'] {
  return {
    api(path: string) {
      const headers: Record<string, string> = {};
      const run = (method: string) => {
        calls.push({ path, method, headers: { ...headers } });
        try {
          return Promise.resolve(route(path, method));
        } catch (err) {
          return Promise.reject(err);
        }
      };
      const chain: Record<string, unknown> = {
        header: (k: string, v: string) => { headers[k] = v; return chain; },
        select: () => chain,
        expand: () => chain,
        top: () => chain,
        get: () => run('GET'),
        post: () => run('POST'),
      };
      return chain;
    },
  } as unknown as FeedGrant['graph'];
}

function graphError(statusCode: number): Error {
  return Object.assign(new Error(`Graph ${statusCode}`), { statusCode });
}

/** A mailbox with folders and a delta feed of `pages` per folder. */
function mailbox(opts: {
  folders?: Record<string, string>;
  pages?: Record<string, Array<{ value: unknown[]; next?: string; delta?: string }>>;
  labels?: Record<string, string[]>;
}) {
  const folders = opts.folders ?? { inbox1: 'Inbox' };
  const pages = opts.pages ?? {};
  return (path: string): unknown => {
    let m = /^\/me\/mailFolders\/([^/?]+)$/.exec(path);
    if (m) {
      const id = decodeURIComponent(m[1]);
      if (!(id in folders)) throw graphError(404);
      return { id, displayName: folders[id] };
    }
    m = /^\/me\/messages\/([^/?]+)$/.exec(path);
    if (m) {
      const labels = opts.labels?.[m[1]] ?? [];
      return { id: m[1], singleValueExtendedProperties: labels.length ? [{ id: MSIP_LABELS_PROPERTY_ID, value: labels.map((l) => `MSIP_Label_${l}_Enabled=true`).join('; ') }] : [] };
    }
    const u = new URL(path);
    m = /^\/v1\.0\/me\/mailFolders\/([^/]+)\/messages\/delta$/.exec(u.pathname);
    if (m) {
      const folder = decodeURIComponent(m[1]);
      const step = Number(u.searchParams.get('$skiptoken') ?? u.searchParams.get('$deltatoken') ?? '0');
      const page = pages[folder]?.[step];
      if (!page) throw graphError(410);
      return {
        value: page.value,
        ...(page.next ? { '@odata.nextLink': page.next } : {}),
        ...(page.delta ? { '@odata.deltaLink': page.delta } : {}),
      };
    }
    throw new Error(`unexpected Graph path ${path}`);
  };
}

function grant(route: Route, calls: Call[], over: Partial<FeedGrant> = {}): FeedGrant {
  return { grantId: 'grant-1', tenantId: 'tenant-a', ownerId: OWNER, ownerEmail: 'owner@fabrikam.com', graph: fakeGraph(route, calls), ...over };
}

const INBOX: FeedSource = { kind: 'mailFolder', folderId: 'inbox1' };
const ARCHIVE: FeedSource = { kind: 'mailFolder', folderId: 'archive1' };

/** A two-page Inbox feed: page 0 links to page 1, page 1 ends in a delta link. */
const twoPages = {
  inbox1: [
    { value: [{ id: 'm1', lastModifiedDateTime: '2026-11-30T10:00:00Z', receivedDateTime: '2026-11-30T09:00:00Z' }], next: `${G}/me/mailFolders/inbox1/messages/delta?$skiptoken=1` },
    { value: [{ id: 'm2' }], delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=2` },
    { value: [], delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=2` },
  ],
  archive1: [{ value: [{ id: 'a1' }], delta: `${G}/me/mailFolders/archive1/messages/delta?$deltatoken=1` }],
};

async function refusal(p: Promise<unknown>): Promise<ChangeFeedRefused> {
  try {
    await p;
  } catch (err) {
    if (err instanceof ChangeFeedRefused) return err;
    throw err;
  }
  throw new Error('expected the feed to refuse');
}

beforeEach(() => {
  memoryTables.clear();
  process.env[CHANGE_FEED_ENV] = 'true';
  delete process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS;
  delete process.env.DEFAULT_MAIL_DENY_FOLDERS;
});

afterEach(() => {
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  setGrantLeaseAttemptsForTests();
  setGrantLeaseHeartbeatMsForTests();
});

/** A no-op fence for limiter tests that hold no lease. */
const OPEN_FENCE = { assertCanSend: () => undefined };

afterAll(() => {
  delete process.env[CHANGE_FEED_ENV];
});

/** `fakeGraph` with every response held for a few ms, recording the most requests in flight at once. */
function slowGraph(route: Route): { graph: FeedGrant['graph']; peak: () => number } {
  let inFlight = 0;
  let peak = 0;
  const graph = fakeGraph(route, []);
  const wrapped = {
    api(path: string) {
      const chain = graph.api(path) as unknown as Record<string, (...a: unknown[]) => unknown>;
      const hold = (run: () => unknown) => async () => {
        inFlight++;
        peak = Math.max(peak, inFlight);
        try {
          await new Promise((r) => setTimeout(r, 5));
          return await run();
        } finally {
          inFlight--;
        }
      };
      const out: Record<string, unknown> = {
        header: (k: string, v: string) => { chain.header(k, v); return out; },
        select: () => out,
        expand: () => out,
        top: () => out,
        get: hold(() => chain.get()),
        post: hold(() => chain.post()),
      };
      return out;
    },
  } as unknown as FeedGrant['graph'];
  return { graph: wrapped, peak: () => peak };
}

describe('substituted cursors', () => {
  it('refuses a Graph URL in place of a handle, before any Graph request', async () => {
    const calls: Call[] = [];
    const g = grant(mailbox({ pages: twoPages }), calls);
    for (const url of [
      `${G}/me/mailFolders/inbox1/messages/delta?$skiptoken=1`,
      `${G}/users/${OTHER_OWNER}/mailFolders/inbox1/messages/delta`,
      'https://attacker.example.com/v1.0/me/mailFolders/inbox1/messages/delta',
    ]) {
      expect((await refusal(readChanges(g, INBOX, url, T0))).reason).toBe('cursor-invalid');
    }
    expect(calls).toEqual([]);
  });

  it('refuses a handle issued to another grant', async () => {
    const calls: Call[] = [];
    const first = await readChanges(grant(mailbox({ pages: twoPages }), [], { grantId: 'grant-other', ownerId: OTHER_OWNER }), INBOX, undefined, T0);
    const r = await refusal(readChanges(grant(mailbox({ pages: twoPages }), calls), INBOX, first.cursor, T0));
    expect(r.reason).toBe('cursor-invalid');
    expect(calls).toEqual([]);
  });

  it('refuses a handle used against another source', async () => {
    const g0 = grant(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages }), []);
    const first = await readChanges(g0, INBOX, undefined, T0);
    const calls: Call[] = [];
    const g = grant(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages }), calls);
    expect((await refusal(readChanges(g, ARCHIVE, first.cursor, T0))).reason).toBe('cursor-invalid');
    expect((await refusal(readChanges(g, { kind: 'drive', siteId: 'site-1', driveId: 'inbox1' }, first.cursor, T0))).reason).toBe('cursor-invalid');
    expect(calls).toEqual([]);
  });

  it('refuses a forged handle and a row edited in storage', async () => {
    const calls: Call[] = [];
    const g = grant(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages }), calls);
    const forged = 'cf1_' + randomBytes(32).toString('base64url');
    expect((await refusal(readChanges(g, INBOX, forged, T0))).reason).toBe('cursor-invalid');
    const forgedTagged = 'cf2_' + randomBytes(32).toString('base64url') + randomBytes(16).toString('base64url');
    expect((await refusal(readChanges(g, INBOX, forgedTagged, T0))).reason).toBe('cursor-invalid');

    // Moving a handle to another source by editing its row fails authentication.
    const first = await readChanges(g, INBOX, undefined, T0);
    const row = memoryTables.rows('IndexChangeCursors').find((r) => r.rowKey === first.cursor)!;
    row.source = 'mail:archive1';
    memoryTables.table('IndexChangeCursors').set(`${row.partitionKey}\u0000${row.rowKey}`, row);
    calls.length = 0;
    expect((await refusal(readChanges(g, ARCHIVE, first.cursor, T0))).reason).toBe('cursor-invalid');
    expect(calls).toEqual([]);
  });

  it('never follows a stored link that is not the bound source\'s delta path on Graph', async () => {
    const calls: Call[] = [];
    const g = grant(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages }), calls);
    const scope = { grantId: 'grant-1', ownerId: OWNER, source: 'mail:inbox1' };
    for (const link of [
      'https://attacker.example.com/v1.0/me/mailFolders/inbox1/messages/delta',
      `${G}/me/mailFolders/archive1/messages/delta`,
      `${G}/users/${OTHER_OWNER}/mailFolders/inbox1/messages/delta`,
      `${G}/me/messages`,
      `http://graph.microsoft.com/v1.0/me/mailFolders/inbox1/messages/delta`,
    ]) {
      const handle = await mintCursor(scope, link, 'next', '', T0);
      calls.length = 0;
      expect((await refusal(readChanges(g, INBOX, handle, T0))).reason).toBe('link-refused');
      expect(calls.some((c) => c.path.includes('/delta') || c.path.startsWith('http'))).toBe(false);
    }
  });

  it('refuses a link from Graph that leaves the source, and stores nothing for it', async () => {
    const pages = { inbox1: [{ value: [{ id: 'm1' }], next: 'https://graph.microsoft.com.attacker.example/v1.0/me/mailFolders/inbox1/messages/delta?$skiptoken=1' }] };
    const g = grant(mailbox({ pages }), []);
    expect((await refusal(readChanges(g, INBOX, undefined, T0))).reason).toBe('link-refused');
    expect(memoryTables.rows('IndexChangeCursors')).toEqual([]);
  });
});

describe('cursor retention', () => {
  it('keeps a handle usable until 8 days after its successor is used', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    const h1 = p0.cursor;
    // Repeating a step is allowed: a pass that crashed after reading a page.
    const again = await readChanges(g, INBOX, h1, T0 + DAY);
    const p1 = await readChanges(g, INBOX, h1, T0 + DAY);
    expect(p1.changes).toEqual(again.changes);
    // Its successor's use starts the clock on h1.
    const usedAt = T0 + 2 * DAY;
    await readChanges(g, INBOX, p1.cursor, usedAt);
    await expect(readChanges(g, INBOX, h1, usedAt + CURSOR_RETENTION_MS - 1)).resolves.toBeDefined();
    expect((await refusal(readChanges(g, INBOX, h1, usedAt + CURSOR_RETENTION_MS))).reason).toBe('cursor-expired');
  });

  it('refuses a handle it issued whose row is gone as expired, and another grant\'s or source\'s as invalid', async () => {
    const g = grant(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    // As the purge of expired handles, or the end of the grant, leaves it.
    memoryTables.table('IndexChangeCursors').clear();
    expect((await refusal(readChanges(g, INBOX, p0.cursor, T0))).reason).toBe('cursor-expired');
    expect((await refusal(readChanges(g, ARCHIVE, p0.cursor, T0))).reason).toBe('cursor-invalid');
    const other = grant(mailbox({ pages: twoPages }), [], { grantId: 'grant-other', ownerId: OTHER_OWNER });
    expect((await refusal(readChanges(other, INBOX, p0.cursor, T0))).reason).toBe('cursor-invalid');
  });

  it('refuses a handle whose tag differs from an issued one only in its final character\'s padding bits', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';
    const last = p0.cursor.slice(-1);
    const respelled = p0.cursor.slice(0, -1) + alphabet[alphabet.indexOf(last) ^ 1];
    // The same 16 tag bytes, under a handle string this server never issued and has no row for.
    expect(Buffer.from(respelled.slice(-22), 'base64url').equals(Buffer.from(p0.cursor.slice(-22), 'base64url'))).toBe(true);
    expect((await refusal(readChanges(g, INBOX, respelled, T0))).reason).toBe('cursor-invalid');
    expect((await readChanges(g, INBOX, p0.cursor, T0)).changes).toBeDefined();
  });

  it('does not expire a handle whose successor was never used', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    await readChanges(g, INBOX, p0.cursor, T0);
    await expect(readChanges(g, INBOX, p0.cursor, T0 + 60 * DAY)).resolves.toBeDefined();
  });

  it('deletes expired handles, and all of a grant\'s handles when the grant ends', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    const p1 = await readChanges(g, INBOX, p0.cursor, T0);
    // Using p1's successor starts p0's clock at T0; the next use past it purges p0.
    const p2 = await readChanges(g, INBOX, p1.cursor, T0);
    await readChanges(g, INBOX, p2.cursor, T0 + CURSOR_RETENTION_MS + 1);
    expect(memoryTables.rows('IndexChangeCursors').map((r) => r.rowKey)).not.toContain(p0.cursor);
    expect(await deleteGrantCursors('grant-1')).toBeGreaterThan(0);
    expect(memoryTables.rows('IndexChangeCursors')).toEqual([]);
  });
});

describe('pages', () => {
  it('walks a folder to its delta link with immutable ids on every request', async () => {
    const calls: Call[] = [];
    const g = grant(mailbox({ pages: twoPages }), calls);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    expect(p0).toMatchObject({ complete: false, changes: [{ id: 'm1', change: 'upsert', lastModified: '2026-11-30T10:00:00Z', received: '2026-11-30T09:00:00Z' }] });
    expect(p0.cursor).toMatch(/^cf2_/);
    expect(p0.cursor).not.toContain('graph');
    const p1 = await readChanges(g, INBOX, p0.cursor, T0);
    expect(p1).toMatchObject({ complete: true, changes: [{ id: 'm2', change: 'upsert' }] });
    for (const c of calls) expect(c.headers.Prefer).toContain(IMMUTABLE_ID_PREFERENCE);
    // Mail is read from the owner's own mailbox only.
    expect(calls.every((c) => !c.path.includes('/users/'))).toBe(true);
  });

  it('reports deleted and newly refused items as removed, the same way', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    const pages = { inbox1: [{ value: [{ id: 'ok' }, { id: 'gone', '@removed': { reason: 'deleted' } }, { id: 'secret' }], delta: `${G}/me/mailFolders('inbox1')/messages/microsoft.graph.delta()?$deltatoken=9` }] };
    const g = grant(mailbox({ pages, labels: { secret: [BLOCKED] } }), []);
    const page = await readChanges(g, INBOX, undefined, T0);
    expect(page.complete).toBe(true);
    expect(page.changes).toEqual(expect.arrayContaining([
      { id: 'ok', change: 'upsert' },
      { id: 'gone', change: 'removed' },
      { id: 'secret', change: 'removed' },
    ]));
    expect(page.changes).toHaveLength(3);
  });

  it('refuses the whole folder when it is deny-listed, mail is off, or the owner\'s mail indexing is off', async () => {
    const calls: Call[] = [];
    const route = mailbox({ folders: { inbox1: 'Inbox', fin: 'Finance' }, pages: twoPages });
    await addUserDenyEntry(OWNER, 'mail', 'Finance', 'owner');
    expect((await refusal(readChanges(grant(route, calls), { kind: 'mailFolder', folderId: 'fin' }, undefined, T0))).reason).toBe('source-refused');
    expect(calls.some((c) => c.path.includes('/delta'))).toBe(false);

    await setMailConfig('tenant-a', OWNER, { disable_mail_indexing: true }, 'admin');
    expect((await refusal(readChanges(grant(route, []), INBOX, undefined, T0))).reason).toBe('source-refused');
    await setMailConfig('tenant-a', OWNER, { disable_mail_indexing: false }, 'admin');

    await setEnabledServices('tenant-a', ['sharepoint']);
    expect((await refusal(readChanges(grant(route, []), INBOX, undefined, T0))).reason).toBe('source-refused');
  });

  it('refuses a cursor\'s next page once its folder is deny-listed', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    await addGlobalDenyEntry('tenant-a', 'mail', 'Inbox', 'admin');
    expect((await refusal(readChanges(g, INBOX, p0.cursor, T0))).reason).toBe('source-refused');
  });

  it('refuses a page as policy-unavailable, and mints no cursor, when the label policy can\'t be read', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    const g = grant(mailbox({ pages: twoPages }), []);
    // The folder's deny list is the first read of the deny tables; the label policy the second.
    let lists = 0;
    memoryTables.beforeList = (table) => {
      if (table === 'GlobalDenyList' && ++lists > 1) throw Object.assign(new Error('storage down'), { statusCode: 503 });
    };
    expect((await refusal(readChanges(g, INBOX, undefined, T0))).reason).toBe('policy-unavailable');
    expect(memoryTables.rows('IndexChangeCursors')).toHaveLength(0);
  });

  it('reads the label policy once a page, so it can\'t fail between the check and the items', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    const pages = { inbox1: [{ value: [{ id: 'ok' }, { id: 'secret' }], delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=1` }] };
    const g = grant(mailbox({ pages, labels: { secret: [BLOCKED] } }), []);
    // Any deny-table read after the folder's and the label policy's fails. Were
    // the gate to read the policy again, every item would come back removed.
    let lists = 0;
    memoryTables.beforeList = (table) => {
      if (table === 'GlobalDenyList' && ++lists > 2) throw Object.assign(new Error('storage down'), { statusCode: 503 });
    };
    const page = await readChanges(g, INBOX, undefined, T0);
    expect(lists).toBe(2);
    expect(page.changes).toEqual(expect.arrayContaining([{ id: 'ok', change: 'upsert' }, { id: 'secret', change: 'removed' }]));
  });

  it('refuses as policy-unavailable, not source-refused, when the mail switch or the mail deny list can\'t be read', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    memoryTables.beforeGet = (table) => {
      if (table === 'UserMailConfig') throw Object.assign(new Error('storage down'), { statusCode: 503 });
    };
    expect((await refusal(readChanges(g, INBOX, undefined, T0))).reason).toBe('policy-unavailable');
    memoryTables.beforeGet = null;

    memoryTables.beforeList = (table) => {
      if (table === 'GlobalDenyList') throw Object.assign(new Error('storage down'), { statusCode: 503 });
    };
    expect((await refusal(readChanges(g, INBOX, undefined, T0))).reason).toBe('policy-unavailable');
    expect(memoryTables.rows('IndexChangeCursors')).toHaveLength(0);
  });

  it('has at most two Graph requests in flight while it checks labels', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    const ids = Array.from({ length: 12 }, (_, i) => ({ id: `m${i}` }));
    const pages = { inbox1: [{ value: ids, delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=1` }] };
    const { graph, peak } = slowGraph(mailbox({ pages }));
    const page = await readChanges(grant(() => null, [], { graph }), INBOX, undefined, T0);
    expect(page.changes).toHaveLength(12);
    expect(peak()).toBe(2);
  });

  it('holds concurrent reads of one grant to two requests between them, and frees the grant when done', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    const msgs = (prefix: string) => Array.from({ length: 8 }, (_, i) => ({ id: `${prefix}${i}` }));
    const pages = {
      inbox1: [{ value: msgs('i'), delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=1` }],
      archive1: [{ value: msgs('a'), delta: `${G}/me/mailFolders/archive1/messages/delta?$deltatoken=1` }],
    };
    const { graph, peak } = slowGraph(mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages }));
    const g = grant(() => null, [], { graph });
    const read = await Promise.all([INBOX, ARCHIVE, INBOX, ARCHIVE].map((src) => readChanges(g, src, undefined, T0)));
    expect(read.map((p) => p.changes.length)).toEqual([8, 8, 8, 8]);
    expect(peak()).toBe(2);
    expect(activeGrantLimiters()).toBe(0);
  });

  it('gives each grant its own two slots', async () => {
    const ids = Array.from({ length: 8 }, (_, i) => ({ id: `m${i}` }));
    const pages = { inbox1: [{ value: ids, delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=1` }] };
    const { graph, peak } = slowGraph(mailbox({ pages }));
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    await Promise.all(['grant-1', 'grant-2'].map((grantId) => readChanges(grant(() => null, [], { graph, grantId }), INBOX, undefined, T0)));
    expect(peak()).toBeGreaterThan(2);
    expect(peak()).toBeLessThanOrEqual(4);
  });

  it('says to start again when Graph no longer knows the position', async () => {
    const g = grant(mailbox({ pages: { inbox1: [{ value: [], next: `${G}/me/mailFolders/inbox1/messages/delta?$skiptoken=7` }] } }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    expect((await refusal(readChanges(g, INBOX, p0.cursor, T0))).reason).toBe('resync-required');
  });

  it('is off by default: refuses with no Graph request and no table', async () => {
    delete process.env[CHANGE_FEED_ENV];
    const calls: Call[] = [];
    expect((await refusal(readChanges(grant(mailbox({ pages: twoPages }), calls), INBOX, undefined, T0))).reason).toBe('disabled');
    expect(calls).toEqual([]);
    expect(memoryTables.tables.has('IndexChangeCursors')).toBe(false);
    expect(memoryTables.tables.has('IndexPolicyRevision')).toBe(false);
  });
});

describe('drives', () => {
  const SITE = 'site-1';
  const DRIVE = 'b!drive1';
  const SRC: FeedSource = { kind: 'drive', siteId: SITE, driveId: DRIVE };
  const files: Record<string, { name: string; path: string; labels?: string[] }> = {
    f1: { name: 'plan.docx', path: `/drives/${DRIVE}/root:/Shared Documents/General` },
    f2: { name: 'deal.docx', path: `/drives/${DRIVE}/root:/Shared Documents/Finance/2026` },
    f3: { name: 'label.docx', path: `/drives/${DRIVE}/root:/Shared Documents/General`, labels: [BLOCKED] },
  };
  const route: Route = (path, method) => {
    if (path === `/sites/${SITE}/drives/${encodeURIComponent(DRIVE)}`) return { id: DRIVE };
    let m = /^\/drives\/[^/]+\/items\/([^/]+)\/extractSensitivityLabels$/.exec(path);
    if (m && method === 'POST') return { labels: (files[m[1]].labels ?? []).map((id) => ({ sensitivityLabelId: id })) };
    m = /^\/drives\/[^/]+\/items\/([^/]+)$/.exec(path);
    if (m) {
      const f = files[m[1]];
      if (!f) throw graphError(404);
      return { id: m[1], name: f.name, file: {}, size: 10, parentReference: { driveId: DRIVE, path: f.path } };
    }
    if (path.startsWith(`${G}/drives/${encodeURIComponent(DRIVE)}/root/delta`)) {
      return {
        value: [
          { id: 'root', root: {}, folder: {} },
          { id: 'dir', folder: {} },
          { id: 'f1', file: {}, lastModifiedDateTime: '2026-11-30T00:00:00Z' },
          { id: 'f2', file: {} },
          { id: 'f3', file: {} },
          { id: 'f4', file: {} },
          { id: 'old', deleted: { state: 'deleted' } },
        ],
        '@odata.deltaLink': `${G}/drives/${encodeURIComponent(DRIVE)}/root/delta(token='abc')`,
      };
    }
    throw new Error(`unexpected Graph path ${path}`);
  };

  it('needs the site on the allow-list, even when the list is empty', async () => {
    await setEnabledServices('tenant-a', ['mail', 'sharepoint']);
    expect((await refusal(readChanges(grant(route, []), SRC, undefined, T0))).reason).toBe('source-refused');
    await setAllowedSites('tenant-a', [{ id: 'site-2', name: 'Other' }]);
    expect((await refusal(readChanges(grant(route, []), SRC, undefined, T0))).reason).toBe('source-refused');
  });

  it('applies the deny list and labels to each changed file and reports refusals as removed', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    await setEnabledServices('tenant-a', ['mail', 'sharepoint']);
    await setAllowedSites('tenant-a', [{ id: SITE, name: 'Team' }]);
    await addGlobalDenyEntry('tenant-a', 'sharepoint', 'Finance', 'admin');
    const page = await readChanges(grant(route, []), SRC, undefined, T0);
    expect(page.complete).toBe(true);
    expect(page.changes).toEqual(expect.arrayContaining([
      { id: 'f1', change: 'upsert', lastModified: '2026-11-30T00:00:00Z' },
      { id: 'f2', change: 'removed' },
      { id: 'f3', change: 'removed' },
      { id: 'f4', change: 'removed' },
      { id: 'old', change: 'removed' },
    ]));
    expect(page.changes.map((c) => c.id)).not.toEqual(expect.arrayContaining(['root', 'dir']));
  });

  it('has at most two Graph requests in flight across the path reads and the label checks', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    await setEnabledServices('tenant-a', ['mail', 'sharepoint']);
    await setAllowedSites('tenant-a', [{ id: SITE, name: 'Team' }]);
    const { graph, peak } = slowGraph(route);
    const page = await readChanges(grant(() => null, [], { graph }), SRC, undefined, T0);
    expect(page.changes.find((c) => c.id === 'f1')).toMatchObject({ change: 'upsert' });
    expect(peak()).toBe(2);
  });
});

describe('policy revision', () => {
  it('rises on a policy write, rides on every page, and is left alone when the feed is off', async () => {
    const g = grant(mailbox({ pages: twoPages }), []);
    const p0 = await readChanges(g, INBOX, undefined, T0);
    await addUserDenyEntry(OWNER, 'mail', 'Private', 'owner');
    const p1 = await readChanges(g, INBOX, p0.cursor, T0);
    expect(p1.policyRevision).toBeGreaterThan(p0.policyRevision);

    // A setting that can't narrow what is readable does not raise it.
    await setReadOnlyServices('tenant-a', ['mail']);
    expect(await getPolicyRevision()).toBe(p1.policyRevision);

    // A different deployment default raises it.
    process.env.DEFAULT_MAIL_DENY_FOLDERS = 'Board';
    expect(await getPolicyRevision()).toBe(p1.policyRevision + 1);

    delete process.env[CHANGE_FEED_ENV];
    memoryTables.clear();
    await addGlobalDenyEntry('tenant-a', 'mail', 'Legal', 'admin');
    expect(memoryTables.tables.has('IndexPolicyRevision')).toBe(false);
  });
});

describe('checkFeedLink', () => {
  const mail = { kind: 'mailFolder' as const, ownerId: OWNER, folderIds: ['AAMkF='] };
  const drive = { kind: 'drive' as const, driveId: 'b!x' };
  it.each([
    `${G}/me/mailFolders/AAMkF%3D/messages/delta?$skiptoken=1`,
    `${G}/me/mailfolders('AAMkF=')/messages/delta?$deltatoken=1`,
    `${G}/users/${OWNER.toUpperCase()}/mailFolders('AAMkF=')/messages/microsoft.graph.delta()?$skiptoken=1`,
  ])('accepts %s', (link) => expect(checkFeedLink(link, mail)).not.toBeNull());
  it.each([
    `${G}/users/${OTHER_OWNER}/mailFolders/AAMkF%3D/messages/delta`,
    `${G}/me/mailFolders/other/messages/delta`,
    `${G}/me/mailFolders/AAMkF%3D/messages/delta/extra`,
    `${G}/me/mailFolders/AAMkF%3D/messages/delta/../../../../users/${OTHER_OWNER}/messages`,
    `${G}/me/mailFolders/AAMkF%3D%2F..%2Fx/messages/delta`,
    `https://graph.microsoft.com:8443/v1.0/me/mailFolders/AAMkF%3D/messages/delta`,
    `https://user@graph.microsoft.com/v1.0/me/mailFolders/AAMkF%3D/messages/delta`,
    `https://graph.microsoft.com/beta/me/mailFolders/AAMkF%3D/messages/delta`,
    `https://GRAPH.microsoft.com.evil.example/v1.0/me/mailFolders/AAMkF%3D/messages/delta`,
    'not a url',
  ])('refuses %s', (link) => expect(checkFeedLink(link, mail)).toBeNull());
  it('binds a drive link to its drive', () => {
    expect(checkFeedLink(`${G}/drives/b!x/root/delta(token='a')`, drive)).not.toBeNull();
    expect(checkFeedLink(`${G}/drives/b!y/root/delta`, drive)).toBeNull();
    expect(checkFeedLink(`${G}/me/drive/root/delta`, drive)).toBeNull();
    expect(checkFeedLink(`${G}/drives/b!x/items/root/children`, drive)).toBeNull();
  });
});

describe('the grant limiter', () => {
  /** A request whose streamed body yields `chunks`, counting streams open at once. */
  function streamingGraph(chunks: number) {
    let open = 0;
    let peak = 0;
    const graph = {
      api: () => {
        const req: Record<string, unknown> = {
          header: () => req,
          getStream: async () => {
            open++;
            peak = Math.max(peak, open);
            return (async function* () {
              try {
                for (let i = 0; i < chunks; i++) {
                  await new Promise((r) => setTimeout(r, 2));
                  yield Buffer.from([i]);
                }
              } finally {
                open--;
              }
            })();
          },
        };
        return req;
      },
    } as unknown as FeedGrant['graph'];
    return { graph, peak: () => peak };
  }

  it('holds a slot until a streamed body is read or abandoned', async () => {
    const { graph, peak } = streamingGraph(3);
    const limited = limitToGrant(graph, 'grant-stream', OPEN_FENCE);
    const readAll = async (stop?: number) => {
      const stream = (await limited.api('/x').header('a', 'b').getStream()) as AsyncIterable<unknown>;
      let n = 0;
      for await (const _chunk of stream) if (++n === stop) break;
    };
    await Promise.all([readAll(), readAll(1), readAll(), readAll(2), readAll()]);
    expect(peak()).toBe(2);
    expect(activeGrantLimiters()).toBe(0);
  });

  it('frees the slot when a request fails', async () => {
    const graph = { api: () => ({ get: () => Promise.reject(graphError(503)) }) } as unknown as FeedGrant['graph'];
    const limited = limitToGrant(graph, 'grant-fail', OPEN_FENCE);
    for (let i = 0; i < 3; i++) await expect(limited.api('/x').get()).rejects.toThrow('Graph 503');
    expect(activeGrantLimiters()).toBe(0);
  });
});

describe('the grant lease, across replicas', () => {
  /** Write the lease row as another replica would, for `grant-1`. */
  async function otherReplicaHolds(expiresAt: number): Promise<void> {
    const client = getTableClient('IndexGrantLeases');
    await client.createTable().catch(() => undefined);
    await client.upsertEntity({ partitionKey: 'lease', rowKey: 'grant-1', holder: 'replica-b', expiresAt: new Date(expiresAt).toISOString() }, 'Replace');
  }

  it('refuses a grant another replica is reading as grant-busy, before any Graph request and with no cursor', async () => {
    setGrantLeaseAttemptsForTests(1);
    await otherReplicaHolds(Date.now() + GRANT_LEASE_TTL_MS);
    const calls: Call[] = [];
    expect((await refusal(readChanges(grant(mailbox({ pages: twoPages }), calls), INBOX, undefined, T0))).reason).toBe('grant-busy');
    expect(calls).toEqual([]);
    expect(memoryTables.rows('IndexChangeCursors')).toHaveLength(0);
    expect(heldGrantLeases()).toBe(0);
    // Another grant is not held up by it.
    expect((await readChanges(grant(mailbox({ pages: twoPages }), [], { grantId: 'grant-2' }), INBOX, undefined, T0)).changes).toHaveLength(1);
  });

  it('takes over a dead replica\'s expired lease, and gives the lease up when the read ends', async () => {
    await otherReplicaHolds(Date.now() - 1);
    const page = await readChanges(grant(mailbox({ pages: twoPages }), []), INBOX, undefined, T0);
    expect(page.changes).toHaveLength(1);
    expect(memoryTables.rows('IndexGrantLeases')).toHaveLength(0);
    expect(heldGrantLeases()).toBe(0);
  });

  it('holds one lease for every concurrent read of a grant in the process', async () => {
    let peakRows = 0;
    const route = mailbox({ folders: { inbox1: 'Inbox', archive1: 'Archive' }, pages: twoPages });
    const { graph } = slowGraph((path) => {
      peakRows = Math.max(peakRows, memoryTables.rows('IndexGrantLeases').length);
      return route(path);
    });
    const g = grant(() => null, [], { graph });
    await Promise.all([INBOX, ARCHIVE, INBOX].map((src) => readChanges(g, src, undefined, T0)));
    expect(peakRows).toBe(1);
    expect(memoryTables.rows('IndexGrantLeases')).toHaveLength(0);
  });

  it('stops sending mid-page, and mints no cursor, once another replica has taken the lease', async () => {
    process.env.DEFAULT_BLOCKED_SENSITIVITY_LABELS = BLOCKED;
    setGrantLeaseHeartbeatMsForTests(5);
    const ids = Array.from({ length: 6 }, (_, i) => ({ id: `m${i}` }));
    const route = mailbox({ pages: { inbox1: [{ value: ids, delta: `${G}/me/mailFolders/inbox1/messages/delta?$deltatoken=1` }] } });
    const calls: Call[] = [];
    const inner = fakeGraph(route, calls);
    // The delta page comes back after the lease has been taken over and a renewal has failed.
    const graph = {
      api(path: string) {
        const chain = inner.api(path) as unknown as Record<string, (...a: unknown[]) => unknown>;
        const out: Record<string, unknown> = {
          header: (k: string, v: string) => { chain.header(k, v); return out; },
          select: () => out,
          expand: () => out,
          top: () => out,
          get: async () => {
            const res = await chain.get();
            if (path.includes('/messages/delta')) {
              await otherReplicaHolds(Date.now() + GRANT_LEASE_TTL_MS);
              await new Promise((r) => setTimeout(r, 30));
            }
            return res;
          },
        };
        return out;
      },
    } as unknown as FeedGrant['graph'];
    expect((await refusal(readChanges(grant(() => null, [], { graph }), INBOX, undefined, T0))).reason).toBe('grant-busy');
    // No label check went out after the delta page, and the items the label
    // gate couldn't check were not reported as removed under a new cursor.
    expect(calls.filter((c) => c.path.startsWith('/me/messages/'))).toEqual([]);
    expect(memoryTables.rows('IndexChangeCursors')).toHaveLength(0);
    // The other replica's lease is left alone.
    expect(memoryTables.rows('IndexGrantLeases')).toEqual([expect.objectContaining({ holder: 'replica-b' })]);
  });

  it('stops sending when the lease can\'t be confirmed in time, as when storage is down', async () => {
    setGrantLeaseHeartbeatMsForTests(null);
    const { fence, release } = await holdGrant('grant-1');
    expect(() => fence.assertCanSend()).not.toThrow();
    const now = Date.now();
    const spy = jest.spyOn(Date, 'now').mockReturnValue(now + GRANT_LEASE_TTL_MS - SEND_MARGIN_MS + 1);
    try {
      expect(() => fence.assertCanSend()).toThrow(expect.objectContaining({ reason: 'grant-busy' }));
    } finally {
      spy.mockRestore();
    }
    // Still refused with the clock back in range: a refusal sticks for the holder.
    expect(() => fence.assertCanSend()).toThrow(expect.objectContaining({ reason: 'grant-busy' }));
    await release();
  });
});
