/**
 * Index grants (services/indexGrants): a person's opt-in that lets the sync
 * copy read their mail for an outside index, through a separate registration
 * that carries delegated Mail.Read only.
 *
 * What these tests hold:
 *  - with the feature off, nothing runs and nothing is written;
 *  - a grant can't be used from anywhere but the sync copy's own loop, and
 *    not by a process holding a session store key;
 *  - a grant is refused for any write and for anything but its owner's mail,
 *    and never reads Junk, Deleted Items, Drafts or mail outside the window;
 *  - a grant is refused after every way it can end: opt-out, sign-out
 *    everywhere, departure (Entra refusing the token), expiry, a stop the
 *    index reports, an opt-in number that doesn't match, 14 days without a
 *    sync, and a registration that issues more than Mail.Read. A copy of the
 *    row restored from a backup stays refused;
 *  - every read fails closed when the stop record, the audit row or the
 *    day's count can't be written or read.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';
import { existsSync, readdirSync, readFileSync } from 'fs';
import { join } from 'path';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { memoryTables } from './fixtures/memoryTables';
import {
  GrantRefused,
  INDEX_GRANTS_ENV,
  GRANT_KEY_ENV,
  GRANT_CLIENT_ID_ENV,
  GRANT_CLIENT_SECRET_ENV,
  GRANT_REDIRECT_URI_ENV,
  MAIL_WINDOW_DAYS_ENV,
  DAILY_OPERATIONS_ENV,
  type GrantLifetime,
} from '../services/indexGrants/config.js';
import { grantConsentUrl, redeemGrantConsent, refreshGrantToken, setGrantTokenFetchForTests, type RedeemedConsent } from '../services/indexGrants/grantRegistration.js';
import {
  createGrant,
  describeGrant,
  endGrant,
  endGrantsForOwner,
  loadGrantSecret,
  noteGrantSyncSucceeded,
  recordIndexStop,
  renewGrant,
  resetGrantStoreForTests,
  storeRotatedToken,
} from '../services/indexGrants/grantStore.js';
import { confirmStop, readStops, resetStopRecordForTests, writeStop } from '../services/indexGrants/stopRecord.js';
import { grantOperationsToday, reserveGrantOperation, resetUsageForTests } from '../services/indexGrants/usage.js';
import { openGrantForSync, restrictToOwnMail, setGrantGraphFactoryForTests } from '../services/indexGrants/grantUse.js';
import { GRANT_LEASE_TTL_MS, heldGrantLeases, setGrantLeaseAttemptsForTests } from '../services/changeFeed/grantLease.js';
import { getTableClient } from '../services/storageClient.js';
import { setEnabledServices } from '../services/serviceSettings.js';
import { SYNC_READ_TABLES, SYNC_READ_WRITE_TABLES } from '../services/syncTables.js';

const TENANT = 'tenant-a';
const OWNER = '11111111-1111-1111-1111-111111111111';
const OTHER = '22222222-2222-2222-2222-222222222222';
const DAY = 24 * 60 * 60 * 1000;
const T0 = Date.parse('2026-12-01T00:00:00Z');
const DEK = randomBytes(32).toString('hex');
const HMAC = randomBytes(32).toString('hex');

// ── Environment ──

function baseEnv(): void {
  process.env[INDEX_GRANTS_ENV] = 'true';
  process.env[GRANT_KEY_ENV] = randomBytes(32).toString('hex');
  process.env.AZURE_CLIENT_ID = 'main-registration';
  process.env[GRANT_CLIENT_ID_ENV] = 'grant-registration';
  process.env[GRANT_CLIENT_SECRET_ENV] = 'grant-secret';
  process.env[GRANT_REDIRECT_URI_ENV] = 'https://mcp.example.com/api/index/grant/callback';
  process.env[MAIL_WINDOW_DAYS_ENV] = '365';
  process.env.MCP_CHANGE_FEED_ENABLED = 'true';
  process.env.INDEX_SYNC_ENABLED = 'true';
  delete process.env[DAILY_OPERATIONS_ENV];
}

/** The answering copy: answers people, holds both session store keys. */
function asAnsweringCopy(): void {
  delete process.env.MCP_RUN_MODE;
  process.env.MCP_SESSION_HMAC_KEY = HMAC;
  process.env.MCP_DATA_ENCRYPTION_KEY = DEK;
}

/** The sync copy: no session store key. */
function asSyncCopy(): void {
  process.env.MCP_RUN_MODE = 'sync';
  delete process.env.MCP_SESSION_HMAC_KEY;
  delete process.env.MCP_DATA_ENCRYPTION_KEY;
}

// ── A fake Entra token endpoint ──

interface Entra {
  requests: URLSearchParams[];
  /** Refresh tokens Entra still honours. */
  live: Set<string>;
  scope: string;
  idClaims: { oid: string; tid: string };
  status?: number;
  error?: string;
  /** Runs once when a refresh token is redeemed, before Entra answers. */
  onRefresh?: () => Promise<void>;
}

let entra: Entra;

function installEntra(): void {
  entra = { requests: [], live: new Set(), scope: 'https://graph.microsoft.com/Mail.Read openid offline_access', idClaims: { oid: OWNER, tid: TENANT } };
  setGrantTokenFetchForTests(async (_url, body) => {
    entra.requests.push(body);
    if (entra.status) return { status: entra.status, json: { error: entra.error } };
    if (body.get('grant_type') === 'authorization_code') {
      const rt = `rt-${randomBytes(6).toString('hex')}`;
      entra.live.add(rt);
      const idToken = `x.${Buffer.from(JSON.stringify(entra.idClaims)).toString('base64url')}.y`;
      return { status: 200, json: { access_token: 'at', refresh_token: rt, id_token: idToken, scope: entra.scope } };
    }
    const hook = entra.onRefresh;
    entra.onRefresh = undefined;
    if (hook) await hook();
    const rt = body.get('refresh_token') ?? '';
    if (!entra.live.has(rt)) return { status: 400, json: { error: 'invalid_grant' } };
    entra.live.delete(rt);
    const next = `rt-${randomBytes(6).toString('hex')}`;
    entra.live.add(next);
    return { status: 200, json: { access_token: `at-${next}`, refresh_token: next, scope: entra.scope } };
  });
}

function refreshes(): number {
  return entra.requests.filter((b) => b.get('grant_type') === 'refresh_token').length;
}

// ── A fake mailbox behind Graph ──

interface Call { path: string; method: string }
let calls: Call[];

const NOW_MS = () => clockMs;
let clockMs = T0;

function iso(ms: number): string {
  return new Date(ms).toISOString();
}

function graphError(statusCode: number): Error {
  return Object.assign(new Error(`Graph ${statusCode}`), { statusCode });
}

const FOLDERS: Record<string, { id: string; name: string }> = {
  inbox: { id: 'inbox1', name: 'Inbox' },
  inbox1: { id: 'inbox1', name: 'Inbox' },
  junkemail: { id: 'junk1', name: 'Junk Email' },
  junk1: { id: 'junk1', name: 'Junk Email' },
  deleteditems: { id: 'deleted1', name: 'Deleted Items' },
  deleted1: { id: 'deleted1', name: 'Deleted Items' },
  drafts: { id: 'drafts1', name: 'Drafts' },
  drafts1: { id: 'drafts1', name: 'Drafts' },
};

function messages(): Record<string, { parentFolderId: string; receivedDateTime: string }> {
  return {
    'm-new': { parentFolderId: 'inbox1', receivedDateTime: iso(T0 - DAY) },
    'm-old': { parentFolderId: 'inbox1', receivedDateTime: iso(T0 - 400 * DAY) },
  };
}

/** The top-level folder list, in two pages. */
const FOLDER_PAGE_2 = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken=2';

function route(path: string): unknown {
  if (path === '/me/mailFolders') {
    return { value: [{ id: 'inbox1', displayName: 'Inbox', childFolderCount: 0 }], '@odata.nextLink': FOLDER_PAGE_2 };
  }
  if (path === FOLDER_PAGE_2) return { value: [{ id: 'archive1', displayName: 'Archive', childFolderCount: 0 }] };
  let m = /^\/me\/mailFolders\/([^/?]+)$/.exec(path);
  if (m) {
    const f = Object.prototype.hasOwnProperty.call(FOLDERS, decodeURIComponent(m[1])) ? FOLDERS[decodeURIComponent(m[1])] : undefined;
    if (!f) throw graphError(404);
    return { id: f.id, displayName: f.name };
  }
  m = /^\/me\/messages\/([^/?]+)$/.exec(path);
  if (m) {
    const msg = messages()[decodeURIComponent(m[1])];
    if (!msg) throw graphError(404);
    return { id: m[1], ...msg, subject: 'Quarterly numbers', body: { contentType: 'text', content: 'The numbers are in the attached sheet.' } };
  }
  if (path === '/me/mailFolders/inbox1/messages') {
    // Answers whatever the query's filter says, as a Graph that ignored it would: the listing must still hold the window.
    const rows = Object.entries(messages()).map(([id, msg]) => ({ id, lastModifiedDateTime: msg.receivedDateTime, receivedDateTime: msg.receivedDateTime }));
    return { value: [...touchedOldMail, ...rows] };
  }
  if (/\/v1\.0\/me\/mailFolders\/inbox1\/messages\/delta/.test(path)) {
    return {
      value: Object.entries(messages()).map(([id, msg]) => ({ id, lastModifiedDateTime: msg.receivedDateTime, receivedDateTime: msg.receivedDateTime })),
      '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox1/messages/delta?$deltatoken=1',
    };
  }
  throw new Error(`unexpected Graph path ${path}`);
}

/** Old mail changed recently (flagged, moved), which the recent-mail listing sees first. */
let touchedOldMail: Array<{ id: string; lastModifiedDateTime: string; receivedDateTime: string }> = [];

/** Every `$filter` a request was built with, in order. */
let filters: string[] = [];

/** Runs after a Graph request has been answered, before its answer is handed back. */
let afterGraph: ((path: string) => Promise<void>) | null = null;

function fakeGraph() {
  return {
    api(path: string) {
      const run = async (method: string) => {
        calls.push({ path, method });
        const out = route(path);
        if (afterGraph) await afterGraph(path);
        return out;
      };
      const chain: Record<string, unknown> = {
        header: () => chain,
        select: () => chain,
        expand: () => chain,
        filter: (f: string) => (filters.push(f), chain),
        orderby: () => chain,
        top: () => chain,
        get: () => run('GET'),
        post: () => run('POST'),
        patch: () => run('PATCH'),
        put: () => run('PUT'),
        delete: () => run('DELETE'),
      };
      return chain;
    },
  } as never;
}

// ── Helpers ──

let optIn = 10;

async function consent(owner = OWNER): Promise<RedeemedConsent> {
  entra.idClaims = { oid: owner, tid: TENANT };
  return redeemGrantConsent({ code: 'code', codeVerifier: 'verifier', expect: { tenantId: TENANT, userId: owner } });
}

async function optInGrant(opts: { lifetime?: GrantLifetime; owner?: string; number?: number } = {}) {
  asAnsweringCopy();
  const owner = opts.owner ?? OWNER;
  optIn = opts.number ?? optIn + 1;
  const view = await createGrant({ owner: { userId: owner, email: 'owner@fabrikam.com' }, consent: await consent(owner), lifetime: opts.lifetime ?? '90d', optInNumber: optIn, now: clockMs });
  asSyncCopy();
  return view;
}

function open(over: { optInNumber?: number; ownerId?: string } = {}) {
  asSyncCopy();
  return openGrantForSync({ ownerId: over.ownerId ?? OWNER, optInNumber: over.optInNumber ?? optIn, now: NOW_MS });
}

async function refusal(p: Promise<unknown>): Promise<string> {
  try {
    await p;
  } catch (err) {
    if (err instanceof GrantRefused) return err.reason;
    throw err;
  }
  throw new Error('expected a refusal');
}

const INBOX = { folderId: 'inbox1' };

function grantRows() {
  return memoryTables.rows('IndexGrants');
}

beforeEach(async () => {
  memoryTables.clear();
  // The sync copy never creates a table; the template does (infra/sync-copy.bicep).
  memoryTables.createTables([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);
  memoryTables.beforeWrite = null;
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  resetGrantStoreForTests();
  resetStopRecordForTests();
  resetUsageForTests();
  baseEnv();
  asAnsweringCopy();
  installEntra();
  calls = [];
  afterGraph = null;
  touchedOldMail = [];
  filters = [];
  clockMs = T0;
  setGrantGraphFactoryForTests(() => fakeGraph());
  await setEnabledServices(TENANT, ['mail', 'calendar', 'sharepoint', 'onedrive']);
});

afterAll(() => {
  setGrantTokenFetchForTests();
  setGrantGraphFactoryForTests();
});

// ── Off by default ──

describe('with grants off', () => {
  it('refuses every entry point and writes nothing', async () => {
    const c = await consent();
    delete process.env[INDEX_GRANTS_ENV];
    entra.requests = [];
    const tablesBefore = [...memoryTables.tables.keys()].sort();
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: c, lifetime: '90d', optInNumber: 1 }))).toBe('disabled');
    expect(await refusal(describeGrant(undefined, OWNER))).toBe('disabled');
    expect(await refusal(endGrantsForOwner(undefined, OWNER))).toBe('disabled');
    expect(await refusal(redeemGrantConsent({ code: 'c', codeVerifier: 'v', expect: { tenantId: TENANT, userId: OWNER } }))).toBe('disabled');
    expect(() => grantConsentUrl({ state: 'a'.repeat(16), codeChallenge: 'b'.repeat(43) })).toThrow(GrantRefused);
    expect(await refusal(renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: c, lifetime: '90d', optInNumber: 2 }))).toBe('disabled');
    expect(await refusal(endGrant(undefined, OWNER, 'opted-out'))).toBe('disabled');
    expect(await refusal(recordIndexStop(undefined, OWNER, 2))).toBe('disabled');
    expect(await refusal(grantOperationsToday(TENANT, OWNER))).toBe('disabled');
    expect(await refusal(readStops(TENANT, OWNER))).toBe('disabled');
    expect(await refusal(writeStop(TENANT, OWNER, { kind: 'stop', reason: 'admin', source: 'server', coversThrough: 1 }))).toBe('disabled');
    expect(await refusal(confirmStop(TENANT, OWNER, `${'0'.repeat(15)}_${'a'.repeat(16)}`))).toBe('disabled');
    asSyncCopy();
    expect(await refusal(openGrantForSync({ ownerId: OWNER, optInNumber: 1 }))).toBe('disabled');
    expect(await refusal(loadGrantSecret(TENANT, OWNER))).toBe('disabled');
    expect(await refusal(storeRotatedToken(TENANT, OWNER, 'ig1_x', undefined, 'rt'))).toBe('disabled');
    expect(await refusal(noteGrantSyncSucceeded(TENANT, OWNER, 'ig1_x'))).toBe('disabled');
    expect(await refusal(reserveGrantOperation(TENANT, OWNER))).toBe('disabled');
    expect(await refusal(refreshGrantToken('rt'))).toBe('disabled');
    expect([...memoryTables.tables.keys()].sort()).toEqual(tablesBefore);
    expect(entra.requests).toHaveLength(0);
    expect(calls).toHaveLength(0);
  });
});

// ── Who can use one ──

describe('only the sync copy can use a grant', () => {
  it('the answering copy can create one and can\'t open it or read its token', async () => {
    await optInGrant();
    asAnsweringCopy();
    expect(await refusal(openGrantForSync({ ownerId: OWNER, optInNumber: optIn }))).toBe('not-sync-copy');
    expect(await refusal(loadGrantSecret(TENANT, OWNER))).toBe('not-sync-copy');
    expect(refreshes()).toBe(0);
    expect(calls).toHaveLength(0);
  });

  it('a sync copy holding either session store key is refused', async () => {
    await optInGrant();
    for (const [name, value] of [['MCP_DATA_ENCRYPTION_KEY', DEK], ['MCP_SESSION_HMAC_KEY', HMAC]]) {
      asSyncCopy();
      process.env[name] = value;
      expect(await refusal(openGrantForSync({ ownerId: OWNER, optInNumber: optIn }))).toBe('session-key-present');
    }
    expect(refreshes()).toBe(0);
  });

  it('an unknown run mode is refused', async () => {
    await optInGrant();
    process.env.MCP_RUN_MODE = 'syncc';
    expect(await refusal(openGrantForSync({ ownerId: OWNER, optInNumber: optIn }))).toBe('not-sync-copy');
  });

  it('no bearer or token is handed out, and the stored token is encrypted', async () => {
    const view = await optInGrant();
    const issued = [...entra.live][0];
    expect(JSON.stringify(view)).not.toContain(issued);
    asAnsweringCopy();
    expect(JSON.stringify(await describeGrant(undefined, OWNER))).not.toContain(issued);
    expect(JSON.stringify(grantRows())).not.toContain(issued);
  });

  it('a grant row edited in storage to live longer fails authentication', async () => {
    await optInGrant({ lifetime: '14d' });
    const row = grantRows()[0];
    memoryTables.table('IndexGrants').set(`${row.partitionKey}\u0000${row.rowKey}`, { ...row, lifetime: 'always' });
    expect(await refusal(open())).toBe('record-unavailable');
    expect(refreshes()).toBe(0);
  });
});

// ── The separate registration ──

describe('the grant registration', () => {
  it('must not be the registration people sign in through', async () => {
    process.env[GRANT_CLIENT_ID_ENV] = process.env.AZURE_CLIENT_ID;
    expect(await refusal(redeemGrantConsent({ code: 'c', codeVerifier: 'v', expect: { tenantId: TENANT, userId: OWNER } }))).toBe('misconfigured');
  });

  it('the grant key must not be a session store key', async () => {
    process.env[GRANT_KEY_ENV] = DEK;
    const c = await consent();
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: c, lifetime: '90d', optInNumber: 1 }))).toBe('misconfigured');
  });

  it('asks Entra for Mail.Read and nothing else', () => {
    const url = new URL(grantConsentUrl({ state: 'a'.repeat(16), codeChallenge: 'b'.repeat(43) }));
    expect(url.searchParams.get('client_id')).toBe('grant-registration');
    expect(url.searchParams.get('scope')).toBe('openid offline_access https://graph.microsoft.com/Mail.Read');
    expect(url.searchParams.get('code_challenge_method')).toBe('S256');
  });

  it('refuses a consent that carries more than Mail.Read', async () => {
    entra.scope = 'https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/Mail.Send offline_access';
    expect(await refusal(consent())).toBe('scope-refused');
    entra.scope = 'https://graph.microsoft.com/Mail.ReadWrite offline_access';
    expect(await refusal(consent())).toBe('scope-refused');
  });

  it('refuses a consent given by someone else', async () => {
    entra.idClaims = { oid: OTHER, tid: TENANT };
    expect(await refusal(redeemGrantConsent({ code: 'c', codeVerifier: 'v', expect: { tenantId: TENANT, userId: OWNER } }))).toBe('identity-mismatch');
  });

  it('stores only a consent this server redeemed, for the person it names', async () => {
    const forged = { tenantId: TENANT, ownerId: OWNER, scopes: ['Mail.Read'] } as RedeemedConsent;
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: forged, lifetime: '90d', optInNumber: 1 }))).toBe('identity-mismatch');
    const others = await consent(OTHER);
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: others, lifetime: '90d', optInNumber: 1 }))).toBe('identity-mismatch');
    expect(memoryTables.tables.has('IndexGrants') ? grantRows() : []).toHaveLength(0);
  });
});

// ── Reading ──

describe('reading through a grant', () => {
  it('reads the owner\'s mail inside the window, with GET requests only', async () => {
    await optInGrant();
    const session = await open();
    const page = await session.readChanges(INBOX);
    expect(page.changes).toEqual(expect.arrayContaining([
      expect.objectContaining({ id: 'm-new', change: 'upsert' }),
      { id: 'm-old', change: 'removed' },
    ]));
    const read = await session.batchRead(INBOX, ['m-new', 'm-old']);
    expect(read[0]).toEqual(expect.objectContaining({ itemId: 'm-new', outcome: 'changed' }));
    expect(read[1]).toEqual({ itemId: 'm-old', outcome: 'removed' });
    expect(await session.batchCheck(INBOX, ['m-new', 'm-old'])).toEqual([
      { itemId: 'm-new', outcome: 'allowed' },
      { itemId: 'm-old', outcome: 'removed' },
    ]);
    // The old message's body was never fetched.
    expect(calls.filter((c) => c.path === '/me/messages/m-old').length).toBe(2);
    expect(calls.every((c) => c.method === 'GET')).toBe(true);
    expect(calls.every((c) => /^(\/me\/|https:\/\/graph\.microsoft\.com\/v1\.0\/me\/)/.test(c.path))).toBe(true);
  });

  it('writes an audit row naming the grant for every operation', async () => {
    const view = await optInGrant();
    const session = await open();
    await session.readChanges(INBOX);
    await session.batchRead(INBOX, ['m-new']);
    const ops = memoryTables.rows('auditLog').filter((r) => String(r.operation).startsWith('index.grant_')).map((r) => [r.operation, r.reason, r.source]);
    expect(ops).toEqual(expect.arrayContaining([
      ['index.grant_open', `grant ${view.grantId}`, 'sync'],
      ['index.grant_changes', `grant ${view.grantId}`, 'sync'],
      ['index.grant_read', `grant ${view.grantId}`, 'sync'],
    ]));
  });

  it('lists a folder\'s recently changed messages for the presence check, ids only, audited as an operation', async () => {
    const view = await optInGrant();
    const session = await open();
    calls = [];
    const ids = await session.recentItems(INBOX, { changedAfter: iso(T0 - 30 * DAY), changedBefore: iso(T0 - 60 * 60 * 1000) }, 20);
    // The message changed 400 days ago is outside the window.
    expect(ids).toEqual(['m-new']);
    expect(calls).toEqual([{ path: '/me/mailFolders/inbox1/messages', method: 'GET' }]);
    const ops = memoryTables.rows('auditLog').filter((r) => r.operation === 'index.grant_recent').map((r) => [r.resource, r.reason, r.source]);
    expect(ops).toEqual([['mail:inbox1', `grant ${view.grantId}`, 'sync']]);
  });

  it('keeps the presence check\'s listing inside a narrow mail window, however recently old mail changed', async () => {
    process.env[MAIL_WINDOW_DAYS_ENV] = '7';
    await optInGrant();
    const session = await open();
    // Received 10 days ago, flagged an hour and a half ago: inside the change window, outside the grant's.
    touchedOldMail = [{ id: 'm-touched', lastModifiedDateTime: iso(clockMs - 90 * 60 * 1000), receivedDateTime: iso(T0 - 10 * DAY) }];
    calls = [];
    filters = [];
    const ids = await session.recentItems(INBOX, { changedAfter: iso(T0 - 30 * DAY), changedBefore: iso(T0 - 60 * 60 * 1000) }, 20);
    expect(ids).toEqual(['m-new']);
    expect(calls).toEqual([{ path: '/me/mailFolders/inbox1/messages', method: 'GET' }]);
    // The bound went to Graph with the query, not only applied to its answer.
    expect(filters).toHaveLength(1);
    const bound = /receivedDateTime ge (\S+)$/.exec(filters[0])?.[1];
    expect(bound).toBeDefined();
    expect(Date.parse(bound as string)).toBe(clockMs - 7 * DAY);
  });

  it('never reads Junk, Deleted Items or Drafts, by name or by id', async () => {
    await optInGrant();
    const session = await open();
    calls = [];
    for (const folderId of ['junkemail', 'junk1', 'deleteditems', 'deleted1', 'drafts', 'drafts1', 'JunkEmail']) {
      expect(await refusal(session.readChanges({ folderId }))).toBe('folder-refused');
      expect(await refusal(session.batchRead({ folderId }, ['m-new']))).toBe('folder-refused');
      expect(await refusal(session.recentItems({ folderId }, { changedAfter: iso(T0 - DAY), changedBefore: iso(T0) }, 5))).toBe('folder-refused');
    }
    expect(calls.filter((c) => /junk|deleted|drafts/i.test(c.path))).toHaveLength(0);
  });

  it('lets the sync loop note a success without moving the expiry', async () => {
    const view = await optInGrant({ lifetime: '14d' });
    clockMs = T0 + 3 * DAY;
    await noteGrantSyncSucceeded(undefined, OWNER, view.grantId, clockMs);
    asAnsweringCopy();
    const after = await describeGrant(undefined, OWNER);
    expect(after?.lastSyncAt).toBe(iso(T0 + 3 * DAY));
    expect(after?.expiresAt).toBe(view.expiresAt);
  });
});

describe('the grant\'s Graph client', () => {
  const graph = () => {
    calls = [];
    return restrictToOwnMail(fakeGraph(), OWNER);
  };

  it('refuses every write before it is sent', async () => {
    for (const method of ['post', 'patch', 'put', 'delete', 'update', 'del', 'create', 'putStream'] as const) {
      const req = graph().api('/me/messages/m-new') as unknown as Record<string, () => unknown>;
      expect(() => req[method]()).toThrow(expect.objectContaining({ reason: 'write-refused' }));
    }
    expect(calls).toHaveLength(0);
  });

  it('refuses everything but the owner\'s mail before it is sent', () => {
    for (const path of [
      '/me/sendMail',
      '/me/messages/m-new/send',
      '/me/messages/m-new/attachments',
      '/me/events',
      '/me/drive/root/children',
      '/me/contacts',
      `/users/${OTHER}/messages`,
      `/users/${OTHER}/mailFolders/inbox/messages/delta`,
      '/sites/site-1/drives',
      '/drives/d1/root/delta',
      '/$batch',
      '/users',
      'https://graph.microsoft.com/beta/me/messages',
      'https://evil.example/v1.0/me/messages',
      'https://graph.microsoft.com:8443/v1.0/me/messages',
      '/me/mailFolders/inbox1/childFolders/sub1',
      '/me/mailFolders/inbox1/childFolders/sub1/messages',
      '/me/mailFolders/inbox1/messages/m-new/move',
    ]) {
      expect(() => graph().api(path)).toThrow(expect.objectContaining({ reason: 'service-refused' }));
    }
    expect(calls).toHaveLength(0);
  });

  it('allows the owner\'s folders, messages and delta links', async () => {
    const g = graph();
    for (const path of [
      // The folder list the sync loop sends the index: the top level, and each folder's children.
      '/me/mailFolders',
      '/me/mailFolders/inbox1/childFolders',
      '/me/mailFolders/inbox1',
      '/me/messages/m-new',
      `/users/${OWNER}/mailFolders/inbox1/messages/delta`,
      'https://graph.microsoft.com/v1.0/me/mailFolders/inbox1/messages/delta?$deltatoken=1',
      "https://graph.microsoft.com/v1.0/me/mailFolders('inbox1')/messages/microsoft.graph.delta()",
    ]) {
      expect(() => g.api(path)).not.toThrow();
    }
  });
});

// ── How it ends ──

describe('a grant is refused after every way it can end', () => {
  /** Put a grant row back as it was, as a restored backup would. */
  function restore(row: Record<string, unknown>) {
    const t = memoryTables.tables.get('IndexGrants')!;
    t.set(`${String(row.partitionKey)}\u0000${String(row.rowKey)}`, row as never);
  }

  it('opting out', async () => {
    await optInGrant();
    const backup = grantRows()[0];
    const session = await open();
    asAnsweringCopy();
    await endGrant(undefined, OWNER, 'opted-out');
    expect(await describeGrant(undefined, OWNER)).toBeNull();
    asSyncCopy();
    calls = [];
    // An open session stops at its next operation, before any Graph request.
    expect(await refusal(session.readChanges(INBOX))).toBe('stopped');
    // The folder list too, the first read of a sync work.
    expect(await refusal(session.listFolders(10))).toBe('stopped');
    expect(calls).toHaveLength(0);
    expect(await refusal(open())).toBe('not-found');
    // A backup of the grant table taken before the stop is still refused.
    restore(backup);
    expect(await refusal(open())).toBe('stopped');
    expect(refreshes()).toBe(1);
    const stop = (await readStops(TENANT, OWNER)).find((s) => s.reason === 'opted-out');
    expect(stop).toEqual(expect.objectContaining({ kind: 'stop', coversThrough: optIn, confirmed: false }));
  });

  it('opting out part way through the folder list: no page after the stop', async () => {
    await optInGrant();
    const session = await open();
    calls = [];
    // Without a stop, the list takes both pages.
    expect(await session.listFolders(10)).toEqual({ overLimit: false, folderIds: ['inbox1', 'archive1'] });
    expect(calls.map((c) => c.path)).toEqual(['/me/mailFolders', FOLDER_PAGE_2]);

    calls = [];
    afterGraph = async (path) => {
      if (path !== '/me/mailFolders') return;
      asAnsweringCopy();
      await endGrant(undefined, OWNER, 'opted-out');
      asSyncCopy();
    };
    expect(await refusal(session.listFolders(10))).toBe('stopped');
    expect(calls.map((c) => c.path)).toEqual(['/me/mailFolders']);
    // The session stays ended: the next operation sends nothing.
    calls = [];
    afterGraph = null;
    expect(await refusal(session.batchCheck(INBOX, ['m-new']))).toBe('stopped');
    expect(calls).toHaveLength(0);
  });

  it('a stop recorded part way through a batch read: no message after it, and the call is refused, not a failed item', async () => {
    await optInGrant();
    const session = await open();
    calls = [];
    // The first two items go out together, on the grant's two slots; the stop lands before
    // either answer is back, so the third item's request is the one it has to catch.
    let stopWritten!: () => void;
    const stopped = new Promise<void>((resolve) => { stopWritten = resolve; });
    afterGraph = async (path) => {
      if (path === '/me/messages/m-new') {
        asAnsweringCopy();
        await writeStop(TENANT, OWNER, { kind: 'stop', reason: 'admin', source: 'server', coversThrough: optIn });
        asSyncCopy();
        stopWritten();
      } else if (path === '/me/messages/m-old') {
        await stopped;
      }
    };
    expect(await refusal(session.batchRead(INBOX, ['m-new', 'm-old', 'm-third']))).toBe('stopped');
    expect(calls.filter((c) => c.path.startsWith('/me/messages/')).map((c) => c.path).sort()).toEqual(['/me/messages/m-new', '/me/messages/m-old']);
  });

  it('signing out everywhere', async () => {
    await optInGrant();
    const backup = grantRows()[0];
    asAnsweringCopy();
    await endGrantsForOwner(undefined, OWNER);
    expect(await refusal(open())).toBe('not-found');
    restore(backup);
    expect(await refusal(open())).toBe('stopped');
    expect(refreshes()).toBe(0);
  });

  it('leaving the firm, or anything else that makes Entra refuse the token', async () => {
    await optInGrant();
    entra.live.clear();
    expect(await refusal(open())).toBe('refresh-refused');
    asAnsweringCopy();
    expect(await describeGrant(undefined, OWNER)).toBeNull();
    expect((await readStops(TENANT, OWNER)).map((s) => s.reason)).toContain('refresh-refused');
  });

  it('the chosen lifetime running out, which use never extends', async () => {
    const view = await optInGrant({ lifetime: '14d' });
    for (let day = 1; day <= 13; day++) {
      clockMs = T0 + day * DAY;
      const s = await open();
      await s.batchCheck(INBOX, ['m-new']);
      await noteGrantSyncSucceeded(undefined, OWNER, view.grantId, clockMs);
    }
    clockMs = T0 + 14 * DAY;
    expect(await refusal(open())).toBe('expired');
    asAnsweringCopy();
    expect(await describeGrant(undefined, OWNER)).toBeNull();
  });

  it('expiry is checked before every operation, not only at open', async () => {
    await optInGrant({ lifetime: '14d' });
    clockMs = T0 + 14 * DAY - 1000;
    const session = await open();
    clockMs = T0 + 14 * DAY;
    calls = [];
    expect(await refusal(session.batchRead(INBOX, ['m-new']))).toBe('expired');
    expect(calls).toHaveLength(0);
  });

  it('"always" has no end date and still ends every other way', async () => {
    const view = await optInGrant({ lifetime: 'always' });
    expect(view.expiresAt).toBeNull();
    for (let day = 10; day <= 400; day += 10) {
      clockMs = T0 + day * DAY;
      await open();
      await noteGrantSyncSucceeded(undefined, OWNER, view.grantId, clockMs);
    }
    asAnsweringCopy();
    await endGrantsForOwner(undefined, OWNER);
    expect(await refusal(open())).toBe('not-found');
  });

  it('14 days without a successful sync', async () => {
    await optInGrant({ lifetime: 'always' });
    clockMs = T0 + 14 * DAY + 1;
    expect(await refusal(open())).toBe('no-recent-sync');
    const stop = (await readStops(TENANT, OWNER)).find((s) => s.reason === 'no-recent-sync');
    expect(stop?.kind).toBe('stop');
    expect(refreshes()).toBe(0);
  });

  it('the index reporting the target stopped', async () => {
    await optInGrant();
    const backup = grantRows()[0];
    await recordIndexStop(undefined, OWNER, optIn + 1);
    expect(await refusal(open())).toBe('not-found');
    restore(backup);
    expect(await refusal(open())).toBe('stopped');
  });

  it('an opt-in number that doesn\'t match the index\'s', async () => {
    await optInGrant();
    expect(await refusal(open({ optInNumber: optIn + 5 }))).toBe('opt-in-mismatch');
    asAnsweringCopy();
    expect(await describeGrant(undefined, OWNER)).toBeNull();
    expect(refreshes()).toBe(0);
  });

  it('the registration issuing more than Mail.Read on refresh', async () => {
    await optInGrant();
    entra.scope = 'https://graph.microsoft.com/Mail.Read https://graph.microsoft.com/Mail.ReadWrite offline_access';
    expect(await refusal(open())).toBe('scope-refused');
    asAnsweringCopy();
    expect(await describeGrant(undefined, OWNER)).toBeNull();
    expect(calls).toHaveLength(0);
  });

  it('a newer opt-in replaces the older grant, and the older number stays refused', async () => {
    const first = await optInGrant();
    const backup = grantRows()[0];
    const second = await optInGrant();
    expect(second.grantId).not.toBe(first.grantId);
    restore(backup);
    expect(await refusal(open({ optInNumber: first.optInNumber }))).toBe('stopped');
  });
});

// ── Renewal under an open session ──

describe('a renewal never ends the renewed grant', () => {
  /** The person renews from the console: same grant id, the next opt-in number. */
  async function renew(lifetime: GrantLifetime = '365d') {
    asAnsweringCopy();
    const view = await renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: await consent(), lifetime, optInNumber: optIn + 1, now: clockMs });
    asSyncCopy();
    return view;
  }

  async function stillHeld(grantId: string, optInNumber: number) {
    asAnsweringCopy();
    const view = await describeGrant(undefined, OWNER);
    asSyncCopy();
    expect(view).toEqual(expect.objectContaining({ grantId, optInNumber }));
    expect(await readStops(TENANT, OWNER)).toEqual([]);
  }

  it('between operations: the old session is refused, the renewed grant stays and opens with its number', async () => {
    const first = await optInGrant();
    const session = await open();
    await session.batchCheck(INBOX, ['m-new']);
    const renewed = await renew();
    expect(renewed.grantId).toBe(first.grantId);
    calls = [];
    expect(await refusal(session.batchCheck(INBOX, ['m-new']))).toBe('renewed');
    // The session stays refused, and every refusal leaves the renewed grant alone.
    expect(await refusal(session.readChanges(INBOX))).toBe('renewed');
    expect(await refusal(session.listFolders(10))).toBe('renewed');
    expect(calls).toHaveLength(0);
    await stillHeld(first.grantId, optIn + 1);
    const next = await open({ optInNumber: optIn + 1 });
    expect(next.optInNumber).toBe(optIn + 1);
    await expect(next.batchCheck(INBOX, ['m-new'])).resolves.toBeDefined();
  });

  it('between requests: no page after the renewal, and the renewed grant stays', async () => {
    const first = await optInGrant();
    const session = await open();
    calls = [];
    afterGraph = async (path) => {
      if (path !== '/me/mailFolders') return;
      afterGraph = null;
      await renew();
    };
    expect(await refusal(session.listFolders(10))).toBe('renewed');
    expect(calls.map((c) => c.path)).toEqual(['/me/mailFolders']);
    await stillHeld(first.grantId, optIn + 1);
  });

  it('a work the index cut before the renewal is refused at open without ending the grant', async () => {
    const first = await optInGrant();
    const named = optIn;
    await renew();
    expect(await refusal(open({ optInNumber: named }))).toBe('renewed');
    expect(refreshes()).toBe(0);
    await stillHeld(first.grantId, named + 1);
  });

  it('a renewal landing after the open\'s checks: Entra refusing the old token doesn\'t delete the new grant', async () => {
    const first = await optInGrant();
    entra.onRefresh = async () => {
      await renew();
      asSyncCopy();
    };
    // The old token is refused once the renewal has replaced it.
    const oldToken = [...entra.live][0];
    entra.live.delete(oldToken);
    expect(await refusal(open())).toBe('refresh-refused');
    await stillHeld(first.grantId, optIn + 1);
  });

  it('endGrant with `only` ends nothing once the row has moved on', async () => {
    const first = await optInGrant();
    await renew();
    asAnsweringCopy();
    expect(await endGrant(undefined, OWNER, 'expired', { only: { grantId: first.grantId, optInNumber: first.optInNumber } })).toEqual({ ended: false, stopId: '' });
    asSyncCopy();
    await stillHeld(first.grantId, optIn + 1);
    asAnsweringCopy();
    expect((await endGrant(undefined, OWNER, 'expired', { only: { grantId: first.grantId, optInNumber: optIn + 1 } })).ended).toBe(true);
    expect(await describeGrant(undefined, OWNER)).toBeNull();
  });
});

// ── Fails closed ──

describe('every read fails closed', () => {
  it('when the stop record can\'t be read', async () => {
    await optInGrant();
    memoryTables.beforeList = (table) => {
      if (table === 'IndexGrantStops') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    expect(await refusal(open())).toBe('record-unavailable');
    expect(refreshes()).toBe(0);
  });

  it('when the stop record fails mid-session', async () => {
    await optInGrant();
    const session = await open();
    memoryTables.beforeList = (table) => {
      if (table === 'IndexGrantStops') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    calls = [];
    expect(await refusal(session.readChanges(INBOX))).toBe('record-unavailable');
    expect(calls).toHaveLength(0);
  });

  it('when the audit row can\'t be written', async () => {
    await optInGrant();
    const session = await open();
    memoryTables.beforeWrite = (table) => {
      if (table === 'auditLog') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    calls = [];
    expect(await refusal(session.batchRead(INBOX, ['m-new']))).toBe('audit-unavailable');
    expect(calls).toHaveLength(0);
    expect(await refusal(open())).toBe('audit-unavailable');
  });

  it('past the day\'s cap, and the person can see their count', async () => {
    process.env[DAILY_OPERATIONS_ENV] = '3';
    await optInGrant();
    // Opening is one operation: its excluded-folder lookups count like any other read.
    const session = await open();
    await session.batchCheck(INBOX, ['m-new']);
    await session.batchCheck(INBOX, ['m-new']);
    calls = [];
    expect(await refusal(session.batchCheck(INBOX, ['m-new']))).toBe('cap-reached');
    expect(calls).toHaveLength(0);
    expect(await grantOperationsToday(TENANT, OWNER, clockMs)).toBe(3);
    clockMs = T0 + DAY;
    await session.batchCheck(INBOX, ['m-new']);
  });

  it('opening past the day\'s cap, before any Graph request', async () => {
    process.env[DAILY_OPERATIONS_ENV] = '1';
    await optInGrant();
    await open();
    calls = [];
    expect(await refusal(open())).toBe('cap-reached');
    expect(calls).toHaveLength(0);
  });

  it('opening while another replica holds the grant: refused before any Graph request', async () => {
    const view = await optInGrant();
    setGrantLeaseAttemptsForTests(1);
    try {
      await getTableClient('IndexGrantLeases').upsertEntity({ partitionKey: 'lease', rowKey: view.grantId, holder: 'replica-b', expiresAt: new Date(Date.now() + GRANT_LEASE_TTL_MS).toISOString() }, 'Replace');
      calls = [];
      expect(await refusal(open())).toBe('try-again');
      expect(calls).toHaveLength(0);
      expect(memoryTables.rows('IndexGrantLeases')).toEqual([expect.objectContaining({ holder: 'replica-b' })]);
    } finally {
      setGrantLeaseAttemptsForTests();
    }
  });

  it('opening sends its lookups through the grant\'s two slots, and gives the lease back', async () => {
    await optInGrant();
    let inFlight = 0;
    let peak = 0;
    setGrantGraphFactoryForTests(() => {
      const inner = fakeGraph() as unknown as { api(path: string): Record<string, unknown> };
      return {
        api(path: string) {
          const chain = inner.api(path);
          const get = chain.get as () => Promise<unknown>;
          const wrapped: Record<string, unknown> = { ...chain, select: () => wrapped, top: () => wrapped, header: () => wrapped };
          wrapped.get = async () => {
            inFlight++;
            peak = Math.max(peak, inFlight);
            try {
              await new Promise((r) => setTimeout(r, 5));
              return await get();
            } finally {
              inFlight--;
            }
          };
          return wrapped;
        },
      } as never;
    });
    // An earlier session still reading while the grant is opened again, as when a work is reissued.
    const earlier = await open();
    calls = [];
    await Promise.all([open(), earlier.batchCheck(INBOX, ['m-new', 'm-old']), earlier.batchCheck(INBOX, ['m-new', 'm-old'])]);
    expect(calls.filter((c) => /^\/me\/mailFolders\/(junkemail|deleteditems|drafts)$/.test(c.path))).toHaveLength(3);
    expect(calls.filter((c) => c.path.startsWith('/me/messages/'))).toHaveLength(4);
    expect(peak).toBeLessThanOrEqual(2);
    expect(memoryTables.rows('IndexGrantLeases')).toHaveLength(0);
    expect(heldGrantLeases()).toBe(0);
  });

  it('when the day\'s count can\'t be written', async () => {
    await optInGrant();
    const session = await open();
    memoryTables.beforeWrite = (table) => {
      if (table === 'IndexGrantUsage') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    expect(await refusal(session.batchCheck(INBOX, ['m-new']))).toBe('record-unavailable');
  });

  it('when the window isn\'t set: the deployment has to choose one', async () => {
    await optInGrant();
    delete process.env[MAIL_WINDOW_DAYS_ENV];
    expect(await refusal(open())).toBe('misconfigured');
  });
});

// ── The stop record ──

describe('the stop record', () => {
  it('is append-only', async () => {
    const ops: string[] = [];
    memoryTables.beforeWrite = (table, op) => {
      if (table === 'IndexGrantStops') ops.push(op);
    };
    await optInGrant();
    asAnsweringCopy();
    await endGrant(undefined, OWNER, 'opted-out');
    const [stop] = await readStops(TENANT, OWNER);
    await confirmStop(TENANT, OWNER, stop.stopId);
    await recordIndexStop(undefined, OWNER, 99);
    expect(ops.length).toBeGreaterThan(0);
    expect(new Set(ops)).toEqual(new Set(['create']));
  });

  it('holds a new opt-in back while a stop waits for the index, and refuses a covered number for good', async () => {
    await optInGrant();
    asAnsweringCopy();
    await endGrant(undefined, OWNER, 'opted-out');
    const c = await consent();
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: c, lifetime: '90d', optInNumber: optIn + 1 }))).toBe('stopped');
    const [stop] = await readStops(TENANT, OWNER);
    await confirmStop(TENANT, OWNER, stop.stopId);
    expect(await refusal(createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: c, lifetime: '90d', optInNumber: optIn }))).toBe('stopped');
    const view = await createGrant({ owner: { userId: OWNER, email: 'o@fabrikam.com' }, consent: c, lifetime: '90d', optInNumber: optIn + 1 });
    optIn = view.optInNumber;
    await expect(open()).resolves.toBeDefined();
  });

  it('a row this build can\'t read covers every opt-in', async () => {
    await optInGrant();
    memoryTables.table('IndexGrantStops').set('x', { partitionKey: `mail:${TENANT}:${OWNER}`, rowKey: 'stop_x', stopId: 'x', kind: 'stop', coversThrough: 'garbled' } as never);
    expect(await refusal(open())).toBe('stopped');
  });
});

// ── Renewal ──

describe('renewing', () => {
  it('only the person, signed in, can renew; an agent key can\'t', async () => {
    await optInGrant();
    asAnsweringCopy();
    expect(await refusal(renewGrant({ by: { userId: OTHER }, ownerId: OWNER, consent: await consent(), lifetime: '365d', optInNumber: optIn + 1 }))).toBe('identity-mismatch');
    expect(await refusal(renewGrant({ by: { userId: OWNER, agentKey: { keyId: 'k' } }, ownerId: OWNER, consent: await consent(), lifetime: '365d', optInNumber: optIn + 1 }))).toBe('identity-mismatch');
  });

  it('counts the new lifetime from now, so a shorter choice takes effect at once', async () => {
    await optInGrant({ lifetime: '365d' });
    asAnsweringCopy();
    clockMs = T0 + 20 * DAY;
    const view = await renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: await consent(), lifetime: '14d', optInNumber: optIn + 1, now: clockMs });
    optIn += 1;
    expect(view.expiresAt).toBe(iso(T0 + 34 * DAY));
    clockMs = T0 + 34 * DAY;
    expect(await refusal(open())).toBe('expired');
  });

  it('needs a newer opt-in number, and can\'t bring back an expired grant', async () => {
    await optInGrant({ lifetime: '14d' });
    asAnsweringCopy();
    expect(await refusal(renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: await consent(), lifetime: '30d', optInNumber: optIn, now: clockMs }))).toBe('opt-in-mismatch');
    clockMs = T0 + 15 * DAY;
    expect(await refusal(renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: await consent(), lifetime: '30d', optInNumber: optIn + 1, now: clockMs }))).toBe('expired');
    expect(await describeGrant(undefined, OWNER)).toBeNull();
  });

  it('needs a fresh consent from the person renewing, not someone else\'s', async () => {
    await optInGrant();
    const theirs = await consent(OTHER);
    asAnsweringCopy();
    expect(await refusal(renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: theirs, lifetime: '30d', optInNumber: optIn + 1, now: clockMs }))).toBe('identity-mismatch');
    const forged = Object.freeze({ tenantId: TENANT, ownerId: OWNER, scopes: ['Mail.Read'] }) as RedeemedConsent;
    expect(await refusal(renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: forged, lifetime: '30d', optInNumber: optIn + 1, now: clockMs }))).toBe('identity-mismatch');
  });

  // Only the sync copy decrypts a stored grant (loadGrantSecret). Renewal runs
  // in the answering copy, so it must replace the token without opening it.
  it('never decrypts the stored token: renewing over a row whose token can\'t be decrypted still works', async () => {
    await optInGrant();
    const firstToken = [...entra.live][0];
    // Break the stored ciphertext. Any decrypt of it would fail authentication.
    const stored = memoryTables.table('IndexGrants');
    for (const [k, row] of stored) stored.set(k, { ...row, ciphertext: Buffer.from('not the token').toString('base64') });
    asSyncCopy();
    expect(await refusal(loadGrantSecret(TENANT, OWNER))).toBe('record-unavailable');
    asAnsweringCopy();
    const fresh = await consent();
    const view = await renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: fresh, lifetime: '30d', optInNumber: optIn + 1, now: clockMs });
    optIn += 1;
    expect(view.lifetime).toBe('30d');
    // The sync copy opens the renewed grant with the token from the new consent.
    entra.live.delete(firstToken);
    await expect(open()).resolves.toBeDefined();
  });

  it('a renewal while a sync session is open refuses the old session and leaves the renewed grant alone', async () => {
    await optInGrant();
    const session = await open();
    asAnsweringCopy();
    await renewGrant({ by: { userId: OWNER }, ownerId: OWNER, consent: await consent(), lifetime: '30d', optInNumber: optIn + 1, now: clockMs });
    optIn += 1;
    asSyncCopy();
    calls = [];
    expect(await refusal(session.listFolders(10))).toBe('renewed');
    expect(calls).toHaveLength(0);
    // The renewed grant is still there, with no stop written for it, and opens with its own number.
    expect(await describeGrant(undefined, OWNER)).toEqual(expect.objectContaining({ optInNumber: optIn }));
    expect(memoryTables.table('IndexGrantStops').size).toBe(0);
    await expect(open()).resolves.toBeDefined();
    // The old session stays refused.
    calls = [];
    expect(await refusal(session.batchCheck(INBOX, ['m-new']))).toBe('renewed');
    expect(calls).toHaveLength(0);
  });

  it('decryptWithKey appears once in the grant code, in loadGrantSecret after assertSyncCopy', () => {
    const dir = join(__dirname, '..', 'services', 'indexGrants');
    const hits = readdirSync(dir).flatMap((f) => {
      const src = readFileSync(join(dir, f), 'utf8');
      return [...src.matchAll(/decryptWithKey\(/g)].map((m) => ({ f, src, at: m.index ?? 0 }));
    });
    expect(hits.map((h) => h.f)).toEqual(['grantStore.ts']);
    const { src, at } = hits[0];
    const fn = src.lastIndexOf('export async function', at);
    expect(src.slice(fn, fn + 60)).toMatch(/^export async function loadGrantSecret\(/);
    expect(src.slice(fn, at)).toMatch(/assertSyncCopy\(\);/);
  });
});

// ── The tables the sync copy uses ──

/**
 * The site module's tables (src/services/siteIndex). Read from its
 * source when it is in the tree; until then its two tables are held for it.
 */
const SITE_TABLES = ['IndexChosenSites', 'IndexSiteTripwire'];
function siteModuleTables(): string[] {
  const dir = join(__dirname, '..', 'services', 'siteIndex');
  if (!existsSync(dir)) return SITE_TABLES;
  const files = readdirSync(dir).filter((f) => f.endsWith('.ts')).map((f) => join(dir, f));
  // The chosen list is the search index console's, and the site module reads
  // it through the console's reader, so the console modules it imports count.
  const consoleDir = join(__dirname, '..', 'services', 'indexConsole');
  const imported = files.flatMap((f) => [...readFileSync(f, 'utf8').matchAll(/from '\.\.\/indexConsole\/(\w+)\.js'/g)].map((m) => join(consoleDir, `${m[1]}.ts`)));
  const names = [...files, ...new Set(imported)]
    .flatMap((f) => [...readFileSync(f, 'utf8').matchAll(/\b\w*TABLE\w*\s*=\s*'(\w+)'|getTableClient\(\s*'(\w+)'/g)].map((m) => m[1] ?? m[2]));
  return [...new Set(names)];
}

/**
 * The tables the sync loop names (services/indexSync): its switch and
 * full-resync cap, and the asks to check now it sends, whose table the
 * webhook's module names (services/indexChanges/checkAsks.ts).
 */
function syncLoopTables(): string[] {
  const dir = join(__dirname, '..', 'services', 'indexSync');
  const files = [...readdirSync(dir).filter((f) => f.endsWith('.ts')).map((f) => join(dir, f)), join(__dirname, '..', 'services', 'indexChanges', 'checkAsks.ts')];
  return [...new Set(files.flatMap((f) => [...readFileSync(f, 'utf8').matchAll(/\b\w*TABLE\w*\s*=\s*'(\w+)'|getTableClient\(\s*'(\w+)'/g)].map((m) => m[1] ?? m[2])))];
}

describe('the tables the sync copy uses', () => {
  it('are the template\'s list: what a grant touches, the sync loop\'s and the site module\'s tables', async () => {
    const touched = new Set<string>();
    const written = new Set<string>();
    const sync = (): boolean => process.env.MCP_RUN_MODE === 'sync';
    memoryTables.beforeGet = (t) => void (sync() && touched.add(t));
    memoryTables.beforeList = (t) => void (sync() && touched.add(t));
    memoryTables.beforeWrite = (t) => {
      if (!sync()) return;
      touched.add(t);
      written.add(t);
    };

    // A grant's whole life in the sync copy: open (which rotates the refresh
    // token), the three operations, a recorded sync, and the end it reaches
    // when its lifetime runs out (a stop row, then the grant row deleted).
    const view = await optInGrant();
    // As on an install where no policy has changed since the feed was turned
    // on: the answering copy has never written the revision, so the sync copy
    // seeds it, which is why it needs write there.
    memoryTables.table('IndexPolicyRevision').clear();
    const session = await open();
    await session.readChanges(INBOX);
    await session.batchRead(INBOX, ['m-new']);
    await session.batchCheck(INBOX, ['m-new']);
    await noteGrantSyncSucceeded(undefined, OWNER, view.grantId, clockMs);
    clockMs += 91 * DAY;
    expect(await refusal(open())).toBe('expired');

    const listed = [...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES] as string[];
    expect([...touched].filter((t) => !listed.includes(t))).toEqual([]);
    // A table it writes must be read-write in the template; a read-only one never written.
    expect([...written].filter((t) => !(SYNC_READ_WRITE_TABLES as readonly string[]).includes(t))).toEqual([]);
    for (const t of ['IndexGrants', 'IndexGrantStops', 'IndexPolicyRevision', 'IndexChangeCursors', 'IndexGrantLeases', 'IndexGrantUsage', 'auditLog']) {
      expect(written).toContain(t);
    }
    // Nothing listed that neither module uses: the list is no wider than the code.
    const site = siteModuleTables();
    expect(site.filter((t) => !listed.includes(t))).toEqual([]);
    const loop = syncLoopTables();
    expect(loop.sort()).toEqual(['IndexCheckAsks', 'IndexSyncControl', 'IndexSyncResyncCap']);
    // The switch is read-only to the copy it stops; the cap and the asks it settles are written.
    expect(SYNC_READ_TABLES as readonly string[]).toContain('IndexSyncControl');
    expect(SYNC_READ_WRITE_TABLES as readonly string[]).toContain('IndexSyncResyncCap');
    expect(SYNC_READ_WRITE_TABLES as readonly string[]).toContain('IndexCheckAsks');
    expect([...new Set([...touched, ...site, ...loop])].sort()).toEqual([...listed].sort());
  });
});
