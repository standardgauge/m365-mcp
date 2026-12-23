/**
 * The webhook other systems call to check, rebuild or stop
 * (services/indexChanges, docs/index-changes.md).
 *
 * What these tests hold:
 *  - a signed request is taken once: the same signed request sent again is
 *    refused as replayed, and a retry signed again with the same request id
 *    is the same call, doing the work once;
 *  - a secret past its expiry is refused, and so is a timestamp outside the
 *    window, a wrong signature and a revoked credential;
 *  - a target outside the credential's limits, or an action it may not ask,
 *    refuses the whole call and does nothing; the firm can't be named;
 *  - a Microsoft workload's app-only Entra token is taken, and a delegated
 *    token, another audience or another key is refused; administrators
 *    issuing for one identity at the same moment, fresh or over a revoked
 *    credential, get one live credential, never two; once an identity has a
 *    reservation, only its live holder authenticates, and a revoked holder
 *    refuses the identity rather than promoting another row; and no Entra
 *    credential is issued until MCP_INDEX_CHANGES_ENTRA_ISSUE is on;
 *  - the rebuild cap: one rebuild a partition an hour, calls inside the hour
 *    join one later slot and hold the target, a fourth in 24 hours answers
 *    rebuild_cap and so does every later call until an administrator's
 *    rebuild from the console releases it;
 *  - rebuild and stop succeed only once the index has written the entry;
 *    otherwise they answer an error and the request stays waiting and held;
 *  - check keeps asks the sync copy sends as check_now, and alerts when they
 *    aren't sent;
 *  - one sender per ask: sync workers and replicas that read the same
 *    waiting ask send it once, only the sender holding the claim settles it,
 *    and a claim left by a sender that died is taken over;
 *  - a check whose asks were only partly kept answers not_queued_yet, never
 *    queued or sent, until a retry keeps the rest;
 *  - unusual volume alerts, once, and a concurrent burst over the threshold
 *    is counted in full and alerts once;
 *  - a request that proves no credential is refused without an audit row,
 *    both routes share one per-address limiter, and a concurrent burst of
 *    bearer tokens on a cold key cache fetches Entra's key set once;
 *  - every status lookup, accepted or refused, is in the audit log, and a
 *    refused call, unavailable included, names its system once the
 *    credential is proved, even when authentication itself refuses it;
 *  - with the feature off, both routes answer 404 and nothing is written;
 *    and the sync copy, which reads the setting itself, neither reads nor
 *    settles an ask already waiting and sends the index nothing.
 */
import { jest } from '@jest/globals';
import { createPublicKey, generateKeyPairSync, randomBytes, sign as signData, type JsonWebKey, type KeyObject } from 'crypto';
import type { HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

const handlers = new Map<string, (req: HttpRequest, ctx: InvocationContext) => Promise<HttpResponseInit>>();
jest.mock('@azure/functions', () => ({
  app: { http: (name: string, opts: { handler: (req: HttpRequest, ctx: InvocationContext) => Promise<HttpResponseInit> }) => handlers.set(name, opts.handler) },
}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = '99999999-9999-4999-8999-999999999999';

import { memoryTables } from './fixtures/memoryTables';
import { GRANT_KEY_ENV, GrantRefused, INDEX_GRANTS_ENV } from '../services/indexGrants/config.js';
import { resetGrantStoreForTests } from '../services/indexGrants/grantStore.js';
import { readControl, resetStopRecordForTests } from '../services/indexGrants/stopRecord.js';
import { setIndexConsoleCallsForTests, type CallOutcome, type ClearStatus, type IndexConsoleCalls, type IndexStatus, type IndexTarget } from '../services/indexConsole/indexCalls.js';
import { isHeld, resetRequestsForTests, retryWaiting, RETRY_INTERVAL_MS } from '../services/indexConsole/requests.js';
import { stopIndexConsoleForTests, tick } from '../services/indexConsole/retryLoop.js';
import { resetChosenSitesForTests } from '../services/indexConsole/chosenSites.js';
import { adminClear } from '../services/indexConsole/consoleService.js';
import { ENTRA_ISSUE_ENV, INDEX_CHANGES_ENV, VOLUME_ALERT_ENV } from '../services/indexChanges/config.js';
import { NONCE_KEEP_MS, resetNoncesForTests, signRequest, sweepNonces } from '../services/indexChanges/auth.js';
import { issueSystem, listSystems, resetSystemsForTests, revokeSystem, systemForObjectId, type SystemCredential } from '../services/indexChanges/systems.js';
import { CAP_ALERT_MARKER, REBUILD_SPACING_MS, resetRebuildCapForTests } from '../services/indexChanges/rebuildCap.js';
import { changeIdFor, resetChangesForTests, VOLUME_ALERT_MARKER } from '../services/indexChanges/changes.js';
import { alertStaleAsks, ASK_CLAIM_MS, planCheckAsks, resetCheckAsksForTests, STALE_ASK_MARKER, STALE_ASK_MS, waitingCheckAsks } from '../services/indexChanges/checkAsks.js';
import { setKeySetFetchForTests } from '../services/indexChanges/entraToken.js';
import { sendCheckAsks, tableCheckAskQueue } from '../services/indexSync/checkNow.js';
import { productionDeps } from '../services/indexSync/loop.js';
import { WriterClient } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import type { UserSession } from '../services/tokenCache.js';
import * as auditLog from '../services/auditLog.js';
import { DEFAULT_LIMITS, resetRateLimits } from '../services/rateLimit.js';

const TENANT = '99999999-9999-4999-8999-999999999999';
const OWNER = '11111111-1111-4111-8111-111111111111';
const OTHER = '22222222-2222-4222-8222-222222222222';
const ADMIN = '33333333-3333-4333-8333-333333333333';
const WORKLOAD = '44444444-4444-4444-8444-444444444444';
const SITE = 'fabrikam.sharepoint.com,aaaa,bbbb';
const MAILBOX: IndexTarget = { kind: 'mailbox', owner: OWNER };
const HOUR = 60 * 60_000;
const DAY = 24 * HOUR;
const HOST = 'https://mcp.example.com';

// ── A fake index for the clear calls ──

class FakeIndex implements IndexConsoleCalls {
  record = 0;
  calls: string[] = [];
  down = false;
  /** Clears answer in progress until this is set, then done with a zero count. */
  finished = false;
  private answered = new Map<string, CallOutcome<ClearStatus>>();
  private clears = new Map<string, ClearStatus>();

  async status(): Promise<CallOutcome<IndexStatus>> {
    return { ok: true, value: { partitions: [], newestRecord: this.record } };
  }

  async optIn(): Promise<CallOutcome<{ record: number }>> {
    return { ok: false, kind: 'refused', code: 'invalid_request' };
  }

  private async clearCall(kind: 'stop' | 'rebuild', input: { requestId: string; target: IndexTarget }): Promise<CallOutcome<ClearStatus>> {
    this.calls.push(`${kind}:${input.target.kind === 'mailbox' ? input.target.owner : input.target.kind === 'site' ? input.target.site : 'firm'}`);
    if (this.down) return { ok: false, kind: 'try_again', code: 'unavailable' };
    const first = this.answered.get(input.requestId);
    if (first) return first;
    const status: ClearStatus = { clearId: `c-${input.requestId}`, requestId: input.requestId, kind, target: input.target, state: 'in_progress', record: ++this.record, countBefore: 7, countAfter: null, backupExpiresAt: '2026-12-11T00:00:00Z' };
    this.clears.set(status.clearId, status);
    const outcome: CallOutcome<ClearStatus> = { ok: true, value: status };
    this.answered.set(input.requestId, outcome);
    return outcome;
  }

  stop(input: { requestId: string; target: IndexTarget }) {
    return this.clearCall('stop', input);
  }

  clear(input: { requestId: string; target: IndexTarget }) {
    return this.clearCall('rebuild', input);
  }

  async clearStatus(input: { clearId: string; requestId: string }): Promise<CallOutcome<ClearStatus>> {
    const c = this.clears.get(input.clearId);
    if (!c) return { ok: false, kind: 'refused', code: 'not_found' };
    return { ok: true, value: this.finished ? { ...c, state: 'done', countAfter: 0 } : c };
  }

  sent(prefix: string): string[] {
    return this.calls.filter((c) => c.startsWith(prefix));
  }
}

let index: FakeIndex;

// ── Calling the routes ──

// Loaded into this test's own module registry, so the routes use the fake index set below.
require('../functions/index/indexChanges');

interface Call {
  status: number;
  body: Record<string, unknown>;
  headers: Record<string, string>;
}

function request(method: 'POST' | 'GET', path: string, headers: Record<string, string>, body: string): HttpRequest {
  return {
    method,
    url: `${HOST}${path}`,
    headers: new Headers(headers),
    params: path.startsWith('/api/index/changes/') ? { changeId: path.slice('/api/index/changes/'.length) } : {},
    query: new URLSearchParams(),
    arrayBuffer: async () => new TextEncoder().encode(body).buffer,
  } as unknown as HttpRequest;
}

async function invoke(name: string, req: HttpRequest): Promise<Call> {
  const res = await handlers.get(name)!(req, { error: () => undefined, warn: () => undefined } as unknown as InvocationContext);
  return { status: res.status ?? 200, body: (res.jsonBody ?? {}) as Record<string, unknown>, headers: (res.headers ?? {}) as Record<string, string> };
}

interface Signer {
  id: string;
  secret: string;
}

function signedHeaders(s: Signer, method: string, path: string, body: string, opts: { at?: number; nonce?: string } = {}): Record<string, string> {
  const timestamp = String(Math.floor((opts.at ?? Date.now()) / 1000));
  const nonce = opts.nonce ?? randomBytes(16).toString('base64url');
  return {
    'content-type': 'application/json',
    'x-index-system': s.id,
    'x-index-timestamp': timestamp,
    'x-index-nonce': nonce,
    'x-index-signature': signRequest(s.secret, method, path, timestamp, nonce, body),
  };
}

async function post(s: Signer, payload: unknown, opts: { at?: number; nonce?: string } = {}): Promise<Call> {
  const body = JSON.stringify(payload);
  return invoke('indexChanges', request('POST', '/api/index/changes', signedHeaders(s, 'POST', '/api/index/changes', body, opts), body));
}

async function look(s: Signer, changeId: string, opts: { at?: number; nonce?: string } = {}): Promise<Call> {
  const path = `/api/index/changes/${changeId}`;
  return invoke('indexChangesStatus', request('GET', path, signedHeaders(s, 'GET', path, '', opts), ''));
}

async function issue(limits: unknown, days = 30, now?: number): Promise<Signer & { system: SystemCredential }> {
  const issued = await issueSystem({ name: 'offboarding', limits, auth: { kind: 'secret', days }, createdBy: 'admin@fabrikam.com', now });
  if (!issued?.secret) throw new Error('not issued');
  return { id: issued.system.systemId, secret: issued.secret, system: issued.system };
}

const ALL = { actions: ['check', 'rebuild', 'stop'], mailboxes: 'any', sites: [SITE] };

function adminSession(): UserSession {
  return { userId: ADMIN, email: 'admin@fabrikam.com', tenantId: TENANT, displayName: 'Admin', homeAccountId: '', accessToken: 'at', expiresAt: Date.now() + HOUR, sessionToken: 's', sessionCreatedAt: Date.now() } as unknown as UserSession;
}

function errorsLogged(spy: jest.SpiedFunction<typeof console.error>, marker: string): number {
  return spy.mock.calls.filter((c) => c.some((a) => typeof a === 'string' && a.includes(marker))).length;
}

beforeEach(() => {
  memoryTables.clear();
  memoryTables.beforeWrite = null;
  memoryTables.beforeCreate = null;
  resetGrantStoreForTests();
  resetStopRecordForTests();
  resetChosenSitesForTests();
  resetRequestsForTests();
  resetSystemsForTests();
  resetNoncesForTests();
  resetRebuildCapForTests();
  resetChangesForTests();
  resetCheckAsksForTests();
  stopIndexConsoleForTests();
  resetRateLimits();
  delete process.env.RATE_LIMIT_INDEX_CHANGES_PER_MINUTE;
  delete process.env.MCP_RUN_MODE;
  delete process.env[VOLUME_ALERT_ENV];
  process.env[INDEX_GRANTS_ENV] = 'true';
  process.env[INDEX_CHANGES_ENV] = 'true';
  process.env[ENTRA_ISSUE_ENV] = 'true';
  process.env[GRANT_KEY_ENV] = randomBytes(32).toString('hex');
  process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
  process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
  process.env.AZURE_CLIENT_ID = 'main-registration';
  index = new FakeIndex();
  setIndexConsoleCallsForTests(index);
});

afterEach(() => {
  jest.useRealTimers();
  jest.restoreAllMocks();
});

afterAll(() => {
  setIndexConsoleCallsForTests();
  setKeySetFetchForTests();
});

// ── Signing ──

describe('a signed request', () => {
  it('is taken once: the same signed request again is refused as replayed and does nothing', async () => {
    const s = await issue(ALL);
    const payload = { requestId: 'leaver-0001', action: 'stop', targets: [MAILBOX] };
    const nonce = randomBytes(16).toString('base64url');
    const first = await post(s, payload, { nonce });
    expect(first.status).toBe(200);
    expect(first.body).toEqual(expect.objectContaining({ action: 'stop', state: 'under_way', changeId: changeIdFor(s.id, 'leaver-0001') }));
    const replay = await post(s, payload, { nonce });
    expect([replay.status, replay.body.error]).toEqual([409, 'replayed']);
    expect(index.sent('stop')).toHaveLength(1);
  });

  it('retried with a new signature and the same request id, is the same call and does the work once', async () => {
    const s = await issue(ALL);
    const payload = { requestId: 'leaver-0002', action: 'stop', targets: [MAILBOX] };
    const a = await post(s, payload);
    const b = await post(s, payload);
    expect([a.status, b.status]).toEqual([200, 200]);
    expect(b.body.changeId).toBe(a.body.changeId);
    expect(index.sent('stop')).toHaveLength(1);
    // The same request id with another body is not the same call.
    const other = await post(s, { ...payload, targets: [{ kind: 'mailbox', owner: OTHER }] });
    expect([other.status, other.body.error]).toEqual([409, 'request_id_reused']);
    expect(index.sent('stop')).toHaveLength(1);
  });

  it('under a secret past its expiry is refused, and nothing is done', async () => {
    const issuedAt = Date.now() - 31 * DAY;
    const s = await issue(ALL, 30, issuedAt);
    const res = await post(s, { requestId: 'leaver-0003', action: 'stop', targets: [MAILBOX] });
    expect([res.status, res.body.error]).toEqual([401, 'secret_expired']);
    expect(index.calls).toEqual([]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
  });

  it('is refused with a timestamp outside five minutes, a wrong signature, an unknown or revoked credential, or no signature', async () => {
    const s = await issue(ALL);
    const payload = { requestId: 'leaver-0004', action: 'stop', targets: [MAILBOX] };
    expect((await post(s, payload, { at: Date.now() - 6 * 60_000 })).status).toBe(401);
    expect((await post(s, payload, { at: Date.now() + 6 * 60_000 })).status).toBe(401);
    expect((await post({ id: s.id, secret: 'not-the-secret' }, payload)).status).toBe(401);
    expect((await post({ id: `sys_${'x'.repeat(24)}`, secret: s.secret }, payload)).status).toBe(401);
    const body = JSON.stringify(payload);
    expect((await invoke('indexChanges', request('POST', '/api/index/changes', { 'content-type': 'application/json' }, body))).status).toBe(401);
    // Signed for another path.
    const wrongPath = signedHeaders(s, 'POST', '/api/index/other', body);
    expect((await invoke('indexChanges', request('POST', '/api/index/changes', wrongPath, body))).status).toBe(401);
    await revokeSystem(TENANT, s.id);
    expect((await post(s, payload)).status).toBe(401);
    expect(index.calls).toEqual([]);
  });

  it('keeps nonces only while their timestamps can still be inside the window', async () => {
    const s = await issue(ALL);
    await post(s, { requestId: 'leaver-0005', action: 'check', targets: [MAILBOX] });
    expect(memoryTables.rows('IndexChangeNonces')).toHaveLength(1);
    expect(await sweepNonces([s.id], Date.now() + NONCE_KEEP_MS - 1000)).toBe(0);
    expect(await sweepNonces([s.id], Date.now() + NONCE_KEEP_MS + 1000)).toBe(1);
    expect(memoryTables.rows('IndexChangeNonces')).toHaveLength(0);
  });
});

// ── Limits ──

describe('a credential\'s limits', () => {
  it('refuse a target outside them, and the whole call does nothing', async () => {
    const s = await issue({ actions: ['stop'], mailboxes: [OWNER], sites: [] });
    const res = await post(s, { requestId: 'leaver-0010', action: 'stop', targets: [MAILBOX, { kind: 'mailbox', owner: OTHER }] });
    expect([res.status, res.body.error]).toEqual([403, 'outside_limits']);
    const site = await post(s, { requestId: 'leaver-0011', action: 'stop', targets: [{ kind: 'site', site: SITE }] });
    expect([site.status, site.body.error]).toEqual([403, 'outside_limits']);
    expect(index.calls).toEqual([]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
    expect(memoryTables.rows('IndexChangeRequests')).toHaveLength(0);
  });

  it('refuse an action it may not ask, an item outside its sites, and the firm', async () => {
    const s = await issue({ actions: ['check'], mailboxes: 'any', sites: [] });
    const rebuild = await post(s, { requestId: 'reorg-0012', action: 'rebuild', targets: [MAILBOX] });
    expect([rebuild.status, rebuild.body.error]).toEqual([403, 'action_not_allowed']);
    const item = await post(s, { requestId: 'label-0013', action: 'check', targets: [{ kind: 'item', partition: { kind: 'site', site: SITE }, source: { kind: 'drive', driveId: 'b!d' }, itemId: '01ABC' }] });
    expect([item.status, item.body.error]).toEqual([403, 'outside_limits']);
    const firm = await post(s, { requestId: 'label-0014', action: 'check', targets: [{ kind: 'firm' }] });
    expect([firm.status, firm.body.error]).toEqual([400, 'invalid_request']);
    expect(index.calls).toEqual([]);
  });

  it('can\'t be issued for the firm, for nothing, or with no actions', async () => {
    for (const limits of [
      { actions: ['stop'], mailboxes: [], sites: [] },
      { actions: [], mailboxes: 'any', sites: [] },
      { actions: ['search'], mailboxes: 'any', sites: [] },
      { actions: ['stop'], mailboxes: 'firm', sites: [] },
    ]) {
      expect(await issueSystem({ name: 'x', limits, auth: { kind: 'secret', days: 30 }, createdBy: 'a' })).toBeNull();
    }
    expect(await issueSystem({ name: 'x', limits: ALL, auth: { kind: 'secret', days: 366 }, createdBy: 'a' })).toBeNull();
  });

  it('show another system\'s call to nobody else', async () => {
    const a = await issue(ALL);
    const b = await issue(ALL);
    const res = await post(a, { requestId: 'leaver-0015', action: 'stop', targets: [MAILBOX] });
    expect((await look(a, res.body.changeId as string)).status).toBe(200);
    expect((await look(b, res.body.changeId as string)).status).toBe(404);
  });
});

describe('the audit log', () => {
  const settle = () => new Promise((r) => setImmediate(r));
  const rows = (operation: string) => memoryTables.rows('auditLog').filter((r) => r.operation === operation).map((r) => [r.userId, r.result, r.resource, r.reason]);

  it('records every status lookup, accepted or refused, with the system that made it', async () => {
    const a = await issue(ALL);
    const b = await issue(ALL);
    const res = await post(a, { requestId: 'leaver-0016', action: 'stop', targets: [MAILBOX] });
    const changeId = res.body.changeId as string;
    expect((await look(a, changeId)).status).toBe(200);
    expect((await look(b, changeId)).status).toBe(404);
    expect((await look(a, 'not-a-change')).status).toBe(404);
    const path = `/api/index/changes/${changeId}`;
    const unsigned = await invoke('indexChangesStatus', request('GET', path, { ...signedHeaders(a, 'GET', path, ''), 'x-index-signature': `v1=${'A'.repeat(43)}` }, ''));
    expect(unsigned.status).toBe(401);
    await settle();
    expect(rows('index.change_status')).toEqual(expect.arrayContaining([
      [a.id, 'allowed', `change ${changeId}`, 'request leaver-0016, system offboarding'],
      [b.id, 'denied', `change ${changeId}`, 'not_found, system offboarding'],
      [a.id, 'denied', 'change not-a-change', 'not_found, system offboarding'],
    ]));
    // The unsigned lookup proved nothing, so it wrote nothing.
    expect(rows('index.change_status')).toHaveLength(3);
  });

  it('names the system on a call it refuses once the credential is proved', async () => {
    const s = await issue({ actions: ['check'], mailboxes: 'any', sites: [] });
    expect((await post(s, { requestId: 'reorg-0017', action: 'rebuild', targets: [MAILBOX] })).status).toBe(403);
    await settle();
    expect(rows('index.change')).toEqual([[s.id, 'denied', 'index changes', 'action_not_allowed, system offboarding']]);
  });

  it('names the system on a refusal that comes after its signature is proved: expired, replayed or unrecorded, but not stale', async () => {
    const expired = await issue(ALL, 30, Date.now() - 31 * DAY);
    const s = await issue(ALL);
    expect([(await look(expired, 'chg-1')).body.error, (await post(expired, { requestId: 'leaver-0018', action: 'stop', targets: [MAILBOX] })).body.error])
      .toEqual(['secret_expired', 'secret_expired']);
    expect((await look(s, 'chg-2', { at: Date.now() - 6 * 60_000 })).status).toBe(401);
    const nonce = randomBytes(16).toString('base64url');
    expect((await look(s, 'chg-3', { nonce })).status).toBe(404);
    expect([(await look(s, 'chg-3', { nonce })).body.error]).toEqual(['replayed']);
    memoryTables.beforeWrite = (table, op) => {
      if (table === 'IndexChangeNonces' && op === 'create') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    expect([(await look(s, 'chg-4')).status, (await post(s, { requestId: 'leaver-0019', action: 'stop', targets: [MAILBOX] })).status]).toEqual([503, 503]);
    memoryTables.beforeWrite = null;
    await settle();
    expect(rows('index.change_status')).toEqual(expect.arrayContaining([
      [expired.id, 'denied', 'change chg-1', 'secret_expired, system offboarding'],
      [s.id, 'denied', 'change chg-3', 'replayed, system offboarding'],
      [s.id, 'denied', 'change chg-4', 'unavailable, system offboarding'],
    ]));
    expect(rows('index.change')).toEqual(expect.arrayContaining([
      [expired.id, 'denied', 'index changes', 'secret_expired, system offboarding'],
      [s.id, 'denied', 'index changes', 'unavailable, system offboarding'],
    ]));
    expect(rows('index.change_status').filter((r) => r[0] === 'system')).toEqual([]);
    // A stale timestamp is what a captured request looks like sent again by
    // anyone, long after its nonce expired, so it writes nothing.
    expect(rows('index.change_status').filter((r) => r[2] === 'change chg-2')).toEqual([]);
  });

  it('records a call refused as unavailable after it was authenticated', async () => {
    const s = await issue(ALL);
    memoryTables.beforeWrite = (table, op) => {
      if (table === 'IndexRequests' && op === 'create') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    expect((await post(s, { requestId: 'reorg-0020', action: 'rebuild', targets: [MAILBOX] })).status).toBe(503);
    memoryTables.beforeWrite = null;
    await settle();
    expect(rows('index.change')).toEqual([[s.id, 'denied', 'index changes', 'unavailable, system offboarding']]);
  });
});

// ── Entra ──

describe('an Entra app-only token', () => {
  let key: KeyObject;

  function token(claims: Record<string, unknown>, kid = 'k1', signer: KeyObject = key): string {
    const header = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT', kid })).toString('base64url');
    const now = Math.floor(Date.now() / 1000);
    const body = Buffer.from(JSON.stringify({ iss: `https://login.microsoftonline.com/${TENANT}/v2.0`, tid: TENANT, aud: 'main-registration', iat: now - 60, nbf: now - 60, exp: now + 3600, oid: WORKLOAD, sub: WORKLOAD, ...claims })).toString('base64url');
    const sig = signData('RSA-SHA256', Buffer.from(`${header}.${body}`), signer).toString('base64url');
    return `${header}.${body}.${sig}`;
  }

  async function bearer(t: string, payload: unknown): Promise<Call> {
    return invoke('indexChanges', request('POST', '/api/index/changes', { authorization: `Bearer ${t}`, 'content-type': 'application/json' }, JSON.stringify(payload)));
  }

  beforeEach(async () => {
    const pair = generateKeyPairSync('rsa', { modulusLength: 2048 });
    key = pair.privateKey;
    const jwk = { ...pair.publicKey.export({ format: 'jwk' }), kid: 'k1' };
    setKeySetFetchForTests(async () => [jwk]);
    await issueSystem({ name: 'relabel job', limits: { actions: ['check'], mailboxes: 'any', sites: [] }, auth: { kind: 'entra', objectId: WORKLOAD }, createdBy: 'a' });
  });

  it('is taken for the workload it was issued to', async () => {
    const res = await bearer(token({}), { requestId: 'relabel-0020', action: 'check', targets: [MAILBOX] });
    expect([res.status, res.body.state]).toEqual([202, 'queued']);
  });

  it('is refused when delegated, for another audience, another tenant, another identity, expired, or signed by another key', async () => {
    const other = generateKeyPairSync('rsa', { modulusLength: 2048 }).privateKey;
    const now = Math.floor(Date.now() / 1000);
    const payload = { requestId: 'relabel-0021', action: 'check', targets: [MAILBOX] };
    for (const t of [
      token({ scp: 'User.Read' }),
      token({ aud: 'https://graph.microsoft.com' }),
      token({ tid: OTHER }),
      token({ iss: `https://login.microsoftonline.com/${OTHER}/v2.0` }),
      token({ oid: OTHER, sub: OTHER }),
      token({ sub: OTHER }),
      token({ exp: now - 600 }),
      token({}, 'k1', other),
      token({}, 'k2'),
    ]) {
      expect((await bearer(t, payload)).status).toBe(401);
    }
    expect(memoryTables.rows('IndexCheckAsks')).toHaveLength(0);
  });

  it('can\'t be issued twice for one identity', async () => {
    expect(await issueSystem({ name: 'again', limits: ALL, auth: { kind: 'entra', objectId: WORKLOAD }, createdBy: 'a' })).toBeNull();
  });

  /**
   * Hold every caller that reaches the credential write until `callers` have,
   * so each has already read the table and found the identity free.
   */
  function holdIssuesTogether(callers: number): void {
    let arrived = 0;
    let release!: () => void;
    const together = new Promise<void>((r) => (release = r));
    memoryTables.beforeCreate = async (table, e) => {
      if (table !== 'IndexChangeSystems' || !e.rowKey.startsWith('sys_')) return;
      if (++arrived === callers) release();
      if (arrived <= callers) await together;
    };
  }

  function liveEntra(objectId: string): Array<Record<string, unknown>> {
    return memoryTables.rows('IndexChangeSystems').filter((r) => r.authKind === 'entra' && r.objectId === objectId && r.revokedAt === '');
  }

  it('is issued once when administrators issue for one identity at the same moment', async () => {
    const issue = (name: string) => issueSystem({ name, limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: name });
    holdIssuesTogether(2);
    const results = await Promise.all([issue('first'), issue('second')]);
    expect(results.filter((r) => r !== null)).toHaveLength(1);
    expect(liveEntra(OTHER)).toHaveLength(1);
    const token2 = token({ oid: OTHER, sub: OTHER });
    const res = await bearer(token2, { requestId: 'relabel-0030', action: 'check', targets: [MAILBOX] });
    expect([res.status, res.body.state]).toEqual([202, 'queued']);
  });

  it('is issued again once revoked, and only once when two issues take it over at the same moment', async () => {
    const first = await issueSystem({ name: 'first', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' });
    await revokeSystem(TENANT, first!.system.systemId);
    const issue = (name: string) => issueSystem({ name, limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: name });
    holdIssuesTogether(2);
    const results = await Promise.all([issue('second'), issue('third')]);
    const won = results.filter((r) => r !== null);
    expect(won).toHaveLength(1);
    expect(liveEntra(OTHER).map((r) => r.systemId)).toEqual([won[0]!.system.systemId]);
    expect(memoryTables.rows('IndexChangeSystems').find((r) => r.rowKey === `entra_${OTHER}`)?.systemId).toBe(won[0]!.system.systemId);
    expect(await issue('fourth')).toBeNull();
  });

  it('is refused, writing nothing, for an identity two rows from before reservations already hold', async () => {
    // The state the pre-reservation race could leave: two live rows, no reservation.
    await issueSystem({ name: 'legacy one', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' });
    const rows = memoryTables.table('IndexChangeSystems');
    const [legacy] = liveEntra(OTHER) as Array<{ partitionKey: string; rowKey: string }>;
    expect(rows.delete(`${legacy.partitionKey}\u0000entra_${OTHER}`)).toBe(true);
    const secondId = 'sys_legacysecondrow0000';
    rows.set(`${legacy.partitionKey}\u0000${secondId}`, memoryTables.stamp({ ...legacy, rowKey: secondId, systemId: secondId, name: 'legacy two' }));
    expect(liveEntra(OTHER)).toHaveLength(2);
    const before = memoryTables.rows('IndexChangeSystems').length;
    expect(await issueSystem({ name: 'third', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' })).toBeNull();
    expect(memoryTables.rows('IndexChangeSystems')).toHaveLength(before);
    expect(liveEntra(OTHER)).toHaveLength(2);
    // Authentication still refuses the ambiguous identity.
    expect((await bearer(token({ oid: OTHER, sub: OTHER }), { requestId: 'relabel-0031', action: 'check', targets: [MAILBOX] })).status).toBe(401);
  });

  it('authenticates only the live reservation holder, and nothing once it is revoked, when a row without a reservation lands beside it', async () => {
    // A revision from before reservations, were one still running with
    // issuing on, writes its random row after this issue's own check: neither
    // write collides with the other.
    const legacyId = 'sys_oldrevisionrow00000';
    let landed = false;
    memoryTables.beforeCreate = async (table, e) => {
      if (table !== 'IndexChangeSystems' || landed || !e.rowKey.startsWith('sys_')) return;
      landed = true;
      memoryTables.table('IndexChangeSystems').set(
        `${e.partitionKey}\u0000${legacyId}`,
        memoryTables.stamp({ ...(e as Record<string, unknown>), partitionKey: e.partitionKey, rowKey: legacyId, systemId: legacyId, name: 'old revision' }),
      );
    };
    const issued = await issueSystem({ name: 'new revision', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' });
    memoryTables.beforeCreate = null;
    expect(landed).toBe(true);
    expect(issued).not.toBeNull();
    expect(liveEntra(OTHER).map((r) => r.systemId).sort()).toEqual([issued!.system.systemId, legacyId].sort());
    // Only the reservation's holder is the identity.
    expect((await systemForObjectId(TENANT, OTHER))?.systemId).toBe(issued!.system.systemId);
    const res = await bearer(token({ oid: OTHER, sub: OTHER }), { requestId: 'relabel-0032', action: 'check', targets: [MAILBOX] });
    expect([res.status, res.body.state]).toEqual([202, 'queued']);
    expect(await issueSystem({ name: 'third', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' })).toBeNull();
    // Revoking the holder refuses the identity from the next call; the other row is never promoted.
    await revokeSystem(TENANT, issued!.system.systemId);
    expect(await systemForObjectId(TENANT, OTHER)).toBeNull();
    expect((await bearer(token({ oid: OTHER, sub: OTHER }), { requestId: 'relabel-0033', action: 'check', targets: [MAILBOX] })).status).toBe(401);
  });

  it('refuses an identity whose reservation names no readable credential, even with one live row', async () => {
    expect(await issueSystem({ name: 'held', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' })).not.toBeNull();
    const rows = memoryTables.table('IndexChangeSystems');
    const key = `${(liveEntra(OTHER)[0] as { partitionKey: string }).partitionKey}\u0000entra_${OTHER}`;
    const reservation = rows.get(key) as { partitionKey: string; rowKey: string };
    expect(reservation).toBeDefined();
    for (const systemId of ['sys_nosuchcredential0000', 'not-a-system-id']) {
      rows.set(key, memoryTables.stamp({ ...reservation, systemId }));
      expect(liveEntra(OTHER)).toHaveLength(1);
      expect(await systemForObjectId(TENANT, OTHER)).toBeNull();
    }
  });

  it('issues no Entra credential until MCP_INDEX_CHANGES_ENTRA_ISSUE is on, and writes nothing', async () => {
    delete process.env[ENTRA_ISSUE_ENV];
    const before = memoryTables.rows('IndexChangeSystems').length;
    await expect(issueSystem({ name: 'staged', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' })).rejects.toThrow(GrantRefused);
    expect(memoryTables.rows('IndexChangeSystems')).toHaveLength(before);
    // A signing secret doesn't depend on reservations, so it is still issued.
    expect(await issueSystem({ name: 'signed', limits: ALL, auth: { kind: 'secret' }, createdBy: 'a' })).not.toBeNull();
    // The credential issued while it was on still authenticates.
    const res = await bearer(token({}), { requestId: 'relabel-0034', action: 'check', targets: [MAILBOX] });
    expect([res.status, res.body.state]).toEqual([202, 'queued']);
    process.env[ENTRA_ISSUE_ENV] = 'true';
    expect(await issueSystem({ name: 'staged', limits: ALL, auth: { kind: 'entra', objectId: OTHER }, createdBy: 'a' })).not.toBeNull();
  });

  it('writes nothing of a refused issue, and lists no reservation as a credential', async () => {
    const before = memoryTables.rows('IndexChangeSystems').length;
    expect(await issueSystem({ name: 'again', limits: ALL, auth: { kind: 'entra', objectId: WORKLOAD }, createdBy: 'a' })).toBeNull();
    expect(memoryTables.rows('IndexChangeSystems')).toHaveLength(before);
    expect((await listSystems(TENANT)).map((x) => x.name)).toEqual(['relabel job']);
  });

  /** A key-set fetch that waits until released, counting the times it is called. */
  function gatedKeySet(answer: () => Promise<JsonWebKey[]>): { fetches: () => number; release: () => void } {
    let fetches = 0;
    let release!: () => void;
    const gate = new Promise<void>((r) => (release = r));
    setKeySetFetchForTests(async () => {
      fetches++;
      await gate;
      return answer();
    });
    return { fetches: () => fetches, release };
  }

  it('in a concurrent burst on a cold key cache, fetches the key set once for all of them', async () => {
    const jwk = { ...createPublicKey(key).export({ format: 'jwk' }), kid: 'k1' } as JsonWebKey;
    const keySet = gatedKeySet(async () => [jwk]);
    const burst = Array.from({ length: 25 }, (_, i) => bearer(token({}), { requestId: `relabel-03${String(i).padStart(2, '0')}`, action: 'check', targets: [MAILBOX] }));
    // Let every call reach the key cache before the one fetch answers.
    await new Promise((r) => setImmediate(r));
    keySet.release();
    const answers = await Promise.all(burst);
    expect(answers.map((a) => a.status)).toEqual(Array(25).fill(202));
    expect(keySet.fetches()).toBe(1);
  });

  it('in a burst naming a key the set lacks, refetches once, and a failed fetch is not kept', async () => {
    const jwk = { ...createPublicKey(key).export({ format: 'jwk' }), kid: 'k1' } as JsonWebKey;
    let down = true;
    const keySet = gatedKeySet(async () => {
      if (down) throw new Error('key set answered HTTP 503');
      return [jwk];
    });
    const payload = { requestId: 'relabel-0330', action: 'check', targets: [MAILBOX] };
    const failing = Array.from({ length: 10 }, () => bearer(token({}), payload));
    await new Promise((r) => setImmediate(r));
    keySet.release();
    expect((await Promise.all(failing)).map((a) => a.status)).toEqual(Array(10).fill(401));
    expect(keySet.fetches()).toBe(1);

    down = false;
    const unknownKid = Array.from({ length: 10 }, () => bearer(token({}, 'k9'), payload));
    expect((await Promise.all(unknownKid)).map((a) => a.status)).toEqual(Array(10).fill(401));
    // One fetch after the failure, and the unknown key's refetch finds that set fresh.
    expect(keySet.fetches()).toBe(2);
    expect((await bearer(token({}), payload)).status).toBe(202);
    expect(keySet.fetches()).toBe(2);
  });
});

// ── Before a credential is proved ──

describe('a request that proves no credential', () => {
  const PATH = '/api/index/changes';

  function from(address: string, headers: Record<string, string>): Record<string, string> {
    return { ...headers, 'x-forwarded-for': address };
  }

  it('is refused on both routes without writing an audit row, while a proved refusal writes one', async () => {
    const audit = jest.spyOn(auditLog, 'logAccess');
    const s = await issue({ actions: ['stop'], mailboxes: [OWNER], sites: [] });
    const body = JSON.stringify({ requestId: 'leaver-0070', action: 'stop', targets: [MAILBOX] });
    const status = `${PATH}/${changeIdFor(s.id, 'leaver-0070')}`;
    const anonymous: Array<[string, HttpRequest]> = [
      ['indexChanges', request('POST', PATH, { 'content-type': 'application/json' }, body)],
      ['indexChanges', request('POST', PATH, signedHeaders({ id: s.id, secret: 'not-the-secret' }, 'POST', PATH, body), body)],
      ['indexChanges', request('POST', PATH, signedHeaders({ id: `sys_${'x'.repeat(24)}`, secret: s.secret }, 'POST', PATH, body), body)],
      ['indexChanges', request('POST', PATH, signedHeaders(s, 'POST', PATH, body, { at: Date.now() - 6 * 60_000 }), body)],
      ['indexChanges', request('POST', PATH, { authorization: 'Bearer a.b.c', 'content-type': 'application/json' }, body)],
      ['indexChangesStatus', request('GET', status, {}, '')],
      ['indexChangesStatus', request('GET', status, signedHeaders({ id: s.id, secret: 'not-the-secret' }, 'GET', status, ''), '')],
      ['indexChangesStatus', request('GET', status, { authorization: 'Bearer a.b.c' }, '')],
    ];
    for (const [name, req] of anonymous) expect([(await invoke(name, req)).body.error]).toEqual(['unauthenticated']);
    expect(audit).not.toHaveBeenCalled();
    expect(memoryTables.rows('IndexChangeNonces')).toHaveLength(0);

    // A refusal after the signature matched is the system's, and is audited.
    const outside = await post(s, { requestId: 'leaver-0071', action: 'stop', targets: [{ kind: 'mailbox', owner: OTHER }] });
    expect([outside.status, outside.body.error]).toEqual([403, 'outside_limits']);
    expect(audit).toHaveBeenCalledTimes(1);
    expect(audit).toHaveBeenCalledWith(expect.objectContaining({ operation: 'index.change', result: 'denied', userId: s.id, reason: 'outside_limits, system offboarding' }));
  });

  it('counts against one per-address limit shared by both routes, and the limit answers 429 before any work', async () => {
    expect(DEFAULT_LIMITS['index-changes']).toBe(60);
    process.env.RATE_LIMIT_INDEX_CHANGES_PER_MINUTE = '3';
    const audit = jest.spyOn(auditLog, 'logAccess');
    const s = await issue(ALL);
    const body = JSON.stringify({ requestId: 'leaver-0072', action: 'stop', targets: [MAILBOX] });
    const status = `${PATH}/${changeIdFor(s.id, 'leaver-0072')}`;
    const anon = (address: string) => invoke('indexChanges', request('POST', PATH, from(address, { 'content-type': 'application/json' }), body));

    expect((await anon('203.0.113.7')).status).toBe(401);
    expect((await anon('203.0.113.7')).status).toBe(401);
    expect((await invoke('indexChangesStatus', request('GET', status, from('203.0.113.7', {}), ''))).status).toBe(401);
    // The fourth from that address, on either route, is refused before it is read.
    const over = await anon('203.0.113.7');
    expect(over.status).toBe(429);
    expect(Number(over.headers['Retry-After'])).toBeGreaterThan(0);
    expect((await invoke('indexChangesStatus', request('GET', status, from('203.0.113.7', {}), ''))).status).toBe(429);
    // Even a properly signed call from that address waits out the window.
    const signed = await invoke('indexChanges', request('POST', PATH, from('203.0.113.7', signedHeaders(s, 'POST', PATH, body)), body));
    expect(signed.status).toBe(429);
    expect(memoryTables.rows('IndexChangeNonces')).toHaveLength(0);
    expect(index.calls).toEqual([]);
    expect(audit).not.toHaveBeenCalled();

    // Another address has its own window.
    const other = await invoke('indexChanges', request('POST', PATH, from('198.51.100.4', signedHeaders(s, 'POST', PATH, body)), body));
    expect(other.status).toBe(200);
    expect(index.sent('stop')).toHaveLength(1);
  });

  it('with the feature off, is never counted, so the route answers 404 and never 429', async () => {
    process.env.RATE_LIMIT_INDEX_CHANGES_PER_MINUTE = '2';
    delete process.env[INDEX_CHANGES_ENV];
    for (let i = 0; i < 10; i++) {
      expect((await invoke('indexChanges', request('POST', PATH, from('203.0.113.8', {}), '{}'))).status).toBe(404);
      expect((await invoke('indexChangesStatus', request('GET', `${PATH}/x`, from('203.0.113.8', {}), ''))).status).toBe(404);
    }
    // Turned on, the same address starts with a fresh window.
    process.env[INDEX_CHANGES_ENV] = 'true';
    expect((await invoke('indexChanges', request('POST', PATH, from('203.0.113.8', {}), '{}'))).status).toBe(401);
  });
});

// ── Rebuild and stop ──

describe('rebuild and stop', () => {
  it('succeed only once the index has written the entry; until then an error, with the target held and the request retried', async () => {
    const s = await issue(ALL);
    index.down = true;
    const payload = { requestId: 'leaver-0030', action: 'stop', targets: [MAILBOX] };
    const first = await post(s, payload);
    expect([first.status, first.body.error, first.body.state]).toEqual([503, 'not_cleared_yet', 'not_cleared_yet']);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);
    expect((await readControl(TENANT)).holds.map((h) => h.target)).toEqual([MAILBOX]);

    index.down = false;
    await retryWaiting(TENANT, Date.now() + RETRY_INTERVAL_MS);
    const retried = await post(s, payload);
    expect([retried.status, retried.body.state]).toEqual([200, 'under_way']);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
    // Sent twice by the retry, never a second request.
    expect(new Set(index.sent('stop'))).toEqual(new Set([`stop:${OWNER}`]));
    index.finished = true;
    const seen = await look(s, retried.body.changeId as string);
    expect(seen.body).toEqual(expect.objectContaining({ state: 'done', clears: [expect.objectContaining({ target: MAILBOX, state: 'done', countBefore: 7, countAfter: 0 })] }));
  });

  it('answers 503 when the clear can\'t be kept, does nothing, and a retry keeps it', async () => {
    const s = await issue(ALL);
    memoryTables.beforeWrite = (table, op) => {
      if (table === 'IndexRequests' && op === 'create') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    const payload = { requestId: 'reorg-0031', action: 'rebuild', targets: [MAILBOX] };
    const failed = await post(s, payload);
    expect([failed.status, failed.body.error]).toEqual([503, 'unavailable']);
    expect(index.calls).toEqual([]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
    memoryTables.beforeWrite = null;
    const ok = await post(s, payload);
    expect([ok.status, ok.body.state]).toEqual([200, 'under_way']);
    expect(index.sent('rebuild')).toHaveLength(1);
  });
});

describe('a retried call', () => {
  // A retry that finds the call left part way claims it first, so two at once resume it once.
  it('after a failure before anything was noted, two retries at once keep one clear, count one slot and note one result', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0060', action: 'rebuild', targets: [MAILBOX] };

    // The rebuild cap can't be written: the call fails before any slot or clear is noted, and is left to retry.
    memoryTables.beforeWrite = (table) => {
      if (table === 'IndexRebuildCap') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    const failed = await post(s, payload);
    memoryTables.beforeWrite = null;
    expect([failed.status, failed.body.error]).toEqual([503, 'unavailable']);
    const changeId = changeIdFor(s.id, 'reorg-0060');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    expect([row().state, row().results]).toEqual(['retry', '[]']);

    // Both retries read the row, left to retry with nothing noted, before either goes on.
    jest.setSystemTime(t0 + 60_000);
    let arrived = 0;
    let release!: () => void;
    const together = new Promise<void>((r) => (release = r));
    memoryTables.beforeGet = async (table) => {
      if (table !== 'IndexChangeRequests' || arrived >= 2) return;
      if (++arrived === 2) release();
      await together;
    };
    const [a, b] = await Promise.all([post(s, payload), post(s, payload)]);
    memoryTables.beforeGet = null;
    expect(arrived).toBe(2);

    // One claimed it and did the work; the other was asked to come back.
    expect([a.status, b.status].sort()).toEqual([200, 503]);
    expect([a, b].find((c) => c.status === 503)!.body.error).toBe('unavailable');
    // One clear sent and kept, one slot counted, one result noted, and the call kept.
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(1);
    const cap = memoryTables.rows('IndexRebuildCap');
    expect(cap).toHaveLength(1);
    expect(JSON.parse(String(cap[0].slots))).toEqual([t0 + 60_000]);
    expect(cap[0].pendingRequestId).toBeFalsy();
    expect(row().state).toBe('kept');
    const results = JSON.parse(String(row().results)) as Array<{ requestId: string }>;
    expect(results).toHaveLength(1);
    expect(results[0].requestId).toBe(memoryTables.rows('IndexRequests')[0].rowKey);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);

    // The one that was asked to come back finds the same call, and does nothing more.
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(1);
  });

  it('taken over from a request that stalled, is not set back to retry when the stalled one fails, and gives back the slot it took', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0061', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0061');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;

    // The first request records the call, then stalls reading the rebuild cap.
    let stalled!: () => void;
    let resume!: () => void;
    const reached = new Promise<void>((r) => (stalled = r));
    const unstall = new Promise<void>((r) => (resume = r));
    let held = false;
    memoryTables.beforeGet = async (table) => {
      if (table !== 'IndexRebuildCap' || held) return;
      held = true;
      stalled();
      await unstall;
    };
    const slow = post(s, payload);
    await reached;
    expect(row().state).toBe('open');

    // Past the takeover time a retry claims the call and keeps its clear.
    jest.setSystemTime(t0 + 3 * 60_000);
    const retry = await post(s, payload);
    expect([retry.status, retry.body.state]).toEqual([200, 'under_way']);
    expect(row().state).toBe('kept');
    const kept = row().results;

    // The stalled request goes on, finds the call no longer its own, and writes nothing to it.
    resume();
    const late = await slow;
    memoryTables.beforeGet = null;
    expect([late.status, late.body.error]).toEqual([503, 'unavailable']);
    expect([row().state, row().results]).toEqual(['kept', kept]);
    // One clear, and the slot the stalled request took for nothing is given back.
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(1);
    const cap = memoryTables.rows('IndexRebuildCap');
    expect(JSON.parse(String(cap[0].slots))).toEqual([t0 + 3 * 60_000]);
    expect(cap[0].pendingRequestId).toBeFalsy();
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
  });

  it('opened a later slot, then failed to note it after another call joined and kept it: the slot stays counted and pending', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const rebuild = (n: number) => post(s, { requestId: `reorg-${String(n).padStart(4, '0')}`, action: 'rebuild', targets: [MAILBOX] });
    expect((await rebuild(70)).status).toBe(200);
    jest.setSystemTime(t0 + 10 * 60_000);
    const opener = changeIdFor(s.id, 'reorg-0071');

    // The opener takes the later slot, then stalls before noting it on its call.
    let stalled!: () => void;
    let resume!: () => void;
    const reached = new Promise<void>((r) => (stalled = r));
    const unstall = new Promise<void>((r) => (resume = r));
    let held = false;
    memoryTables.beforeGet = async (table) => {
      if (table !== 'IndexChangeRequests' || held || !memoryTables.rows('IndexRebuildCap')[0]?.pendingRequestId) return;
      held = true;
      stalled();
      await unstall;
    };
    const slow = rebuild(71);
    await reached;
    const pending = memoryTables.rows('IndexRebuildCap')[0].pendingRequestId;

    // Another call joins that slot and keeps its clear.
    const joiner = await rebuild(72);
    expect([joiner.status, joiner.body.state]).toEqual([202, 'joined']);
    expect(memoryTables.rows('IndexRequests').filter((r) => r.state === 'waiting').map((r) => r.rowKey)).toEqual([pending]);

    // The opener's note then fails.
    memoryTables.beforeWrite = (table, op, entity) => {
      if (table === 'IndexChangeRequests' && op !== 'create' && entity.rowKey === opener) throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    resume();
    const late = await slow;
    memoryTables.beforeGet = null;
    memoryTables.beforeWrite = null;
    expect([late.status, late.body.error]).toEqual([503, 'unavailable']);

    // The joined clear still has its slot: counted, pending, and the target held.
    const cap = memoryTables.rows('IndexRebuildCap');
    expect(JSON.parse(String(cap[0].slots))).toEqual([t0, t0 + REBUILD_SPACING_MS]);
    expect(cap[0].pendingRequestId).toBe(pending);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);

    // A further call inside the hour joins that same slot rather than getting another.
    jest.setSystemTime(t0 + 20 * 60_000);
    expect((await rebuild(73)).body.state).toBe('joined');
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toHaveLength(2);

    // At the slot one clear goes, counted once.
    jest.setSystemTime(t0 + REBUILD_SPACING_MS + 1000);
    await retryWaiting(TENANT);
    expect(index.sent('rebuild')).toHaveLength(2);
    expect((await look(s, joiner.body.changeId as string)).body.state).toBe('under_way');
  });

  it('kept, then not read back for its answer: stays kept, and a retry answers it and does nothing more', async () => {
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0080', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0080');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;

    // The call is kept; one read of it for the answer then fails, and later reads recover.
    let failed = 0;
    memoryTables.beforeGet = (table, entity) => {
      if (table !== 'IndexChangeRequests' || entity.rowKey !== changeId || failed > 0 || row()?.state !== 'kept') return;
      failed++;
      throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    const first = await post(s, payload);
    memoryTables.beforeGet = null;
    expect(failed).toBe(1);
    expect([first.status, first.body.error]).toEqual([503, 'unavailable']);
    expect(row().state).toBe('kept');
    const kept = row().results;

    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    expect([row().state, row().results]).toEqual(['kept', kept]);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(1);
  });

  it('kept by a write whose answer was lost: stays kept, and a retry answers it and does nothing more', async () => {
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0081', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0081');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;

    // The write that keeps the call is stored, and its answer lost.
    memoryTables.afterWrite = (table, op, entity) => {
      if (table === 'IndexChangeRequests' && op !== 'create' && entity.rowKey === changeId && row().state === 'kept') {
        memoryTables.afterWrite = null;
        throw Object.assign(new Error('timeout'), { statusCode: 500 });
      }
    };
    const first = await post(s, payload);
    memoryTables.afterWrite = null;
    expect([first.status, first.body.error]).toEqual([503, 'unavailable']);
    expect(row().state).toBe('kept');

    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    expect(row().state).toBe('kept');
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(1);
  });
  // A failed write is reconciled before anything is given back: one stored with its answer lost
  // still names a clear, and that clear keeps its slot.
  it('noted its slot by a write whose answer was lost: the slot stays counted, and the retry keeps the clear under it', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0082', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0082');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;

    // The note naming the clear and its slot is stored, and its answer lost.
    memoryTables.afterWrite = (table, op, entity) => {
      if (table === 'IndexChangeRequests' && op !== 'create' && entity.rowKey === changeId && row().state === 'open' && row().results !== '[]') {
        memoryTables.afterWrite = null;
        throw Object.assign(new Error('timeout'), { statusCode: 500 });
      }
    };
    const first = await post(s, payload);
    memoryTables.afterWrite = null;
    expect([first.status, first.body.error]).toEqual([503, 'unavailable']);
    const noted = JSON.parse(String(row().results)) as Array<{ requestId: string }>;
    expect(noted).toHaveLength(1);
    expect(index.sent('rebuild')).toHaveLength(0);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);

    // The retry carries on from the note: it keeps that clear, counted under that slot.
    jest.setSystemTime(t0 + 60_000);
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests').map((r) => r.rowKey)).toEqual([noted[0].requestId]);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
  });

  it('kept its clear by a write whose answer was lost: the read finds it, and the call goes on with it', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0083', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0083');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;

    // The clear's request, the one this call noted, is stored, and its answer lost.
    memoryTables.afterWrite = (table, op, entity) => {
      if (table === 'IndexRequests' && op === 'create' && entity.rowKey === noted()) {
        memoryTables.afterWrite = null;
        throw Object.assign(new Error('timeout'), { statusCode: 500 });
      }
    };
    const first = await post(s, payload);
    memoryTables.afterWrite = null;
    expect([first.status, first.body.state]).toEqual([200, 'under_way']);
    expect(memoryTables.rows('IndexRequests').map((r) => r.rowKey)).toEqual([noted()]);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(row().state).toBe('kept');
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
  });

  // An outcome nobody can read is left as it is: the id stays noted and the target held, and the retry reads again.
  it('kept its clear by a write whose answer was lost, and could not read it back: the id stays noted, and the retry finds that clear', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0084', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0084');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;

    // The clear's request is stored and its answer lost; from then on, the request can't be read.
    let unreadable = false;
    memoryTables.afterWrite = (table, op, entity) => {
      if (table === 'IndexRequests' && op === 'create' && entity.rowKey === noted()) {
        memoryTables.afterWrite = null;
        unreadable = true;
        throw Object.assign(new Error('timeout'), { statusCode: 500 });
      }
    };
    memoryTables.beforeGet = (table) => {
      if (unreadable && table === 'IndexRequests') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    const first = await post(s, payload);
    memoryTables.afterWrite = null;
    memoryTables.beforeGet = null;
    expect([first.status, first.body.error]).toEqual([503, 'unavailable']);
    const kept = memoryTables.rows('IndexRequests');
    expect(kept).toHaveLength(1);
    // Still named by the call, its slot still counted, and the target still held.
    expect([row().state, noted()]).toEqual(['retry', kept[0].rowKey]);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);

    // The retry finds that clear rather than keeping a second, and it goes once, counted once.
    jest.setSystemTime(t0 + 2 * 60_000);
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([503, 'not_cleared_yet']);
    expect(memoryTables.rows('IndexRequests').map((r) => r.rowKey)).toEqual([kept[0].rowKey]);
    await retryWaiting(TENANT);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
  });

  it('did not store its clear, and could not read that it hadn\'t: the id stays noted and held, and the retry keeps the clear under it once', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0085', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0085');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;

    let unreadable = false;
    memoryTables.beforeWrite = (table, op, entity) => {
      if (table === 'IndexRequests' && op === 'create' && entity.rowKey === noted()) {
        memoryTables.beforeWrite = null;
        unreadable = true;
        throw Object.assign(new Error('down'), { statusCode: 503 });
      }
    };
    memoryTables.beforeGet = (table) => {
      if (unreadable && table === 'IndexRequests') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    const first = await post(s, payload);
    memoryTables.beforeWrite = null;
    memoryTables.beforeGet = null;
    expect([first.status, first.body.error]).toEqual([503, 'unavailable']);
    expect(memoryTables.rows('IndexRequests')).toHaveLength(0);
    const id = noted();
    expect(id).toBeTruthy();
    // Its hold stays: whether anything was kept under it isn't known.
    expect((await readControl(TENANT)).holds.map((h) => h.requestId)).toEqual([id]);

    jest.setSystemTime(t0 + 2 * 60_000);
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    expect(memoryTables.rows('IndexRequests').map((r) => r.rowKey)).toEqual([id]);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
  });

  it('did not store its clear, and its hold was let go before the retry: the id is refused, forgotten with its slot, and the next retry starts afresh', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0086', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0086');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;

    let unreadable = false;
    memoryTables.beforeWrite = (table, op, entity) => {
      if (table === 'IndexRequests' && op === 'create' && entity.rowKey === noted()) {
        memoryTables.beforeWrite = null;
        unreadable = true;
        throw Object.assign(new Error('down'), { statusCode: 503 });
      }
    };
    memoryTables.beforeGet = (table) => {
      if (unreadable && table === 'IndexRequests') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    expect((await post(s, payload)).status).toBe(503);
    memoryTables.beforeWrite = null;
    memoryTables.beforeGet = null;
    const spent = noted()!;

    // No request turned up for it, and the retry loop voided the id and let its hold go.
    expect((await readControl(TENANT)).holds.map((h) => h.requestId)).toEqual([spent]);
    jest.setSystemTime(t0 + 2 * 60_000);
    await retryWaiting(TENANT);
    expect((await readControl(TENANT)).holds).toEqual([]);

    // The retry is refused that id, which can't hold its target again: it forgets it and gives back its slot.
    const refused = await post(s, payload);
    expect([refused.status, refused.body.error]).toEqual([503, 'unavailable']);
    expect(memoryTables.rows('IndexRequests').map((r) => [r.rowKey, r.state])).toEqual([[spent, 'void']]);
    expect(noted()).toBeUndefined();
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([]);

    // The next starts afresh: one clear under a new id, one slot.
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    const requests = memoryTables.rows('IndexRequests').filter((r) => r.state !== 'void');
    expect(requests).toHaveLength(1);
    expect(requests[0].rowKey).not.toBe(spent);
    expect(noted()).toBe(requests[0].rowKey);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0 + 2 * 60_000]);
  });

  // The retry loop lets go of a hold no request stands behind while a retry may be keeping one under
  // the same id. The two are made to exclude each other on the request's own row: of the void and the
  // request, one is written, so a request is never kept under a hold that has been let go.
  async function unkeptAfterLostRead(s: Awaited<ReturnType<typeof issue>>, payload: { requestId: string; action: string; targets: unknown[] }, noted: () => string | undefined) {
    let unreadable = false;
    memoryTables.beforeWrite = (table, op, entity) => {
      if (table === 'IndexRequests' && op === 'create' && entity.rowKey === noted()) {
        memoryTables.beforeWrite = null;
        unreadable = true;
        throw Object.assign(new Error('down'), { statusCode: 503 });
      }
    };
    memoryTables.beforeGet = (table) => {
      if (unreadable && table === 'IndexRequests') throw Object.assign(new Error('down'), { statusCode: 503 });
    };
    expect((await post(s, payload)).status).toBe(503);
    memoryTables.beforeWrite = null;
    memoryTables.beforeGet = null;
    const id = noted()!;
    expect((await readControl(TENANT)).holds.map((h) => h.requestId)).toEqual([id]);
    return id;
  }

  it('is retried while the retry loop lets go of its orphaned hold, the retry reading first: the void lands first, and the retry is refused and starts afresh', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0087', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0087');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;
    const spent = await unkeptAfterLostRead(s, payload, noted);

    // The retry has read that no request is kept under the id, and is about to keep one. The retry
    // loop runs in between: it finds the hold with no request behind it, voids the id and lets go.
    jest.setSystemTime(t0 + 2 * 60_000);
    let swept = false;
    memoryTables.beforeCreate = async (table, entity) => {
      if (table === 'IndexRequests' && entity.rowKey === spent && (entity as { state?: unknown }).state === 'waiting') {
        memoryTables.beforeCreate = null;
        await retryWaiting(TENANT);
        swept = true;
      }
    };
    const refused = await post(s, payload);
    memoryTables.beforeCreate = null;
    expect(swept).toBe(true);
    expect([refused.status, refused.body.error]).toEqual([503, 'unavailable']);
    // No request was kept under the released hold: the row is the void.
    expect(memoryTables.rows('IndexRequests').map((r) => [r.rowKey, r.state])).toEqual([[spent, 'void']]);
    expect((await readControl(TENANT)).holds).toEqual([]);
    expect(index.sent('rebuild')).toHaveLength(0);
    expect(noted()).toBeUndefined();
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([]);

    // The next retry keeps one clear under a new id, held and counted once.
    const again = await post(s, payload);
    expect([again.status, again.body.state]).toEqual([200, 'under_way']);
    const requests = memoryTables.rows('IndexRequests').filter((r) => r.state !== 'void');
    expect(requests.map((r) => r.rowKey)).toEqual([noted()]);
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0 + 2 * 60_000]);
  });

  it('is retried while the retry loop lets go of its orphaned hold, the retry loop reading first: the request lands first and keeps its hold', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const payload = { requestId: 'reorg-0088', action: 'rebuild', targets: [MAILBOX] };
    const changeId = changeIdFor(s.id, 'reorg-0088');
    const row = () => memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)!;
    const noted = () => (JSON.parse(String(row()?.results ?? '[]')) as Array<{ requestId?: string } | null>)[0]?.requestId;
    const id = await unkeptAfterLostRead(s, payload, noted);

    // The retry loop has listed the requests, with none under the id, and is about to void it. The
    // retry runs in between and keeps its request; the index can't record it yet, so it stays waiting.
    jest.setSystemTime(t0 + 2 * 60_000);
    index.down = true;
    let retried: Awaited<ReturnType<typeof post>> | null = null;
    memoryTables.beforeCreate = async (table, entity) => {
      if (table === 'IndexRequests' && entity.rowKey === id && (entity as { state?: unknown }).state === 'void') {
        memoryTables.beforeCreate = null;
        retried = await post(s, payload);
      }
    };
    await retryWaiting(TENANT);
    memoryTables.beforeCreate = null;
    expect(retried).not.toBeNull();
    expect(retried!.body.state).toBe('not_cleared_yet');
    expect(row().state).toBe('kept');
    // The void was refused: the request is kept, and its hold stays.
    expect(memoryTables.rows('IndexRequests').map((r) => [r.rowKey, r.state])).toEqual([[id, 'waiting']]);
    expect((await readControl(TENANT)).holds.map((h) => h.requestId)).toEqual([id]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);

    // Once the index records it, the hold goes with it: one clear, under that id, counted once.
    index.down = false;
    await retryWaiting(TENANT, t0 + 4 * 60_000);
    expect(memoryTables.rows('IndexRequests').map((r) => [r.rowKey, r.state])).toEqual([[id, 'accepted']]);
    expect(index.record).toBe(1);
    expect((await readControl(TENANT)).holds).toEqual([]);
    expect(JSON.parse(String(memoryTables.rows('IndexRebuildCap')[0].slots))).toEqual([t0]);
  });
});

describe('the rebuild cap', () => {
  it('rebuilds once an hour, joins calls inside the hour to one later slot with the target held, and caps the fourth in 24 hours until an administrator releases it', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const rebuild = (n: number) => post(s, { requestId: `reorg-${String(n).padStart(4, '0')}`, action: 'rebuild', targets: [MAILBOX] });

    // The first goes at once.
    const first = await rebuild(1);
    expect([first.status, first.body.state]).toEqual([200, 'under_way']);
    expect(index.sent('rebuild')).toHaveLength(1);

    // Inside the hour: joined to the slot an hour after the first, and the target is held.
    jest.setSystemTime(t0 + 10 * 60_000);
    const second = await rebuild(2);
    const slot = new Date(t0 + REBUILD_SPACING_MS).toISOString();
    expect([second.status, second.body.state]).toEqual([202, 'joined']);
    expect(second.body.clears).toEqual([expect.objectContaining({ state: 'joined', slotAt: slot })]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);
    jest.setSystemTime(t0 + 40 * 60_000);
    const third = await rebuild(3);
    expect([third.status, third.body.state]).toEqual([202, 'joined']);
    // Both joined the same rebuild: nothing more sent yet, one clear waiting.
    expect(index.sent('rebuild')).toHaveLength(1);
    expect(memoryTables.rows('IndexRequests').filter((r) => r.state === 'waiting')).toHaveLength(1);

    // Not before the slot, even on the minute's retry.
    await retryWaiting(TENANT, t0 + 59 * 60_000);
    expect(index.sent('rebuild')).toHaveLength(1);
    // At the slot one clear goes for both calls, and each shows as under way.
    jest.setSystemTime(t0 + REBUILD_SPACING_MS + 1000);
    await retryWaiting(TENANT);
    expect(index.sent('rebuild')).toHaveLength(2);
    expect((await look(s, second.body.changeId as string)).body.state).toBe('under_way');
    expect((await look(s, third.body.changeId as string)).body.state).toBe('under_way');
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);

    // The third slot, two hours in.
    jest.setSystemTime(t0 + 2 * HOUR + 1000);
    expect((await rebuild(4)).status).toBe(200);
    expect(index.sent('rebuild')).toHaveLength(3);

    // A fourth in 24 hours: capped, and nothing sent or held.
    jest.setSystemTime(t0 + 3 * HOUR + 2000);
    const capped = await rebuild(5);
    expect([capped.status, capped.body.error]).toEqual([429, 'rebuild_cap']);
    expect(index.sent('rebuild')).toHaveLength(3);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
    expect(errorsLogged(errors, CAP_ALERT_MARKER)).toBe(1);

    // Still capped once the day has passed: only an administrator releases it.
    jest.setSystemTime(t0 + 2 * DAY);
    expect((await rebuild(6)).status).toBe(429);
    // Another partition isn't touched by it; a stop is never rationed.
    expect((await post(s, { requestId: 'reorg-0007', action: 'rebuild', targets: [{ kind: 'site', site: SITE }] })).status).toBe(200);
    expect((await post(s, { requestId: 'leaver-0008', action: 'stop', targets: [MAILBOX] })).status).toBe(200);

    // An administrator's rebuild from the console doesn't count, and releases the cap.
    await adminClear(adminSession(), MAILBOX, 'rebuild');
    const released = await rebuild(9);
    expect([released.status, released.body.state]).toEqual([200, 'under_way']);
    // The same request id as the capped call, retried after the release, now goes too.
    jest.setSystemTime(t0 + 2 * DAY + 2 * HOUR);
    expect((await rebuild(6)).status).toBe(200);
  });

  it('two calls joined to one slot at the same moment keep one clear, both joined, and the target stays held', async () => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const s = await issue(ALL);
    const rebuild = (n: number) => post(s, { requestId: `reorg-${String(n).padStart(4, '0')}`, action: 'rebuild', targets: [MAILBOX] });
    expect((await rebuild(21)).status).toBe(200);

    // Both calls look for the joined clear before either keeps it, so both go on to keep it.
    jest.setSystemTime(t0 + 10 * 60_000);
    let arrived = 0;
    let release!: () => void;
    const together = new Promise<void>((r) => (release = r));
    memoryTables.beforeGet = async (table) => {
      if (table !== 'IndexRequests' || arrived >= 2) return;
      if (++arrived === 2) release();
      await together;
    };
    const [a, b] = await Promise.all([rebuild(22), rebuild(23)]);
    memoryTables.beforeGet = null;
    expect(arrived).toBe(2);

    expect([a.status, a.body.state, b.status, b.body.state]).toEqual([202, 'joined', 202, 'joined']);
    expect(memoryTables.rows('IndexRequests').filter((r) => r.state === 'waiting')).toHaveLength(1);
    // The loser let go of nothing: the target is held, and the slot is still counted and pending.
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);
    expect((await readControl(TENANT)).holds.map((h) => h.target)).toEqual([MAILBOX]);
    const cap = memoryTables.rows('IndexRebuildCap');
    expect(cap).toHaveLength(1);
    expect(JSON.parse(String(cap[0].slots))).toHaveLength(2);
    expect(cap[0].pendingRequestId).toBeTruthy();

    // At the slot one clear goes for both.
    jest.setSystemTime(t0 + REBUILD_SPACING_MS + 1000);
    await retryWaiting(TENANT);
    expect(index.sent('rebuild')).toHaveLength(2);
    expect((await look(s, a.body.changeId as string)).body.state).toBe('under_way');
    expect((await look(s, b.body.changeId as string)).body.state).toBe('under_way');
  });

  it.each([
    ['the call that opened the slot keeps the clear first', 0],
    ['the call that joined the slot keeps the clear first', 1],
  ])('when two calls joined to one slot race to keep its clear, and %s, both are answered joined with one clear held and one slot counted', async (_case, firstToKeep) => {
    jest.useFakeTimers({ doNotFake: ['nextTick', 'setImmediate', 'queueMicrotask'] });
    const t0 = Date.parse('2026-12-01T08:00:00Z');
    jest.setSystemTime(t0);
    const a = await issue(ALL);
    const b = await issue(ALL);
    expect((await post(a, { requestId: 'reorg-0050', action: 'rebuild', targets: [MAILBOX] })).status).toBe(200);
    jest.setSystemTime(t0 + 10 * 60_000);

    // Both calls read the slot's clear and find none before either keeps it; then
    // they go on in the order the case names, so one keep meets the other's row.
    const arrived: Array<() => void> = [];
    let gated = 0;
    memoryTables.beforeGet = (table) => {
      if (table !== 'IndexRequests' || gated >= 2) return;
      gated++;
      return new Promise<void>((resolve) => {
        arrived.push(resolve);
        if (arrived.length === 2) {
          const order = firstToKeep === 0 ? arrived : [...arrived].reverse();
          for (const go of order) go();
        }
      });
    };
    const releases: string[] = [];
    memoryTables.beforeWrite = (table, op, entity) => {
      if (table === 'IndexGrantStops' && op === 'create' && entity.rowKey.startsWith('release_')) releases.push(entity.rowKey);
    };
    const [opened, joined] = await Promise.all([
      post(a, { requestId: 'reorg-0051', action: 'rebuild', targets: [MAILBOX] }),
      post(b, { requestId: 'reorg-0052', action: 'rebuild', targets: [MAILBOX] }),
    ]);
    memoryTables.beforeGet = null;
    memoryTables.beforeWrite = null;

    const slot = new Date(t0 + REBUILD_SPACING_MS).toISOString();
    expect(gated).toBe(2);
    expect([opened.status, opened.body.state, joined.status, joined.body.state]).toEqual([202, 'joined', 202, 'joined']);
    for (const res of [opened, joined]) expect(res.body.clears).toEqual([expect.objectContaining({ state: 'joined', slotAt: slot })]);

    // One clear waiting, its target held, and nobody let go of the hold.
    const waiting = memoryTables.rows('IndexRequests').filter((r) => r.state === 'waiting');
    expect(waiting).toHaveLength(1);
    const held = (await readControl(TENANT)).holds;
    expect(held.map((h) => [h.requestId, h.target])).toEqual([[waiting[0].requestId, MAILBOX]]);
    expect(releases).toEqual([]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(true);

    // One slot counted for both, still pending under that clear.
    const [cap] = memoryTables.rows('IndexRebuildCap');
    expect(JSON.parse(String(cap.slots))).toEqual([t0, t0 + REBUILD_SPACING_MS]);
    expect(cap.pendingRequestId).toBe(waiting[0].requestId);

    // At the slot the one clear goes for both calls.
    jest.setSystemTime(t0 + REBUILD_SPACING_MS + 1000);
    await retryWaiting(TENANT);
    expect(index.sent('rebuild')).toHaveLength(2);
    expect((await look(a, opened.body.changeId as string)).body.state).toBe('under_way');
    expect((await look(b, joined.body.changeId as string)).body.state).toBe('under_way');
  });

  it('counts only webhook rebuilds: an administrator\'s rebuilds never cap a partition', async () => {
    const s = await issue(ALL);
    for (let i = 0; i < 4; i++) await adminClear(adminSession(), MAILBOX, 'rebuild');
    const res = await post(s, { requestId: 'reorg-0040', action: 'rebuild', targets: [MAILBOX] });
    expect([res.status, res.body.state]).toEqual([200, 'under_way']);
  });
});

// ── Check ──

describe('check', () => {
  const item = (n: number) => ({ kind: 'item', partition: MAILBOX, source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: `msg-${n}` });

  it('keeps asks the sync copy sends as check_now, and hides nothing', async () => {
    const s = await issue(ALL);
    const targets = [...Array.from({ length: 150 }, (_, i) => item(i)), item(3), { kind: 'site', site: SITE }];
    const res = await post(s, { requestId: 'relabel-0050', action: 'check', targets });
    expect([res.status, res.body.state]).toEqual([202, 'queued']);
    expect(res.body.checks).toEqual([
      { partition: MAILBOX, items: 150, state: 'waiting', marked: null },
      { partition: { kind: 'site', site: SITE }, items: null, state: 'waiting', marked: null },
    ]);
    expect(index.calls).toEqual([]);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);

    // The sync copy sends them: the mailbox has a live grant here, the site isn't chosen.
    const sent: Array<{ call: string; body: Record<string, unknown> }> = [];
    const writer = new WriterClient(async (call, body) => {
      sent.push({ call, body });
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, marked: 150 };
    });
    const queue = tableCheckAskQueue();
    await sendCheckAsks({ enabled: () => queue.enabled(), waiting: () => queue.waiting(), liveGrant: async (p) => p.kind === 'mailbox' }, writer, () => false);
    expect(sent.map((c) => c.call)).toEqual(['check_now']);
    expect(sent[0].body).toEqual(expect.objectContaining({ partition: MAILBOX }));
    expect((sent[0].body.items as unknown[]).length).toBe(150);
    const seen = await look(s, res.body.changeId as string);
    expect(seen.body).toEqual(expect.objectContaining({ state: 'sent', checks: [expect.objectContaining({ state: 'marked', marked: 150 }), expect.objectContaining({ state: 'skipped' })] }));
  });

  it('splits more than 200 items in one mailbox into calls of 200, each item once', () => {
    const many = Array.from({ length: 205 }, (_, i) => ({ kind: 'item' as const, partition: { kind: 'mailbox' as const, owner: OWNER }, source: { kind: 'mail_folder' as const, folderId: 'inbox' }, itemId: `m${i}` }));
    const plan = planCheckAsks([...many, many[0]]);
    expect(plan.map((p) => p.items?.length)).toEqual([200, 5]);
  });

  it('keeps an ask refused as try again for the next step, and alerts once when one waits too long', async () => {
    const s = await issue(ALL);
    await post(s, { requestId: 'relabel-0051', action: 'check', targets: [MAILBOX] });
    const writer = new WriterClient(async () => ({ contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'unavailable', kind: 'try_again' } }));
    await sendCheckAsks({ ...tableCheckAskQueue(), liveGrant: async () => true }, writer, () => false);
    expect(await waitingCheckAsks(TENANT, 10)).toEqual([expect.objectContaining({ items: null, tries: 1, lastCode: 'unavailable' })]);
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    expect(await alertStaleAsks(TENANT, Date.now() + STALE_ASK_MS - 1000)).toBe(0);
    expect(await alertStaleAsks(TENANT, Date.now() + STALE_ASK_MS + 1000)).toBe(1);
    expect(await alertStaleAsks(TENANT, Date.now() + STALE_ASK_MS + 2000)).toBe(0);
    expect(errorsLogged(errors, STALE_ASK_MARKER)).toBe(1);
  });
});

// ── Check asks: one sender each, and the whole set ──

describe('check asks across sync workers', () => {
  /** A writer whose check_now answers are given out in turn, recording each call. */
  function answeringWriter(answers: Array<() => Promise<Record<string, unknown>>>): { writer: WriterClient; calls: Array<Record<string, unknown>> } {
    const calls: Array<Record<string, unknown>> = [];
    const writer = new WriterClient(async (_call, body) => {
      calls.push(body);
      const next = answers.shift();
      if (!next) throw new Error('more check_now calls than expected');
      return { contract: INDEX_PROTOCOL_VERSION, ...(await next()) };
    });
    return { writer, calls };
  }

  /** Hold every read of the waiting asks until `n` senders hold one, then let them all go: each reads the row before any claims it. */
  function lockstepReads(n: number): () => number {
    let waiting: Array<() => void> = [];
    let rounds = 0;
    memoryTables.beforeList = async (t, filter) => {
      if (t !== 'IndexCheckAsks' || !filter?.includes("state eq 'waiting'")) return;
      await new Promise<void>((resolve) => {
        waiting.push(resolve);
        if (waiting.length < n) return;
        const go = waiting;
        waiting = [];
        rounds++;
        for (const g of go) g();
      });
    };
    return () => rounds;
  }

  afterEach(() => {
    memoryTables.beforeList = null;
  });

  it('two workers of one replica and a second replica, reading the same waiting ask, send it once and settle it once', async () => {
    const s = await issue(ALL);
    const res = await post(s, { requestId: 'relabel-0070', action: 'check', targets: [MAILBOX] });
    expect(res.body.state).toBe('queued');
    // A duplicate would answer differently: the first caller marks 7, a second would see 0 or try again.
    const { writer, calls } = answeringWriter([async () => ({ ok: true, marked: 7 }), async () => ({ ok: true, marked: 0 }), async () => ({ ok: false, refusal: { code: 'unavailable', kind: 'try_again' } })]);
    const rounds = lockstepReads(3);
    const replicaA = tableCheckAskQueue();
    const replicaB = tableCheckAskQueue();
    const live = async () => true;
    const taken = await Promise.all([
      sendCheckAsks({ ...replicaA, liveGrant: live }, writer, () => false),
      sendCheckAsks({ ...replicaA, liveGrant: live }, writer, () => false),
      sendCheckAsks({ ...replicaB, liveGrant: live }, writer, () => false),
    ]);
    expect(rounds()).toBe(1);
    expect(taken.sort()).toEqual([0, 0, 1]);
    expect(calls).toHaveLength(1);
    const [row] = memoryTables.rows('IndexCheckAsks');
    expect(row).toEqual(expect.objectContaining({ state: 'marked', marked: '7', tries: '1', claimToken: '' }));
    const seen = await look(s, res.body.changeId as string);
    expect(seen.body).toEqual(expect.objectContaining({ state: 'sent', checks: [expect.objectContaining({ state: 'marked', marked: 7 })] }));
  });

  it('a sender whose claim was taken over settles nothing, so the outcome of the sender that holds it stands', async () => {
    const s = await issue(ALL);
    const res = await post(s, { requestId: 'relabel-0071', action: 'check', targets: [MAILBOX] });
    const t0 = Date.now();
    let answerSlow!: () => void;
    const slow = new Promise<void>((resolve) => (answerSlow = resolve));
    // The first sender's call hangs past its claim, then answers try again.
    const first = answeringWriter([
      async () => {
        await slow;
        return { ok: false, refusal: { code: 'unavailable', kind: 'try_again' } };
      },
    ]);
    const sending = sendCheckAsks({ ...tableCheckAskQueue(() => t0), liveGrant: async () => true }, first.writer, () => false);
    while (first.calls.length === 0) await new Promise((r) => setImmediate(r));

    // While the claim is live, another sender sends nothing.
    const idle = answeringWriter([]);
    expect(await sendCheckAsks({ ...tableCheckAskQueue(() => t0 + ASK_CLAIM_MS - 1), liveGrant: async () => true }, idle.writer, () => false)).toBe(0);
    expect(idle.calls).toHaveLength(0);

    // Once it is stale, the next sender takes it over, and the index takes it.
    const second = answeringWriter([async () => ({ ok: true, marked: 4 })]);
    expect(await sendCheckAsks({ ...tableCheckAskQueue(() => t0 + ASK_CLAIM_MS + 1), liveGrant: async () => true }, second.writer, () => false)).toBe(1);
    expect(second.calls).toHaveLength(1);

    // The first sender's late try again writes nothing over it.
    answerSlow();
    expect(await sending).toBe(1);
    const [row] = memoryTables.rows('IndexCheckAsks');
    expect(row).toEqual(expect.objectContaining({ state: 'marked', marked: '4', tries: '1' }));
    expect((await look(s, res.body.changeId as string)).body).toEqual(expect.objectContaining({ state: 'sent' }));
  });

  it('a sender that can\'t read the grant lets the ask go, uncounted, for the next step', async () => {
    const s = await issue(ALL);
    await post(s, { requestId: 'relabel-0072', action: 'check', targets: [MAILBOX] });
    const queue = tableCheckAskQueue();
    const none = answeringWriter([]);
    await sendCheckAsks({ ...queue, liveGrant: async () => Promise.reject(new Error('grant store down')) }, none.writer, () => false);
    expect(memoryTables.rows('IndexCheckAsks')).toEqual([expect.objectContaining({ state: 'waiting', tries: '0', claimToken: '' })]);
    const ok = answeringWriter([async () => ({ ok: true, marked: 1 })]);
    expect(await sendCheckAsks({ ...queue, liveGrant: async () => true }, ok.writer, () => false)).toBe(1);
    expect(ok.calls).toHaveLength(1);
  });

  it('a check kept only in part answers not_queued_yet, even once the part kept is sent, until a retry keeps the rest', async () => {
    const s = await issue(ALL);
    const targets = [MAILBOX, { kind: 'site', site: SITE }];
    // The second ask's write fails once, after the first is kept.
    let failed = false;
    memoryTables.beforeCreate = (t, e) => {
      if (t === 'IndexCheckAsks' && e.rowKey.endsWith('_001') && !failed) {
        failed = true;
        throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
      }
    };
    const res = await post(s, { requestId: 'relabel-0073', action: 'check', targets });
    expect([res.status, res.body.error]).toEqual([503, 'unavailable']);
    const changeId = changeIdFor(s.id, 'relabel-0073');
    expect(memoryTables.rows('IndexCheckAsks')).toHaveLength(1);
    expect(memoryTables.rows('IndexChangeRequests').find((r) => r.rowKey === changeId)).toEqual(expect.objectContaining({ asksPlanned: '2', state: 'retry' }));

    // The part kept is sent, and the lookup still won't call it sent.
    const one = answeringWriter([async () => ({ ok: true, marked: 3 })]);
    await sendCheckAsks({ ...tableCheckAskQueue(), liveGrant: async () => true }, one.writer, () => false);
    const partial = await look(s, changeId);
    expect([partial.status, partial.body.state]).toEqual([200, 'not_queued_yet']);
    expect(partial.body.checks).toEqual([expect.objectContaining({ state: 'marked', marked: 3 })]);

    // A retry with the same request id keeps the rest; the first ask is not kept twice.
    const retried = await post(s, { requestId: 'relabel-0073', action: 'check', targets });
    expect([retried.status, retried.body.state]).toEqual([202, 'queued']);
    expect(retried.body.checks).toEqual([expect.objectContaining({ state: 'marked' }), expect.objectContaining({ state: 'waiting' })]);
    expect(memoryTables.rows('IndexCheckAsks')).toHaveLength(2);
  });

  it('a check whose asks are all there but whose call was never recorded kept is not reported queued', async () => {
    const s = await issue(ALL);
    // Every ask is kept, then the write marking the call kept fails.
    memoryTables.beforeWrite = (t, op, e) => {
      if (t === 'IndexChangeRequests' && op === 'update' && (e as Record<string, unknown>).state === 'kept') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    const res = await post(s, { requestId: 'relabel-0074', action: 'check', targets: [MAILBOX] });
    expect(res.status).toBe(503);
    memoryTables.beforeWrite = null;
    expect(memoryTables.rows('IndexCheckAsks')).toHaveLength(1);
    expect((await look(s, changeIdFor(s.id, 'relabel-0074'))).body.state).toBe('not_queued_yet');
    expect((await post(s, { requestId: 'relabel-0074', action: 'check', targets: [MAILBOX] })).body.state).toBe('queued');
  });
});

// ── Volume ──

it('alerts once an hour when a system makes more calls than the threshold', async () => {
  process.env[VOLUME_ALERT_ENV] = '3';
  const s = await issue(ALL);
  const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
  for (let i = 0; i < 6; i++) await post(s, { requestId: `relabel-01${String(i).padStart(2, '0')}`, action: 'check', targets: [MAILBOX] });
  expect(errorsLogged(errors, VOLUME_ALERT_MARKER)).toBe(1);
});

it('alerts once for a burst of concurrent calls above the threshold, however their reads of the count interleave', async () => {
  // Every volume read is held until each call still running is holding one,
  // then all are let go together: the calls read in lockstep, each round,
  // the worst interleaving for a shared counter. A counter that drops a call
  // after losing a few races never reaches the threshold here.
  process.env[VOLUME_ALERT_ENV] = '3';
  const s = await issue(ALL);
  const BURST = 12;
  const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
  let running = BURST;
  let waiting: Array<() => void> = [];
  let rounds = 0;
  const releaseIfAllWaiting = () => {
    if (waiting.length === 0 || waiting.length < running) return;
    const go = waiting;
    waiting = [];
    rounds++;
    for (const g of go) g();
  };
  const hold = () =>
    new Promise<void>((resolve) => {
      waiting.push(resolve);
      releaseIfAllWaiting();
    });
  memoryTables.beforeGet = async (t, e) => {
    if (t === 'IndexChangeRequests' && e.partitionKey.startsWith('volume:')) await hold();
  };
  memoryTables.beforeList = async (t, filter) => {
    if (t === 'IndexChangeRequests' && filter?.includes("'volume:")) await hold();
  };
  const calls = await Promise.all(
    Array.from({ length: BURST }, (_, i) =>
      post(s, { requestId: `burst-${String(i).padStart(4, '0')}`, action: 'check', targets: [MAILBOX] }).finally(() => {
        running--;
        releaseIfAllWaiting();
      }),
    ),
  );
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  expect(calls.filter((c) => c.status !== 200 && c.status !== 202)).toEqual([]);
  expect(rounds).toBeGreaterThan(0);
  expect(errorsLogged(errors, 'call volume could not be counted')).toBe(0);
  expect(errorsLogged(errors, VOLUME_ALERT_MARKER)).toBe(1);
  // Every call was counted, none lost to a race.
  expect(memoryTables.rows('IndexChangeRequests').filter((r) => r.partitionKey.startsWith('volume:') && r.rowKey.startsWith('call_'))).toHaveLength(BURST);

  // Later calls that hour don't alert again.
  for (let i = 0; i < 3; i++) await post(s, { requestId: `burst-late-${i}`, action: 'check', targets: [MAILBOX] });
  expect(errorsLogged(errors, VOLUME_ALERT_MARKER)).toBe(1);
});

// ── Off ──

describe('with the feature off', () => {
  it('both routes answer 404, nothing is read or written, and the minute does nothing for it', async () => {
    const s = await issue(ALL);
    delete process.env[INDEX_CHANGES_ENV];
    const rowsBefore = memoryTables.rows('IndexChangeSystems').length;
    expect((await post(s, { requestId: 'leaver-0060', action: 'stop', targets: [MAILBOX] })).status).toBe(404);
    expect((await look(s, changeIdFor(s.id, 'leaver-0060'))).status).toBe(404);
    // The console's own minute still runs with grants on; nothing of the webhook's does.
    await tick();
    const tables = [...memoryTables.tables.keys()];
    for (const t of ['IndexChangeNonces', 'IndexChangeRequests', 'IndexCheckAsks', 'IndexRebuildCap']) expect(tables).not.toContain(t);
    expect(memoryTables.rows('IndexChangeSystems')).toHaveLength(rowsBefore);
    expect(index.calls).toEqual([]);
  });

  /** Every read and write of IndexCheckAsks from here on. */
  function watchAsks(): string[] {
    const seen: string[] = [];
    memoryTables.beforeGet = (t) => void (t === 'IndexCheckAsks' && seen.push('get'));
    memoryTables.beforeList = (t) => void (t === 'IndexCheckAsks' && seen.push('list'));
    memoryTables.beforeWrite = (t, op) => void (t === 'IndexCheckAsks' && seen.push(op));
    return seen;
  }

  function countingWriter(): { writer: WriterClient; calls: string[] } {
    const calls: string[] = [];
    const writer = new WriterClient(async (call) => {
      calls.push(call);
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, marked: 1 };
    });
    return { writer, calls };
  }

  it('in the sync copy, an ask already waiting is neither read nor settled, and nothing is sent', async () => {
    const s = await issue(ALL);
    await post(s, { requestId: 'relabel-0062', action: 'check', targets: [MAILBOX] });
    const before = memoryTables.rows('IndexCheckAsks');
    expect(before).toHaveLength(1);

    delete process.env[INDEX_CHANGES_ENV];
    const seen = watchAsks();
    const { writer, calls } = countingWriter();
    const queue = tableCheckAskQueue();
    for (let i = 0; i < 3; i++) expect(await sendCheckAsks({ ...queue, liveGrant: async () => true }, writer, () => false)).toBe(0);
    expect(await queue.waiting()).toEqual([]);
    expect(seen).toEqual([]);
    expect(calls).toEqual([]);
    expect(memoryTables.rows('IndexCheckAsks')).toEqual(before);

    // Turned back on, the same ask goes.
    process.env[INDEX_CHANGES_ENV] = 'true';
    expect(await sendCheckAsks({ ...queue, liveGrant: async () => true }, writer, () => false)).toBe(1);
    expect(calls).toEqual(['check_now']);
  });

  it('in the sync copy, switching it off part way through a batch sends nothing more', async () => {
    const s = await issue(ALL);
    await post(s, { requestId: 'relabel-0063', action: 'check', targets: [MAILBOX, { kind: 'site', site: SITE }] });
    expect(memoryTables.rows('IndexCheckAsks')).toHaveLength(2);
    const calls: string[] = [];
    const writer = new WriterClient(async (call) => {
      calls.push(call);
      delete process.env[INDEX_CHANGES_ENV];
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, marked: 1 };
    });
    expect(await sendCheckAsks({ ...tableCheckAskQueue(), liveGrant: async () => true }, writer, () => false)).toBe(1);
    expect(calls).toEqual(['check_now']);
    process.env[INDEX_CHANGES_ENV] = 'true';
    expect(await waitingCheckAsks(TENANT, 10)).toHaveLength(1);
  });

  it('the sync loop\'s own queue reads the setting on every step', () => {
    const settings = { writer: { url: new URL('https://10.0.0.4'), audience: 'api://index-writer', identityClientId: '00000000-0000-0000-0000-000000000001' }, workers: 1 };
    const queue = productionDeps(settings).checkAsks;
    expect(queue?.enabled()).toBe(true);
    delete process.env[INDEX_CHANGES_ENV];
    expect(queue?.enabled()).toBe(false);
    process.env[INDEX_CHANGES_ENV] = 'true';
    delete process.env[INDEX_GRANTS_ENV];
    expect(queue?.enabled()).toBe(false);
  });

  it('is off while index grants are off, whatever its own setting', async () => {
    const s = await issue(ALL);
    delete process.env[INDEX_GRANTS_ENV];
    expect((await post(s, { requestId: 'leaver-0061', action: 'stop', targets: [MAILBOX] })).status).toBe(404);
  });
});
