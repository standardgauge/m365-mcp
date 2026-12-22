/**
 * The search index console (services/indexConsole, docs/index-console.md):
 * opting in and out, clearing, and what the console shows.
 *
 * What these tests hold:
 *  - an opt-in carries the record number read when its screen was shown, and
 *    one that loses to a stop is refused for good: no grant, never sent
 *    again, by the person or by anything here, and a new screen reads the
 *    number again;
 *  - while a clear covering the target waits for the index, no opt-in for it
 *    is sent and search leaves the target out;
 *  - a clear whose control record entry can't be written shows as not cleared
 *    yet, is sent again every minute with the same request id, alerts the
 *    operator once after five tries, and counts only once the index records
 *    it; only a zero count makes it done;
 *  - a stop ends the grant here before anything is sent, and is confirmed once
 *    the index records it;
 *  - an administrator picks only allow-listed sites, and only after
 *    acknowledging that everything in the site is indexed;
 *  - suspending the sync copy refuses every grant and keeps them;
 *  - with the feature off, every console route answers 404 and nothing is
 *    written.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';
import type { HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

const reminders: Array<{ what: string; lifetime: string }> = [];
jest.mock('../services/indexConsole/reminders.js', () => {
  const actual = jest.requireActual<typeof import('../services/indexConsole/reminders.js')>('../services/indexConsole/reminders.js');
  return {
    ...actual,
    createIndexExpiryReminder: async (_s: unknown, input: { what: string; lifetime: string }) => {
      reminders.push({ what: input.what, lifetime: input.lifetime });
      return actual.grantReminderLeadDays(input.lifetime as never) === null ? null : 'evt-1';
    },
  };
});

const handlers = new Map<string, (req: HttpRequest, ctx: InvocationContext) => Promise<HttpResponseInit>>();
jest.mock('@azure/functions', () => ({
  app: { http: (name: string, opts: { handler: (req: HttpRequest, ctx: InvocationContext) => Promise<HttpResponseInit> }) => handlers.set(name, opts.handler) },
}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { memoryTables } from './fixtures/memoryTables';
import {
  GRANT_CLIENT_ID_ENV,
  GRANT_CLIENT_SECRET_ENV,
  GRANT_KEY_ENV,
  GRANT_REDIRECT_URI_ENV,
  GrantRefused,
  INDEX_GRANTS_ENV,
  MAIL_WINDOW_DAYS_ENV,
} from '../services/indexGrants/config.js';
import { setGrantTokenFetchForTests } from '../services/indexGrants/grantRegistration.js';
import { describeGrant, resetGrantStoreForTests } from '../services/indexGrants/grantStore.js';
import { readControl, readStops, readSuspend, resetStopRecordForTests } from '../services/indexGrants/stopRecord.js';
import { resetUsageForTests } from '../services/indexGrants/usage.js';
import { openGrantForSync, setGrantGraphFactoryForTests } from '../services/indexGrants/grantUse.js';
import {
  covers,
  readClearStatus,
  readOptInAnswer,
  readStatus,
  setIndexConsoleCallsForTests,
  type CallOutcome,
  type ClearStatus,
  type IndexConsoleCalls,
  type IndexStatus,
  type IndexTarget,
  type OptInTarget,
  type PartitionStatus,
} from '../services/indexConsole/indexCalls.js';
import { resetChosenSitesForTests, listChosenSites } from '../services/indexConsole/chosenSites.js';
import { resetOptInScreensForTests, agreeToOptIn, showOptInScreen } from '../services/indexConsole/optIn.js';
import { ALERT_MARKER, ORPHAN_HOLD_MS, REFRESH_PER_LIST, isHeld, resetRequestsForTests, retryWaiting, RETRY_INTERVAL_MS, clearView, clearViews, listRequests, requestClear } from '../services/indexConsole/requests.js';
import { OFF_ALERT_MARKER, stopIndexConsoleForTests, tick } from '../services/indexConsole/retryLoop.js';
import { consoleEnrolment } from '../services/indexConsole/enrolment.js';
import { grantReminderLeadDays } from '../services/indexConsole/reminders.js';
import {
  adminAgreeSite,
  adminClear,
  adminShowSiteScreen,
  adminSuspend,
  adminView,
  personAgree,
  personClear,
  personShowScreen,
  personStartConsent,
  personView,
} from '../services/indexConsole/consoleService.js';
import { setAllowedSites } from '../services/serviceSettings.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import { SYNC_READ_TABLES, SYNC_READ_WRITE_TABLES } from '../services/syncTables.js';
import type { UserSession } from '../services/tokenCache.js';

const TENANT = 'tenant-a';
const OWNER = '11111111-1111-1111-1111-111111111111';
const ADMIN = '33333333-3333-3333-3333-333333333333';
const SITE = 'fabrikam.sharepoint.com,aaaa,bbbb';
const MAILBOX: OptInTarget = { kind: 'mailbox', owner: OWNER };
const T0 = Date.parse('2026-12-01T00:00:00Z');

function session(userId: string, email: string): UserSession {
  return { userId, email, tenantId: TENANT, displayName: email, homeAccountId: '', accessToken: 'at', expiresAt: Date.now() + 3_600_000, sessionToken: 's', sessionCreatedAt: Date.now() } as unknown as UserSession;
}
const PERSON = session(OWNER, 'olga@fabrikam.com');
const ADMIN_SESSION = session(ADMIN, 'admin@fabrikam.com');

// ── A fake index ──

interface Entry { n: number; kind: 'opt_in' | 'renewal' | 'site_added' | 'stop' | 'rebuild'; target: IndexTarget }

class FakeIndex implements IndexConsoleCalls {
  entries: Entry[] = [];
  calls: string[] = [];
  answered = new Map<string, CallOutcome<unknown>>();
  clears = new Map<string, ClearStatus>();
  /** Every call answers try_again / unavailable, as when the index can't be reached. */
  down = false;
  /** status reports SITE with its index still loading. */
  loadingSite = false;
  /** The index answers stop and clear, and can't write the control record entry. */
  unwritable = false;
  /** clear_status answers about another clear and request, as a stale or crossed answer would. */
  crossed = false;

  get newest(): number {
    return this.entries.length ? this.entries[this.entries.length - 1].n : 0;
  }

  private add(kind: Entry['kind'], target: IndexTarget): number {
    const n = this.newest + 1;
    this.entries.push({ n, kind, target });
    return n;
  }

  /** The index's own stop, as for a partition 14 days without a sync. */
  indexStop(target: IndexTarget): number {
    return this.add('stop', target);
  }

  async status(): Promise<CallOutcome<IndexStatus>> {
    this.calls.push('status');
    if (this.down) return { ok: false, kind: 'try_again', code: 'unavailable' };
    const sites: PartitionStatus[] = this.loadingSite ? [{ partition: { kind: 'site', site: SITE }, lastSuccess: '2026-12-01T09:00:00Z', lastError: null, indexLoading: true }] : [];
    return { ok: true, value: { partitions: [{ partition: MAILBOX, lastSuccess: '2026-12-01T09:00:00Z', lastError: null, coverage: 87, firstPass: 'finished' }, ...sites], newestRecord: this.newest } };
  }

  async optIn(input: { requestId: string; kind: Entry['kind']; target: OptInTarget; seenRecord: number }): Promise<CallOutcome<{ record: number }>> {
    this.calls.push(`opt_in:${input.requestId}:${input.seenRecord}`);
    if (this.down) return { ok: false, kind: 'try_again', code: 'unavailable' };
    const first = this.answered.get(input.requestId);
    if (first) return first as CallOutcome<{ record: number }>;
    const stoppedSince = this.entries.some((e) => e.kind === 'stop' && e.n > input.seenRecord && covers(e.target, input.target));
    const outcome: CallOutcome<{ record: number }> = stoppedSince
      ? { ok: false, kind: 'refused', code: 'stopped_since_seen' }
      : { ok: true, value: { record: this.add(input.kind, input.target) } };
    this.answered.set(input.requestId, outcome);
    return outcome;
  }

  private async clearCall(kind: 'stop' | 'rebuild', input: { requestId: string; target: IndexTarget }): Promise<CallOutcome<ClearStatus>> {
    this.calls.push(`${kind}:${input.requestId}`);
    if (this.down) return { ok: false, kind: 'try_again', code: 'unavailable' };
    const first = this.answered.get(input.requestId);
    if (first) return first as CallOutcome<ClearStatus>;
    const clearId = `c-${input.requestId}`;
    if (this.unwritable) {
      // Hidden and empty, but not recorded: no number, and nothing remembered, so a retry tries to write again.
      return { ok: true, value: { clearId, requestId: input.requestId, kind, target: input.target, state: 'unfinished', record: null, countBefore: 12, countAfter: null, backupExpiresAt: '2026-12-11T00:00:00Z' } };
    }
    const status: ClearStatus = { clearId, requestId: input.requestId, kind, target: input.target, state: 'in_progress', record: this.add(kind, input.target), countBefore: 12, countAfter: null, backupExpiresAt: '2026-12-11T00:00:00Z' };
    this.clears.set(clearId, status);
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
    this.calls.push(`clear_status:${input.clearId}`);
    const c = this.clears.get(input.clearId);
    if (!c) return { ok: false, kind: 'refused', code: 'not_found' };
    // Run through the real reader, bound to what was asked, as the client does.
    const answer = { contract: INDEX_PROTOCOL_VERSION, ok: true, ...c, state: 'done', countAfter: 0, ...(this.crossed ? { clearId: 'c-other', requestId: 'clr_someoneelse' } : {}) };
    return readClearStatus(answer, input);
  }

  sent(prefix: string): string[] {
    return this.calls.filter((c) => c.startsWith(prefix));
  }
}

let index: FakeIndex;

// ── A fake Entra token endpoint, for the consent ──

function installEntra(oid = OWNER): void {
  setGrantTokenFetchForTests(async (_url, body) => {
    if (body.get('grant_type') === 'authorization_code') {
      const idToken = `x.${Buffer.from(JSON.stringify({ oid, tid: TENANT })).toString('base64url')}.y`;
      return { status: 200, json: { access_token: 'at', refresh_token: `rt-${randomBytes(4).toString('hex')}`, id_token: idToken, scope: 'https://graph.microsoft.com/Mail.Read openid offline_access' } };
    }
    return { status: 400, json: { error: 'invalid_grant' } };
  });
}

function resetAll(): void {
  memoryTables.clear();
  memoryTables.beforeWrite = null;
  resetGrantStoreForTests();
  resetStopRecordForTests();
  resetUsageForTests();
  resetChosenSitesForTests();
  resetOptInScreensForTests();
  resetRequestsForTests();
  stopIndexConsoleForTests();
  reminders.length = 0;
}

beforeEach(() => {
  resetAll();
  delete process.env.MCP_RUN_MODE;
  process.env[INDEX_GRANTS_ENV] = 'true';
  process.env[GRANT_KEY_ENV] = randomBytes(32).toString('hex');
  process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
  process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
  process.env.AZURE_CLIENT_ID = 'main-registration';
  process.env[GRANT_CLIENT_ID_ENV] = 'grant-registration';
  process.env[GRANT_CLIENT_SECRET_ENV] = 'grant-secret';
  process.env[GRANT_REDIRECT_URI_ENV] = 'https://mcp.example.com/api/index/consent/callback';
  process.env[MAIL_WINDOW_DAYS_ENV] = '365';
  index = new FakeIndex();
  setIndexConsoleCallsForTests(index);
  installEntra();
});

afterAll(() => {
  setIndexConsoleCallsForTests();
  setGrantTokenFetchForTests();
  setGrantGraphFactoryForTests();
});

/** Run `fn` as the sync copy: sync mode, no session store keys. */
async function asSyncCopy<T>(fn: () => Promise<T>): Promise<T> {
  const hmac = process.env.MCP_SESSION_HMAC_KEY;
  const dek = process.env.MCP_DATA_ENCRYPTION_KEY;
  process.env.MCP_RUN_MODE = 'sync';
  delete process.env.MCP_SESSION_HMAC_KEY;
  delete process.env.MCP_DATA_ENCRYPTION_KEY;
  try {
    return await fn();
  } finally {
    delete process.env.MCP_RUN_MODE;
    process.env.MCP_SESSION_HMAC_KEY = hmac;
    process.env.MCP_DATA_ENCRYPTION_KEY = dek;
  }
}

/** Entra that also redeems refresh tokens, and a Graph that counts every request, for opening a grant. */
function installSyncGraph(): string[] {
  const graphCalls: string[] = [];
  setGrantTokenFetchForTests(async (_url, body) => {
    if (body.get('grant_type') === 'authorization_code') {
      const idToken = `x.${Buffer.from(JSON.stringify({ oid: OWNER, tid: TENANT })).toString('base64url')}.y`;
      return { status: 200, json: { access_token: 'at', refresh_token: `rt-${randomBytes(4).toString('hex')}`, id_token: idToken, scope: 'https://graph.microsoft.com/Mail.Read openid offline_access' } };
    }
    return { status: 200, json: { access_token: 'at2', refresh_token: `rt-${randomBytes(4).toString('hex')}`, scope: 'https://graph.microsoft.com/Mail.Read offline_access' } };
  });
  setGrantGraphFactoryForTests(() => ({
    api(path: string) {
      const chain: Record<string, unknown> = {
        select: () => chain,
        header: () => chain,
        top: () => chain,
        get: () => {
          graphCalls.push(path);
          return Promise.resolve({ id: `id-${path}`, value: [], '@odata.deltaLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox1/messages/delta?$deltatoken=1' });
        },
      };
      return chain;
    },
  }) as never);
  return graphCalls;
}

/** Show a screen, start consent with `lifetime`, and come back with a code. */
async function optInAsPerson(lifetime = '90d'): Promise<{ screenId: string; result: Awaited<ReturnType<typeof personAgree>> }> {
  const { screenId } = await personShowScreen(PERSON, 'opt_in');
  const started = await personStartConsent(PERSON, screenId, lifetime);
  if ('held' in started) return { screenId, result: { outcome: 'held' } };
  return { screenId, result: await personAgree(PERSON, screenId, 'the-code') };
}

async function refusal(p: Promise<unknown>): Promise<string> {
  try {
    await p;
  } catch (err) {
    if (err instanceof GrantRefused) return err.reason;
    throw err;
  }
  return 'resolved';
}

// ── Opting in ──

describe('an opt-in', () => {
  it('carries the number read when the screen was shown, and the grant carries the number the index gave it', async () => {
    index.indexStop({ kind: 'site', site: 'other' });
    index.indexStop({ kind: 'site', site: 'other' });
    const { result } = await optInAsPerson();
    expect(result).toEqual({ outcome: 'accepted', record: 3, reminder: 'set' });
    expect(index.sent('opt_in')[0]).toMatch(/:2$/);
    expect((await describeGrant(TENANT, OWNER))?.optInNumber).toBe(3);
    expect(reminders).toEqual([{ what: 'mailbox', lifetime: '90d' }]);
  });

  it('that loses to a stop is refused for good: no grant, never sent again, and a new screen reads the number again', async () => {
    const { screenId } = await personShowScreen(PERSON, 'opt_in');
    await personStartConsent(PERSON, screenId, '90d');
    // A stop covering the person lands after the screen read its number: the index's own 14-day stop.
    index.indexStop(MAILBOX);
    const lost = await personAgree(PERSON, screenId, 'the-code');
    expect(lost).toEqual({ outcome: 'refused', code: 'stopped_since_seen' });
    expect(await describeGrant(TENANT, OWNER)).toBeNull();
    expect(index.sent('opt_in')).toHaveLength(1);

    // Agreeing on the same screen again sends nothing; nor does the retry loop.
    expect(await personAgree(PERSON, screenId, 'another-code')).toEqual({ outcome: 'refused', code: 'stopped_since_seen' });
    await retryWaiting(TENANT, T0 + 10 * RETRY_INTERVAL_MS);
    expect(index.sent('opt_in')).toHaveLength(1);

    // Shown again, the screen reads the newer number, and agreeing is a new request.
    const again = await optInAsPerson();
    expect(again.result).toEqual(expect.objectContaining({ outcome: 'accepted', record: 2 }));
    const [first, second] = index.sent('opt_in');
    expect(first.split(':')[1]).not.toBe(second.split(':')[1]);
    expect(second).toMatch(/:1$/);
    expect((await describeGrant(TENANT, OWNER))?.optInNumber).toBe(2);
  });

  it('that loses to a stop the person asked for themselves while the index was down is held, not sent', async () => {
    index.down = true;
    const cleared = await personClear(PERSON, 'stop');
    expect(cleared.state).toBe('not_cleared_yet');

    index.down = false;
    const { screenId } = await personShowScreen(PERSON, 'opt_in');
    expect(await personStartConsent(PERSON, screenId, '90d')).toEqual({ held: true });
    // Even with a consent in hand, nothing is sent while the stop waits.
    expect(await agreeToOptIn({ tenantId: TENANT, screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined })).toEqual({ outcome: 'held' });
    expect(index.sent('opt_in')).toHaveLength(0);

    // The stop reaches the index; the screen shown before it read an older number, so its opt-in loses.
    await retryWaiting(TENANT, Date.now() + RETRY_INTERVAL_MS);
    expect(await isHeld(TENANT, MAILBOX)).toBe(false);
    expect(await agreeToOptIn({ tenantId: TENANT, screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined })).toEqual({ outcome: 'refused', code: 'stopped_since_seen' });
    const fresh = await optInAsPerson();
    expect(fresh.result.outcome).toBe('accepted');
  });

  it('answered try_again is sent again only when the person agrees again, with the same request id and number', async () => {
    const { screenId } = await personShowScreen(PERSON, 'opt_in');
    index.down = true;
    expect(await agreeToOptIn({ tenantId: TENANT, screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined })).toEqual({ outcome: 'try_again', code: 'unavailable' });
    await retryWaiting(TENANT, Date.now() + 10 * RETRY_INTERVAL_MS);
    expect(index.sent('opt_in')).toHaveLength(1);
    index.down = false;
    expect((await agreeToOptIn({ tenantId: TENANT, screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined })).outcome).toBe('accepted');
    const [a, b] = index.sent('opt_in');
    expect(a).toBe(b);
  });

  it('can be agreed to only by the person it was shown to, and not after it expires', async () => {
    const screen = await showOptInScreen({ tenantId: TENANT, viewer: { kind: 'person', person: OWNER }, viewerId: OWNER, kind: 'opt_in', target: MAILBOX, requestedBy: { kind: 'person', id: OWNER }, now: T0 });
    expect(await agreeToOptIn({ tenantId: TENANT, screenId: screen.screenId, viewerId: ADMIN, lifetime: '90d', record: async () => undefined, now: T0 })).toEqual({ outcome: 'refused', code: 'no_screen' });
    expect(await agreeToOptIn({ tenantId: TENANT, screenId: screen.screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined, now: T0 + 31 * 60_000 })).toEqual({ outcome: 'refused', code: 'screen_expired' });
    expect(index.sent('opt_in')).toHaveLength(0);
  });

  it('has no screen while the index can\'t say what it has recorded', async () => {
    index.down = true;
    expect(await refusal(personShowScreen(PERSON, 'opt_in'))).toBe('try-again');
    expect(memoryTables.rows('IndexOptInScreens')).toHaveLength(0);
  });

  it('refuses a consent given by someone else', async () => {
    installEntra(ADMIN);
    const { screenId } = await personShowScreen(PERSON, 'opt_in');
    await personStartConsent(PERSON, screenId, '90d');
    expect(await refusal(personAgree(PERSON, screenId, 'the-code'))).toBe('identity-mismatch');
    expect(index.sent('opt_in')).toHaveLength(0);
  });
});

// ── Clearing ──

describe('a clear whose control record entry can\'t be written', () => {
  it('is not cleared yet, holds the target, retries every minute, alerts once after five, and counts once recorded', async () => {
    await optInAsPerson();
    expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(true);
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      index.unwritable = true;
      const view = await personClear(PERSON, 'rebuild');
      // The minute counts from the request's own try, not from a clock read before it.
      const now = Date.parse((await listRequests(TENANT))[0].lastTryAt ?? '');
      expect(view).toEqual(expect.objectContaining({ state: 'not_cleared_yet', tries: 1, lastCode: 'record_unwritten', countBefore: 12 }));

      // The target isn't used: search leaves it out, and no opt-in for it is sent.
      expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(false);
      expect(await isHeld(TENANT, MAILBOX)).toBe(true);
      const { screenId } = await personShowScreen(PERSON, 'renewal');
      expect(await personStartConsent(PERSON, screenId, '30d')).toEqual({ held: true });

      // Not sent again inside the minute.
      await retryWaiting(TENANT, now + RETRY_INTERVAL_MS - 1_000);
      expect(index.sent('rebuild')).toHaveLength(1);

      // Every minute after, with the same request id.
      for (let i = 1; i <= 5; i++) await retryWaiting(TENANT, now + i * RETRY_INTERVAL_MS);
      const sent = index.sent('rebuild');
      expect(sent).toHaveLength(6);
      expect(new Set(sent).size).toBe(1);

      // One alert, after the fifth try, naming the request.
      const alerts = errors.mock.calls.filter((c) => String(c[0]).includes(ALERT_MARKER));
      expect(alerts).toHaveLength(1);
      expect(String(alerts[0][0])).toContain(view.requestId);
      expect(String(alerts[0][0])).toContain('after 5 tries');
      expect((await clearView(TENANT, view.requestId))?.state).toBe('not_cleared_yet');

      // The index can write again: the next try is recorded, and only then is the clear under way.
      index.unwritable = false;
      await retryWaiting(TENANT, now + 6 * RETRY_INTERVAL_MS);
      expect(await isHeld(TENANT, MAILBOX)).toBe(false);
      const done = await clearView(TENANT, view.requestId);
      expect(done).toEqual(expect.objectContaining({ state: 'done', countBefore: 12, countAfter: 0, backupExpiresAt: '2026-12-11T00:00:00Z' }));
      expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(true);
    } finally {
      errors.mockRestore();
    }
  });

  it('is not cleared yet while the index can\'t be reached, and nothing is shown as more than waiting', async () => {
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true);
    expect(await consoleEnrolment.enrolledSites(TENANT)).toEqual([SITE]);

    index.down = true;
    const view = await adminClear(ADMIN_SESSION, { kind: 'site', site: SITE }, 'rebuild');
    expect(view.state).toBe('not_cleared_yet');
    expect(view.lastCode).toBe('unavailable');
    expect(await consoleEnrolment.enrolledSites(TENANT)).toEqual([]);
    expect((await adminView(ADMIN_SESSION)).clears.map((c) => c.state)).toEqual(['not_cleared_yet']);
  });

  it('that can\'t even be kept here is refused, and nothing is sent', async () => {
    memoryTables.beforeWrite = (table) => {
      if (table === 'IndexRequests') throw new Error('storage down');
    };
    expect(await refusal(personClear(PERSON, 'rebuild'))).toBe('record-unavailable');
    expect(index.sent('rebuild')).toHaveLength(0);
  });

  it('survives a restart of this server: the request is in storage, and the next round sends it', async () => {
    index.down = true;
    const view = await personClear(PERSON, 'rebuild');
    // A restart forgets everything in memory.
    resetRequestsForTests();
    index.down = false;
    expect(await retryWaiting(TENANT, Date.now() + RETRY_INTERVAL_MS)).toBe(1);
    expect((await clearView(TENANT, view.requestId))?.state).toBe('done');
  });
});

describe('a stop', () => {
  it('ends the grant here before it is sent, and is confirmed once the index records it', async () => {
    await optInAsPerson();
    index.down = true;
    await personClear(PERSON, 'stop');
    expect(await describeGrant(TENANT, OWNER)).toBeNull();
    const stops = await readStops(TENANT, OWNER);
    expect(stops).toEqual([expect.objectContaining({ kind: 'stop', reason: 'opted-out', confirmed: false })]);

    index.down = false;
    await retryWaiting(TENANT, Date.now() + RETRY_INTERVAL_MS);
    expect((await readStops(TENANT, OWNER))[0].confirmed).toBe(true);
  });

  it('for the whole firm ends every grant and every site, and holds every opt-in while it waits', async () => {
    await optInAsPerson();
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    await adminAgreeSite(ADMIN_SESSION, screenId, '30d', true);
    index.down = true;
    const view = await adminClear(ADMIN_SESSION, { kind: 'firm' }, 'stop');
    expect(view.state).toBe('not_cleared_yet');
    expect(await describeGrant(TENANT, OWNER)).toBeNull();
    expect(await listChosenSites(TENANT)).toEqual([]);
    expect(await isHeld(TENANT, { kind: 'site', site: 'anything' })).toBe(true);
    expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(false);
  });
});

// ── The administrator ──

describe('an administrator', () => {
  beforeEach(async () => {
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
  });

  it('picks only a site on the allow-list, and only after acknowledging that everything in it is indexed', async () => {
    expect(await refusal(adminShowSiteScreen(ADMIN_SESSION, 'not-allowed', 'site_added'))).toBe('not-found');
    const screen = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    expect(screen.notice).toMatch(/Everything in the site will be indexed/);
    expect(screen.menu.defaultLifetime).toBe('90d');
    expect(await adminAgreeSite(ADMIN_SESSION, screen.screenId, '90d', false)).toEqual({ outcome: 'refused', code: 'notice_not_acknowledged' });
    expect(index.sent('opt_in')).toHaveLength(0);
    expect(await adminAgreeSite(ADMIN_SESSION, screen.screenId, '180d', true)).toEqual(expect.objectContaining({ outcome: 'accepted', reminder: 'set' }));
    const [site] = await listChosenSites(TENANT);
    expect(site).toEqual(expect.objectContaining({ siteId: SITE, name: 'Deals', lifetime: '180d', optInNumber: 1 }));
    expect(reminders).toEqual([{ what: 'site', lifetime: '180d' }]);
  });

  it('sees every site in full and each mailbox by age and error only', async () => {
    await optInAsPerson();
    const view = await adminView(ADMIN_SESSION);
    expect(view.mailboxes).toEqual([expect.objectContaining({ owner: OWNER, email: 'olga@fabrikam.com', lastSuccess: '2026-12-01T09:00:00Z', lastError: null })]);
    expect(Object.keys(view.mailboxes[0])).not.toContain('coverage');
    expect(view.pickable).toEqual([{ id: SITE, name: 'Deals' }]);
  });

  it('marks a chosen site whose index is still loading, and no other', async () => {
    const screen = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    await adminAgreeSite(ADMIN_SESSION, screen.screenId, '90d', true);
    expect((await adminView(ADMIN_SESSION)).sites).toEqual([expect.objectContaining({ siteId: SITE, indexLoading: false })]);
    index.loadingSite = true;
    expect((await adminView(ADMIN_SESSION)).sites).toEqual([expect.objectContaining({ siteId: SITE, lastSuccess: '2026-12-01T09:00:00Z', indexLoading: true })]);
  });

  it('can suspend the sync copy, which refuses every grant and keeps them', async () => {
    await optInAsPerson();
    await adminSuspend(ADMIN_SESSION, true);
    expect((await readSuspend(TENANT)).suspended).toBe(true);
    process.env.MCP_RUN_MODE = 'sync';
    delete process.env.MCP_SESSION_HMAC_KEY;
    delete process.env.MCP_DATA_ENCRYPTION_KEY;
    expect(await refusal(openGrantForSync({ ownerId: OWNER, optInNumber: 1 }))).toBe('suspended');
    delete process.env.MCP_RUN_MODE;
    expect(await describeGrant(TENANT, OWNER)).not.toBeNull();
    process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
    process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
    await adminSuspend(ADMIN_SESSION, false);
    expect((await readSuspend(TENANT)).suspended).toBe(false);
  });

  it('resumes a suspend made in the same millisecond, every time', async () => {
    const now = jest.spyOn(Date, 'now').mockReturnValue(T0);
    try {
      for (let i = 0; i < 20; i++) {
        await adminSuspend(ADMIN_SESSION, true);
        expect((await readSuspend(TENANT)).suspended).toBe(true);
        await adminSuspend(ADMIN_SESSION, false);
        expect((await readSuspend(TENANT)).suspended).toBe(false);
      }
    } finally {
      now.mockRestore();
    }
  });
});

// ── What a person sees ──

describe('a person\'s page', () => {
  it('shows age, coverage, first pass and errors for their mailbox, the length they picked, the reminder and today\'s reads', async () => {
    await optInAsPerson('30d');
    const view = await personView(PERSON);
    expect(view.mailbox).toEqual({ partition: MAILBOX, lastSuccess: '2026-12-01T09:00:00Z', lastError: null, coverage: 87, firstPass: 'finished' });
    expect(view.grant?.lifetime).toBe('30d');
    const expires = Date.parse(view.grant?.expiresAt ?? '');
    expect(Date.parse(view.grant?.reminderAt ?? '')).toBe(expires - 7 * 24 * 60 * 60 * 1000);
    expect(view.readsToday).toBe(0);
    expect(view.menu.defaultLifetime).toBe('90d');
  });

  it('says the index is unavailable rather than showing stale figures', async () => {
    index.down = true;
    const view = await personView(PERSON);
    expect(view.indexAvailable).toBe(false);
    expect(view.mailbox).toBeNull();
  });
});

describe('the reminder', () => {
  it('goes out 14 days ahead for 90 days or more, 7 for 30, 3 for 14, and never for always', () => {
    expect(grantReminderLeadDays('14d')).toBe(3);
    expect(grantReminderLeadDays('30d')).toBe(7);
    expect(grantReminderLeadDays('90d')).toBe(14);
    expect(grantReminderLeadDays('180d')).toBe(14);
    expect(grantReminderLeadDays('365d')).toBe(14);
    expect(grantReminderLeadDays('always')).toBeNull();
  });
});

// ── The wire ──

describe('the console\'s answers from the index', () => {
  const clear = { contract: INDEX_PROTOCOL_VERSION, ok: true, clearId: 'c1', requestId: 'clr_abcdefgh', kind: 'stop', target: { kind: 'firm' }, state: 'in_progress', record: 4, countBefore: 3, countAfter: null, backupExpiresAt: '2026-12-11T00:00:00Z' };

  it('reads a well-formed clear, and treats one for another request or another clear as unavailable', () => {
    expect(readClearStatus(clear, { requestId: 'clr_abcdefgh' }).ok).toBe(true);
    expect(readClearStatus(clear, { requestId: 'clr_otherxxx' })).toEqual({ ok: false, kind: 'try_again', code: 'unavailable' });
    expect(readClearStatus(clear, { requestId: 'clr_abcdefgh', clearId: 'c1' }).ok).toBe(true);
    expect(readClearStatus(clear, { requestId: 'clr_abcdefgh', clearId: 'c2' })).toEqual({ ok: false, kind: 'try_again', code: 'unavailable' });
    expect(readClearStatus(clear, { requestId: 'clr_otherxxx', clearId: 'c1' })).toEqual({ ok: false, kind: 'try_again', code: 'unavailable' });
    expect(readClearStatus({ ...clear, contract: '4.0.0' }, { requestId: 'clr_abcdefgh' })).toEqual({ ok: false, kind: 'try_again', code: 'unavailable' });
    expect(readClearStatus({ ...clear, record: 0 }, { requestId: 'clr_abcdefgh' }).ok).toBe(false);
  });

  it('reads a refusal with its kind', () => {
    expect(readOptInAnswer({ contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'stopped_since_seen', kind: 'refused' } }, 'oin_abcdefgh')).toEqual({ ok: false, kind: 'refused', code: 'stopped_since_seen' });
    expect(readOptInAnswer({ contract: INDEX_PROTOCOL_VERSION, ok: true, requestId: 'oin_other', record: 3 }, 'oin_abcdefgh').ok).toBe(false);
  });

  it('reads status, newestRecord included, and refuses one without it', () => {
    const status = { contract: INDEX_PROTOCOL_VERSION, ok: true, partitions: [{ partition: { kind: 'site', site: SITE }, lastSuccess: null, lastError: 'source_list_over_limit', coverage: 40, firstPass: 'running' }], newestRecord: 9 };
    expect(readStatus(status)).toEqual({ ok: true, value: { partitions: [{ partition: { kind: 'site', site: SITE }, lastSuccess: null, lastError: 'source_list_over_limit', coverage: 40, firstPass: 'running' }], newestRecord: 9 } });
    const { newestRecord: _n, ...without } = status;
    expect(readStatus(without).ok).toBe(false);
  });

  it('reads indexLoading on a site, and refuses it on a mailbox or as false', () => {
    const site = { partition: { kind: 'site', site: SITE }, lastSuccess: null, lastError: null, indexLoading: true };
    const read = readStatus({ contract: INDEX_PROTOCOL_VERSION, ok: true, partitions: [site], newestRecord: 9 });
    expect(read).toEqual({ ok: true, value: { partitions: [site], newestRecord: 9 } });
    expect(readStatus({ contract: INDEX_PROTOCOL_VERSION, ok: true, partitions: [{ ...site, indexLoading: false }], newestRecord: 9 }).ok).toBe(false);
    expect(readStatus({ contract: INDEX_PROTOCOL_VERSION, ok: true, partitions: [{ partition: MAILBOX, lastSuccess: null, lastError: null, indexLoading: true }], newestRecord: 9 }).ok).toBe(false);
  });
});

// ── Failure windows: held sync reads, partial writes, a stale allow-list, clear progress, crossed answers, turning off ──

describe('a rebuild waiting for the index', () => {
  it('holds the sync copy: an open is refused, an open session reads nothing more, the grant is kept, and the hold goes once recorded', async () => {
    await optInAsPerson();
    const graphCalls = installSyncGraph();
    const optInNumber = (await describeGrant(TENANT, OWNER))!.optInNumber;
    // The sync copy creates no table: the templates make them before it starts.
    memoryTables.createTables([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);
    const session = await asSyncCopy(() => openGrantForSync({ ownerId: OWNER, optInNumber }));
    const readsBefore = graphCalls.length;

    index.down = true;
    const view = await personClear(PERSON, 'rebuild');
    expect(view.state).toBe('not_cleared_yet');
    expect((await readControl(TENANT)).holds).toEqual([expect.objectContaining({ requestId: view.requestId, target: MAILBOX })]);

    // The session opened before the clear reads nothing more, and no new one opens.
    expect(await asSyncCopy(() => refusal(session.readChanges({ folderId: 'inbox1' })))).toBe('held');
    expect(await asSyncCopy(() => refusal(openGrantForSync({ ownerId: OWNER, optInNumber })))).toBe('held');
    expect(graphCalls.length).toBe(readsBefore);
    expect(await describeGrant(TENANT, OWNER)).not.toBeNull();

    // A firm-wide rebuild holds every mailbox too.
    index.down = false;
    await retryWaiting(TENANT, Date.now() + RETRY_INTERVAL_MS);
    expect((await readControl(TENANT)).holds).toEqual([]);
    index.down = true;
    await adminClear(ADMIN_SESSION, { kind: 'firm' }, 'rebuild');
    expect(await asSyncCopy(() => refusal(openGrantForSync({ ownerId: OWNER, optInNumber })))).toBe('held');
    expect(graphCalls.length).toBe(readsBefore);
  });
});

describe('a clear and stop', () => {
  it('whose request can\'t be kept ends nothing, sends nothing, and lets go of its hold once its id can be voided', async () => {
    await optInAsPerson();
    memoryTables.beforeWrite = (table) => {
      if (table === 'IndexRequests') throw new Error('storage down');
    };
    expect(await refusal(personClear(PERSON, 'stop'))).toBe('record-unavailable');
    memoryTables.beforeWrite = null;
    expect(await describeGrant(TENANT, OWNER)).not.toBeNull();
    expect(await readStops(TENANT, OWNER)).toEqual([]);
    // The id couldn't be voided either, so its hold stays until the retry loop can void it.
    const [held] = (await readControl(TENANT)).holds;
    expect(held).toBeDefined();
    await retryWaiting(TENANT, Date.now() + ORPHAN_HOLD_MS);
    expect((await readControl(TENANT)).holds).toEqual([]);
    expect(memoryTables.rows('IndexRequests').map((r) => [r.rowKey, r.state])).toEqual([[held.requestId, 'void']]);
    expect(index.sent('stop')).toHaveLength(0);
  });

  it('whose grant can\'t be ended at first is kept, held and not sent, and the next try finishes the stop and sends it', async () => {
    await optInAsPerson();
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      // The person's stop row can't be written; the hold and the request can.
      memoryTables.beforeWrite = (table, _op, entity) => {
        if (table === 'IndexGrantStops' && entity.partitionKey.startsWith('mail:')) throw new Error('storage down');
      };
      const view = await personClear(PERSON, 'stop');
      const now = Date.parse((await listRequests(TENANT))[0].lastTryAt ?? '');
      expect(view).toEqual(expect.objectContaining({ state: 'not_cleared_yet', lastCode: 'stop_not_kept', tries: 1 }));
      expect(index.sent('stop')).toHaveLength(0);
      expect(await isHeld(TENANT, MAILBOX)).toBe(true);
      expect((await readControl(TENANT)).holds).toHaveLength(1);

      memoryTables.beforeWrite = null;
      await retryWaiting(TENANT, now + RETRY_INTERVAL_MS);
      expect(await describeGrant(TENANT, OWNER)).toBeNull();
      expect(index.sent('stop')).toEqual([`stop:${view.requestId}`]);
      expect((await readStops(TENANT, OWNER))[0]).toEqual(expect.objectContaining({ kind: 'stop', reason: 'opted-out', confirmed: true }));
      expect((await readControl(TENANT)).holds).toEqual([]);
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('whose note of the stop can\'t be written after the stop is: the next try finds the same stop, confirms it, and the person can opt in again', async () => {
    await optInAsPerson();
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      // The note under the request and the stop are written, and then the
      // grant's delete fails: the stop is on record, unconfirmed, and the try
      // fails part way.
      let failNext = true;
      memoryTables.beforeWrite = (table, op) => {
        if (failNext && table === 'IndexGrants' && op === 'delete') {
          failNext = false;
          throw new Error('storage down');
        }
      };
      const view = await personClear(PERSON, 'stop');
      memoryTables.beforeWrite = null;
      expect(view).toEqual(expect.objectContaining({ state: 'not_cleared_yet', lastCode: 'stop_not_kept' }));
      const first = await readStops(TENANT, OWNER);
      expect(first).toEqual([expect.objectContaining({ kind: 'stop', confirmed: false })]);

      const now = Date.parse((await listRequests(TENANT))[0].lastTryAt ?? '');
      await retryWaiting(TENANT, now + RETRY_INTERVAL_MS);
      // One stop, the same one, now confirmed: no second stop was written.
      const after = await readStops(TENANT, OWNER);
      expect(after).toEqual([expect.objectContaining({ stopId: first[0].stopId, confirmed: true })]);
      expect(await describeGrant(TENANT, OWNER)).toBeNull();
      expect((await optInAsPerson()).result.outcome).toBe('accepted');
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('whose note under the request can\'t be written ends nothing on that try, and the next try finishes it', async () => {
    await optInAsPerson();
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      let failNext = true;
      memoryTables.beforeWrite = (table, _op, entity) => {
        if (failNext && table === 'IndexRequests' && entity.partitionKey.startsWith('stops:')) {
          failNext = false;
          throw new Error('storage down');
        }
      };
      const view = await personClear(PERSON, 'stop');
      memoryTables.beforeWrite = null;
      expect(view).toEqual(expect.objectContaining({ state: 'not_cleared_yet', lastCode: 'stop_not_kept' }));
      expect(await readStops(TENANT, OWNER)).toEqual([]);
      expect(await isHeld(TENANT, MAILBOX)).toBe(true);

      const now = Date.parse((await listRequests(TENANT))[0].lastTryAt ?? '');
      await retryWaiting(TENANT, now + RETRY_INTERVAL_MS);
      expect(await readStops(TENANT, OWNER)).toEqual([expect.objectContaining({ kind: 'stop', confirmed: true })]);
      expect(await describeGrant(TENANT, OWNER)).toBeNull();
      expect((await optInAsPerson()).result.outcome).toBe('accepted');
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('whose tracking write fails just after the grant is ended leaves no stop pending for good once the index accepts', async () => {
    await optInAsPerson();
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      // The first stop is written and the grant deleted; the write after it in
      // IndexRequests (marking the stop finished here) fails.
      memoryTables.beforeWrite = (table, _op, entity) => {
        if (table === 'IndexRequests' && !entity.partitionKey.startsWith('stops:') && entity.rowKey.startsWith('clr_') && memoryTables.rows('IndexGrants').length === 0) {
          throw new Error('storage down');
        }
      };
      await expect(personClear(PERSON, 'stop')).resolves.toEqual(expect.objectContaining({ state: 'not_cleared_yet' }));
      memoryTables.beforeWrite = null;
      expect(await describeGrant(TENANT, OWNER)).toBeNull();
      expect(index.sent('stop')).toHaveLength(0);

      const now = Date.now() + RETRY_INTERVAL_MS;
      await retryWaiting(TENANT, now);
      const stops = await readStops(TENANT, OWNER);
      expect(stops).toHaveLength(1);
      expect(stops[0].confirmed).toBe(true);
      expect((await optInAsPerson()).result.outcome).toBe('accepted');
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('leaves no hold behind when neither the request nor the release could be written: the retry round lets it go', async () => {
    memoryTables.beforeWrite = (table, _op, entity) => {
      if (table === 'IndexRequests' || entity.rowKey.startsWith('release_')) throw new Error('storage down');
    };
    expect(await refusal(personClear(PERSON, 'rebuild'))).toBe('record-unavailable');
    memoryTables.beforeWrite = null;
    expect((await readControl(TENANT)).holds).toHaveLength(1);
    // Not while a request could still be on its way.
    await retryWaiting(TENANT, Date.now());
    expect((await readControl(TENANT)).holds).toHaveLength(1);
    await retryWaiting(TENANT, Date.now() + ORPHAN_HOLD_MS);
    expect((await readControl(TENANT)).holds).toEqual([]);
  });
});

describe('an opt-in the index accepted', () => {
  it('whose grant can\'t be recorded is never shown as accepted, and a new screen and consent work', async () => {
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      memoryTables.beforeWrite = (table) => {
        if (table === 'IndexGrants') throw new Error('storage down');
      };
      const { screenId, result } = await optInAsPerson();
      memoryTables.beforeWrite = null;
      expect(result).toEqual({ outcome: 'refused', code: 'not_recorded' });
      expect(await describeGrant(TENANT, OWNER)).toBeNull();
      // Agreeing on that screen again never claims an accepted opt-in.
      expect(await personAgree(PERSON, screenId, 'the-code')).toEqual({ outcome: 'refused', code: 'not_recorded' });
      expect(await agreeToOptIn({ tenantId: TENANT, screenId, viewerId: OWNER, lifetime: '90d', record: async () => undefined })).toEqual({ outcome: 'refused', code: 'not_recorded' });

      const again = await optInAsPerson();
      expect(again.result.outcome).toBe('accepted');
      expect(await describeGrant(TENANT, OWNER)).not.toBeNull();
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('whose site can\'t be recorded is never shown as accepted, and the site can be picked again', async () => {
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
      memoryTables.beforeWrite = (table) => {
        if (table === 'IndexChosenSites') throw new Error('storage down');
      };
      expect(await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true)).toEqual({ outcome: 'refused', code: 'not_recorded' });
      memoryTables.beforeWrite = null;
      expect(await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true)).toEqual({ outcome: 'refused', code: 'not_recorded' });
      expect(await listChosenSites(TENANT)).toEqual([]);

      const again = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
      expect((await adminAgreeSite(ADMIN_SESSION, again.screenId, '90d', true)).outcome).toBe('accepted');
      expect(await listChosenSites(TENANT)).toEqual([expect.objectContaining({ siteId: SITE })]);
    } finally {
      errors.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });
});

describe('a site taken off the allow-list after its screen was shown', () => {
  it('is refused at agreement, and nothing is sent or stored', async () => {
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    await setAllowedSites(TENANT, []);
    expect(await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true)).toEqual({ outcome: 'refused', code: 'not_allowed' });
    expect(index.sent('opt_in')).toHaveLength(0);
    expect(await listChosenSites(TENANT)).toEqual([]);
    // Put back on the list, the old screen stays refused: a new one is shown.
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    expect(await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true)).toEqual({ outcome: 'refused', code: 'not_allowed' });
    expect(index.sent('opt_in')).toHaveLength(0);
  });
});

describe('an accepted clear', () => {
  it('moves to done with its after-count on the page itself, without opening the clear', async () => {
    await optInAsPerson();
    const view = await personClear(PERSON, 'rebuild');
    expect(view.state).toBe('under_way');
    expect((await personView(PERSON)).clears).toEqual([expect.objectContaining({ requestId: view.requestId, state: 'done', countAfter: 0, backupExpiresAt: '2026-12-11T00:00:00Z' })]);
    expect((await adminView(ADMIN_SESSION)).clears.map((c) => c.state)).toEqual(['done']);
  });

  it('reaches every clear under way in turn, however many there are: an older one is not starved by newer ones', async () => {
    const count = REFRESH_PER_LIST + 3;
    const owners = Array.from({ length: count }, (_, i) => `00000000-0000-0000-0000-${String(i).padStart(12, '0')}`);
    const ids: string[] = [];
    for (const [i, owner] of owners.entries()) {
      const v = await requestClear({ tenantId: TENANT, kind: 'rebuild', target: { kind: 'mailbox', owner }, requestedBy: { kind: 'administrator', id: ADMIN }, now: T0 + i * 1000 });
      expect(v.state).toBe('under_way');
      ids.push(v.requestId);
    }
    // The index has finished only the oldest one; the newer ones stay under way.
    const oldest = `c-${ids[0]}`;
    const asked: string[] = [];
    const realStatus = index.clearStatus.bind(index);
    index.clearStatus = async (input) => {
      asked.push(input.clearId);
      if (input.clearId === oldest) return realStatus(input);
      const c = index.clears.get(input.clearId);
      return c ? { ok: true, value: c } : { ok: false, kind: 'refused', code: 'not_found' };
    };
    const first = await clearViews(TENANT, null, T0 + 60_000);
    expect(asked).toHaveLength(REFRESH_PER_LIST);
    const second = await clearViews(TENANT, null, T0 + 120_000);
    expect(new Set(asked).size).toBe(count);
    const done = [...first, ...second].filter((v) => v.requestId === ids[0] && v.state === 'done');
    expect(done.length).toBeGreaterThan(0);
    expect((await clearViews(TENANT, null, T0 + 180_000)).find((v) => v.requestId === ids[0])).toEqual(expect.objectContaining({ state: 'done', countAfter: 0 }));
  });

  it('ignores a status answer about another clear or request', async () => {
    await optInAsPerson();
    const view = await personClear(PERSON, 'rebuild');
    index.crossed = true;
    expect((await clearView(TENANT, view.requestId))?.state).toBe('under_way');
    expect((await personView(PERSON)).clears[0]).toEqual(expect.objectContaining({ state: 'under_way', countAfter: null }));
    index.crossed = false;
    expect((await clearView(TENANT, view.requestId))?.state).toBe('done');
  });
});

describe('turning the feature off', () => {
  it('ends every grant and removes every site, and turning it back on brings none back', async () => {
    await optInAsPerson();
    await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
    const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
    await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    try {
      delete process.env[INDEX_GRANTS_ENV];
      await tick();
      expect(memoryTables.rows('IndexGrants')).toHaveLength(0);
      expect(memoryTables.rows('IndexChosenSites')).toHaveLength(0);
    } finally {
      warn.mockRestore();
    }
    process.env[INDEX_GRANTS_ENV] = 'true';
    expect(await describeGrant(TENANT, OWNER)).toBeNull();
    expect(await readStops(TENANT, OWNER)).toEqual([expect.objectContaining({ kind: 'ended', reason: 'feature-off', coversThrough: 1 })]);
    expect(await listChosenSites(TENANT)).toEqual([]);
    expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(false);
    expect(await consoleEnrolment.enrolledSites(TENANT)).toEqual([]);
    // The old grant can't be opened by the sync copy.
    expect(await asSyncCopy(() => refusal(openGrantForSync({ ownerId: OWNER, optInNumber: 1 })))).toBe('not-found');
  });

  it('tries again every minute while storage refuses, with an alert, until every grant is ended', async () => {
    await optInAsPerson();
    delete process.env[INDEX_GRANTS_ENV];
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    try {
      memoryTables.beforeWrite = () => {
        throw new Error('storage down');
      };
      await tick();
      expect(memoryTables.rows('IndexGrants')).toHaveLength(1);
      expect(errors.mock.calls.some((c) => String(c[0]).includes(OFF_ALERT_MARKER))).toBe(true);
      memoryTables.beforeWrite = null;
      await tick();
      expect(memoryTables.rows('IndexGrants')).toHaveLength(0);
    } finally {
      errors.mockRestore();
      warn.mockRestore();
      memoryTables.beforeWrite = null;
    }
  });

  it('keeps sweeping after a sweep that succeeded: a grant or site written afterwards by a copy still on is ended too', async () => {
    const warn = jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    try {
      delete process.env[INDEX_GRANTS_ENV];
      await tick();
      // A copy still running with the feature on, during the rollout, writes a grant and a site.
      process.env[INDEX_GRANTS_ENV] = 'true';
      await optInAsPerson();
      await setAllowedSites(TENANT, [{ id: SITE, name: 'Deals' }]);
      const { screenId } = await adminShowSiteScreen(ADMIN_SESSION, SITE, 'site_added');
      await adminAgreeSite(ADMIN_SESSION, screenId, '90d', true);
      delete process.env[INDEX_GRANTS_ENV];
      expect(memoryTables.rows('IndexGrants')).toHaveLength(1);
      expect(memoryTables.rows('IndexChosenSites')).toHaveLength(1);

      await tick();
      expect(memoryTables.rows('IndexGrants')).toHaveLength(0);
      expect(memoryTables.rows('IndexChosenSites')).toHaveLength(0);
    } finally {
      warn.mockRestore();
    }
    process.env[INDEX_GRANTS_ENV] = 'true';
    expect(await describeGrant(TENANT, OWNER)).toBeNull();
    expect(await readStops(TENANT, OWNER)).toEqual([expect.objectContaining({ kind: 'ended', reason: 'feature-off' })]);
  });

  it('writes nothing, and creates no table, in a deployment that never turned it on', async () => {
    delete process.env[INDEX_GRANTS_ENV];
    const before = [...memoryTables.tables.keys()].sort();
    await tick();
    await tick();
    expect([...memoryTables.tables.keys()].sort()).toEqual(before);
  });
});

// ── With the feature off ──

describe('with the feature off', () => {
  it('every console route answers 404, and nothing is read or written', async () => {
    jest.isolateModules(() => {
      require('../functions/index/indexConsole');
      require('../functions/admin/manageIndex');
    });
    delete process.env[INDEX_GRANTS_ENV];
    const tablesBefore = [...memoryTables.tables.keys()].sort();
    const names = [...handlers.keys()].filter((n) => n.startsWith('indexConsole') || n.startsWith('manageIndex') || n === 'indexConsentCallback');
    // Fourteen console routes, and the three for the webhook's credentials (docs/index-changes.md).
    expect(names.length).toBe(17);
    for (const name of names) {
      const req = { method: 'POST', headers: new Headers(), query: new URLSearchParams(), params: {}, json: async () => ({}) } as unknown as HttpRequest;
      const res = await handlers.get(name)!(req, { error: () => undefined } as unknown as InvocationContext);
      expect([name, res.status]).toEqual([name, 404]);
    }
    expect(await consoleEnrolment.mailboxEnrolled(TENANT, OWNER)).toBe(false);
    expect(await consoleEnrolment.enrolledSites(TENANT)).toEqual([]);
    expect(await refusal(personView(PERSON))).toBe('disabled');
    expect(await refusal(listRequests(TENANT))).toBe('disabled');
    expect(await retryWaiting(TENANT).catch((e: GrantRefused) => e.reason)).toBe('disabled');
    expect([...memoryTables.tables.keys()].sort()).toEqual(tablesBefore);
    expect(index.calls).toHaveLength(0);
  });
});

