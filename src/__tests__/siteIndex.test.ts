/**
 * Chosen sites (services/siteIndex): shared sites an administrator picks for
 * the index, read by the sync copy with its own managed identity.
 *
 * What these tests hold:
 *  - with the feature off, nothing runs, nothing is read and nothing is written;
 *  - only the sync copy reads a chosen site, and not a process holding a
 *    session store key;
 *  - the tripwire stops sync: a set-aside site, mailbox or OneDrive that opens
 *    stops every read, in this process and after a restart, until an
 *    administrator clears it; a tripwire that can't run stops the cycle too;
 *  - no cycle runs unless both permission alert rules exist, are on, name the
 *    identity and have fired recently;
 *  - while a label is blocked, no site is read until label support is proved
 *    from a Word file and a PDF, and an empty label answer fails the proof;
 *  - a site that wasn't chosen, has run out, isn't on the allow-list or wasn't
 *    granted is refused, and so is every write and every path outside the
 *    chosen site's own drives;
 *  - the chosen list is the one the search index console writes and clears:
 *    the sync copy reads the console's rows, and a row in any other shape, or
 *    under a key that isn't its site's, chooses nothing;
 *  - while a clear covering a site or the whole firm waits for the index, or a
 *    hold can't be read, the site is opened and read by nothing: `held`, with
 *    its chosen row kept, until the hold is released;
 *  - while an administrator has suspended the sync copy, or the switch row
 *    can't be read, no cycle starts and no site is opened or read: `suspended`,
 *    with the chosen row kept, until Resume.
 */
import { jest } from '@jest/globals';
import { createHash, randomBytes } from 'crypto';
import { Readable } from 'stream';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { memoryTables } from './fixtures/memoryTables';
import {
  ALERT_RULE_ENTRA_ENV,
  ALERT_RULE_EXCHANGE_ENV,
  CYCLE_MS,
  LABEL_PROOF_DRIVE_ENV,
  LABEL_PROOF_LABEL_ENV,
  LABEL_PROOF_PDF_ENV,
  LABEL_PROOF_PUBLISHED_ENV,
  LABEL_PROOF_SITE_ENV,
  LABEL_PROOF_WORD_ENV,
  SITE_INDEX_ENV,
  SiteRefused,
  SYNC_IDENTITY_CLIENT_ID_ENV,
  SYNC_IDENTITY_PRINCIPAL_ID_ENV,
  TRIPWIRE_MAILBOX_ENV,
  TRIPWIRE_ONEDRIVE_ENV,
  TRIPWIRE_SITE_ENV,
} from '../services/siteIndex/config.js';
import { SYNC_READ_TABLES, SYNC_READ_WRITE_TABLES } from '../services/syncTables.js';
import { listChosenSites } from '../services/siteIndex/chosenSites.js';
import { listChosenSites as listConsoleChosenSites, putChosenSite, removeChosenSites, resetChosenSitesForTests } from '../services/indexConsole/chosenSites.js';
import { INDEX_GRANTS_ENV, type GrantLifetime } from '../services/indexGrants/config.js';
import { controlTarget, releaseHold, writeHold, writeSuspend } from '../services/indexGrants/stopRecord.js';
import { getTableClient } from '../services/storageClient.js';
import { requestClear, resetRequestsForTests } from '../services/indexConsole/requests.js';
import { restrictToSite, setSiteGraphFactoryForTests } from '../services/siteIndex/siteGraph.js';
import { resetTripwireForTests } from '../services/siteIndex/tripwire.js';
import { querySource, setArmGetForTests } from '../services/siteIndex/alertGate.js';
import { MAX_DRIVE_PAGES, startSiteCycle, type SiteSession } from '../services/siteIndex/siteUse.js';
import { setAllowedSites } from '../services/serviceSettings.js';
import { productionSiteDeps, SiteCycles } from '../services/indexSync/sites.js';
import { newTagState } from '../services/indexSync/tags.js';
import { processWork, type SyncDeps } from '../services/indexSync/work.js';
import { WriterClient } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import { addGlobalDenyEntry } from '../services/denyList.js';

const TENANT = 'tenant-a';
const CLIENT_ID = '0a0a0a0a-0000-0000-0000-000000000001';
const PRINCIPAL_ID = '0b0b0b0b-0000-0000-0000-000000000002';
const GRANT_CLIENT_ID = '0c0c0c0c-0000-0000-0000-000000000003';
const MAILBOX_USER = '0d0d0d0d-0000-0000-0000-000000000004';
const ONEDRIVE_USER = '0e0e0e0e-0000-0000-0000-000000000005';
const LABEL = '1f1f1f1f-0000-0000-0000-000000000006';
const CHOSEN = 'fabrikam.sharepoint.com,11111111-1111-1111-1111-111111111111,22222222-2222-2222-2222-222222222222';
const OTHER = 'fabrikam.sharepoint.com,33333333-3333-3333-3333-333333333333,44444444-4444-4444-4444-444444444444';
const TRIP_SITE = 'fabrikam.sharepoint.com,55555555-5555-5555-5555-555555555555,66666666-6666-6666-6666-666666666666';
const DRIVE = 'b!chosen-drive';
const OTHER_DRIVE = 'b!other-drive';
const SUB = '77777777-7777-7777-7777-777777777777';
const RULE_ENTRA = `/subscriptions/${SUB}/resourceGroups/rg-alerts/providers/Microsoft.Insights/scheduledQueryRules/entra-grants`;
const RULE_EXCHANGE = `/subscriptions/${SUB}/resourceGroups/rg-alerts/providers/Microsoft.Insights/scheduledQueryRules/exchange-rbac`;
const DAY = 24 * 60 * 60 * 1000;
const T0 = Date.parse('2026-12-20T12:00:00Z');
const LABEL_PUBLISHED = T0 - 10 * DAY;

let clockMs = T0;
const now = () => clockMs;

// ── Environment ──

function syncEnv(): void {
  process.env.MCP_RUN_MODE = 'sync';
  delete process.env.MCP_SESSION_HMAC_KEY;
  delete process.env.MCP_DATA_ENCRYPTION_KEY;
  process.env[SITE_INDEX_ENV] = 'true';
  // The console that picks sites is on with index grants; with them off no site is chosen.
  process.env[INDEX_GRANTS_ENV] = 'true';
  process.env[SYNC_IDENTITY_CLIENT_ID_ENV] = CLIENT_ID;
  process.env[SYNC_IDENTITY_PRINCIPAL_ID_ENV] = PRINCIPAL_ID;
  process.env[TRIPWIRE_SITE_ENV] = TRIP_SITE;
  process.env[TRIPWIRE_MAILBOX_ENV] = MAILBOX_USER;
  process.env[TRIPWIRE_ONEDRIVE_ENV] = ONEDRIVE_USER;
  process.env[ALERT_RULE_ENTRA_ENV] = RULE_ENTRA;
  process.env[ALERT_RULE_EXCHANGE_ENV] = RULE_EXCHANGE;
  process.env.MCP_INDEX_GRANT_CLIENT_ID = GRANT_CLIENT_ID;
  process.env.MCP_INDEX_GRANT_KEY = randomBytes(32).toString('hex');
  process.env.MCP_CHANGE_FEED_ENABLED = 'true';
  process.env.INDEX_SYNC_ENABLED = 'true';
  for (const n of [LABEL_PROOF_SITE_ENV, LABEL_PROOF_DRIVE_ENV, LABEL_PROOF_WORD_ENV, LABEL_PROOF_PDF_ENV, LABEL_PROOF_LABEL_ENV, LABEL_PROOF_PUBLISHED_ENV]) delete process.env[n];
}

function proofEnv(): void {
  process.env[LABEL_PROOF_SITE_ENV] = CHOSEN;
  process.env[LABEL_PROOF_DRIVE_ENV] = DRIVE;
  process.env[LABEL_PROOF_WORD_ENV] = 'proof-docx';
  process.env[LABEL_PROOF_PDF_ENV] = 'proof-pdf';
  process.env[LABEL_PROOF_LABEL_ENV] = LABEL;
  process.env[LABEL_PROOF_PUBLISHED_ENV] = new Date(LABEL_PUBLISHED).toISOString();
}

// ── A fake tenant behind Graph, as the site identity sees it ──

interface Tenant {
  /** Set-aside items that open (an over-grant). */
  opens: Set<'site' | 'mailbox' | 'onedrive'>;
  /** Status the set-aside items answer when they don't open. */
  refusal: number;
  /** Sites granted to the identity. */
  granted: Set<string>;
  /** Labels Graph's label call answers, per item id. */
  graphLabels: Map<string, string[]>;
  /** The chosen site's drive list, page by page, keyed by the page's `$skiptoken` ('' for the first). Unset, it is one page. */
  drivePages?: Map<string, unknown>;
  calls: Array<{ method: string; path: string }>;
}

let tenant: Tenant;

function graphError(statusCode: number): Error {
  return Object.assign(new Error(`Graph ${statusCode}`), { statusCode });
}

const FILES: Record<string, { name: string; createdDateTime: string; text?: string }> = {
  f1: { name: 'plan.txt', createdDateTime: new Date(T0 - 2 * DAY).toISOString(), text: 'The plan for next quarter.' },
  'proof-docx': { name: 'label-proof.docx', createdDateTime: new Date(LABEL_PUBLISHED + 2 * DAY).toISOString() },
  'proof-pdf': { name: 'label-proof.pdf', createdDateTime: new Date(LABEL_PUBLISHED + 2 * DAY).toISOString() },
};

function fileMeta(id: string) {
  const f = Object.prototype.hasOwnProperty.call(FILES, id) ? FILES[id] : undefined;
  if (!f) throw graphError(404);
  return {
    id,
    name: f.name,
    file: { mimeType: f.name.endsWith('.txt') ? 'text/plain' : 'application/octet-stream' },
    size: f.text?.length ?? 100,
    createdDateTime: f.createdDateTime,
    lastModifiedDateTime: f.createdDateTime,
    parentReference: { driveId: DRIVE, path: `/drives/${DRIVE}/root:` },
  };
}

function siteGranted(site: string): void {
  if (!tenant.granted.has(site)) throw graphError(403);
}

function route(rawPath: string, method: string): unknown {
  const url = new URL(rawPath, 'https://graph.microsoft.com/v1.0/');
  const path = decodeURIComponent(url.pathname.replace(/^\/v1\.0/, ''));
  tenant.calls.push({ method, path });
  if (path === `/sites/${TRIP_SITE}`) {
    if (tenant.opens.has('site')) return { id: TRIP_SITE };
    throw graphError(tenant.refusal);
  }
  if (path === `/users/${MAILBOX_USER}/messages`) {
    if (tenant.opens.has('mailbox')) return { value: [{ id: 'm1' }] };
    throw graphError(tenant.refusal);
  }
  if (path === `/users/${ONEDRIVE_USER}/drive`) {
    if (tenant.opens.has('onedrive')) return { id: 'od' };
    throw graphError(tenant.refusal);
  }
  let m = /^\/sites\/([^/]+)\/drives$/.exec(path);
  if (m) {
    siteGranted(m[1]);
    if (m[1] === CHOSEN && tenant.drivePages) {
      const token = url.searchParams.get('$skiptoken') ?? '';
      if (!tenant.drivePages.has(token)) throw new Error(`unexpected drive page ${token}`);
      return tenant.drivePages.get(token);
    }
    return { value: [{ id: m[1] === CHOSEN ? DRIVE : OTHER_DRIVE }] };
  }
  m = /^\/sites\/([^/]+)\/drives\/([^/]+)$/.exec(path);
  if (m) {
    siteGranted(m[1]);
    return { id: m[2] };
  }
  m = /^(?:\/sites\/[^/]+)?\/drives\/([^/]+)\/root\/delta$/.exec(path);
  if (m) {
    return {
      value: [{ id: 'f1', file: {}, lastModifiedDateTime: FILES.f1.createdDateTime }],
      '@odata.deltaLink': `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(m[1])}/root/delta?token=2`,
    };
  }
  m = /^(?:\/sites\/[^/]+)?\/drives\/([^/]+)\/items\/([^/]+)(?:\/(extractSensitivityLabels))?$/.exec(path);
  if (m) {
    if (m[3]) return { labels: (tenant.graphLabels.get(m[2]) ?? []).map((id) => ({ sensitivityLabelId: id })) };
    return fileMeta(m[2]);
  }
  throw new Error(`unexpected Graph path ${path}`);
}

function fakeGraph() {
  return {
    api(path: string) {
      const run = (method: string) => {
        try {
          return Promise.resolve(route(path, method));
        } catch (err) {
          return Promise.reject(err);
        }
      };
      const chain: Record<string, unknown> = {
        header: () => chain,
        headers: () => chain,
        select: () => chain,
        expand: () => chain,
        top: () => chain,
        option: () => chain,
        get: () => run('GET'),
        post: () => run('POST'),
        patch: () => run('PATCH'),
        put: () => run('PUT'),
        delete: () => run('DELETE'),
        getStream: async () => {
          const id = /\/items\/([^/]+)\/content$/.exec(decodeURIComponent(new URL(path, 'https://graph.microsoft.com/v1.0/').pathname))?.[1] ?? '';
          tenant.calls.push({ method: 'GET', path: `${id}/content` });
          return Readable.from([Buffer.from(FILES[id]?.text ?? '')]);
        },
      };
      return chain;
    },
  } as never;
}

// ── A fake Resource Manager for the alert rules ──

interface Arm {
  rules: Map<string, { enabled: boolean; query: string } | null>;
  /** When each rule last fired, or none. */
  fired: Map<string, number | null>;
  status?: number;
}

let arm: Arm;

const ENTRA_QUERY = `AuditLogs | where TargetResources has "${PRINCIPAL_ID}" or TargetResources has "${GRANT_CLIENT_ID}"`;
const EXCHANGE_QUERY = `OfficeActivity | where RecordType == "ExchangeAdmin" | where Parameters has "${PRINCIPAL_ID}" or Parameters has "${GRANT_CLIENT_ID}"`;

function installArm(): void {
  arm = {
    rules: new Map([[RULE_ENTRA, { enabled: true, query: ENTRA_QUERY }], [RULE_EXCHANGE, { enabled: true, query: EXCHANGE_QUERY }]]),
    fired: new Map([[RULE_ENTRA, T0 - 3 * DAY], [RULE_EXCHANGE, T0 - 3 * DAY]]),
  };
  setArmGetForTests(async (url) => {
    if (arm.status) return { status: arm.status, json: {} };
    const u = new URL(url);
    if (u.pathname.endsWith('/providers/Microsoft.AlertsManagement/alerts')) {
      const rule = u.searchParams.get('alertRule') ?? '';
      const at = arm.fired.get(rule);
      return { status: 200, json: { value: at ? [{ properties: { essentials: { alertRule: rule, startDateTime: new Date(at).toISOString() } } }] : [] } };
    }
    const rule = arm.rules.get(u.pathname);
    if (!rule) return { status: 404, json: {} };
    return { status: 200, json: { properties: { enabled: rule.enabled, criteria: { allOf: [{ query: rule.query }] } } } };
  });
}

// ── Helpers ──

async function refusal(p: Promise<unknown>): Promise<string> {
  try {
    await p;
  } catch (err) {
    if (err instanceof SiteRefused) return err.reason;
    throw err;
  }
  throw new Error('expected a refusal');
}

/**
 * Run an administrator's console write as the answering copy, where it happens
 * in production: the sync copy may only open its own tables (syncTables.ts),
 * and the allow-list and the chosen list are written by the console.
 */
async function asAnsweringCopy<T>(fn: () => Promise<T>): Promise<T> {
  const mode = process.env.MCP_RUN_MODE;
  delete process.env.MCP_RUN_MODE;
  try {
    return await fn();
  } finally {
    if (mode === undefined) delete process.env.MCP_RUN_MODE;
    else process.env.MCP_RUN_MODE = mode;
  }
}

const SITE_NAMES = new Map([[CHOSEN, 'Deals'], [OTHER, 'Other']]);
let optInNumber = 0;
/** The opt-in number each site was last picked under. */
const pickedUnder = new Map<string, number>();
/** The number a work names for `siteId`: the one it was last picked under. */
const under = (siteId: string): number => pickedUnder.get(siteId) ?? 0;

/**
 * Pick a site the way the search index console does once the index has
 * recorded it (consoleService.adminAgreeSite): the console's own writer, with
 * a newer opt-in number each time.
 */
async function pick(siteId = CHOSEN, lifetime: GrantLifetime = '90d'): Promise<void> {
  optInNumber += 1;
  const record = optInNumber;
  pickedUnder.set(siteId, record);
  await asAnsweringCopy(() => putChosenSite(TENANT, { siteId, name: SITE_NAMES.get(siteId) ?? siteId, lifetime, optInNumber: record, addedBy: 'admin@fabrikam.com' }, clockMs));
}

/** Clear a site in the console: the stop deletes its chosen row (indexConsole/requests.ts, stopHere). */
async function clearInConsole(siteId: string | null = CHOSEN): Promise<void> {
  await asAnsweringCopy(() => removeChosenSites(TENANT, siteId));
}

function graphCalls(): Array<{ method: string; path: string }> {
  return tenant.calls;
}

/** Graph calls that read the chosen site: its drive list and anything under one of its drives. */
function chosenSiteCalls(): Array<{ method: string; path: string }> {
  return tenant.calls.filter((c) => c.path.startsWith(`/sites/${CHOSEN}`) || c.path.startsWith('/drives/') || c.path.endsWith('/content'));
}

/** Interleave strict audit rows into the Graph call log, so their order against the calls can be read. */
function logAuditsInCalls(fail?: (operation: string) => boolean): void {
  memoryTables.beforeWrite = (table, _op, entity) => {
    if (table !== 'auditLog') return;
    const operation = String((entity as unknown as { operation?: unknown }).operation ?? '');
    if (fail?.(operation)) throw new Error('storage down');
    tenant.calls.push({ method: 'AUDIT', path: `${operation} ${String((entity as unknown as { resource?: unknown }).resource ?? '')}` });
  };
}

beforeEach(async () => {
  jest.spyOn(console, 'log').mockImplementation(() => undefined);
  memoryTables.clear();
  // In sync mode the template has created the sync copy's tables and the app never does.
  memoryTables.createTables([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);
  memoryTables.beforeWrite = null;
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  resetChosenSitesForTests();
  resetRequestsForTests();
  resetTripwireForTests();
  clockMs = T0;
  tenant = { opens: new Set(), refusal: 403, granted: new Set([CHOSEN]), graphLabels: new Map(), calls: [] };
  setSiteGraphFactoryForTests(() => fakeGraph());
  installArm();
  syncEnv();
  await asAnsweringCopy(() => setAllowedSites(TENANT, [{ id: CHOSEN, name: 'Deals' }, { id: OTHER, name: 'Other' }]));
  await pick();
});

afterEach(() => jest.restoreAllMocks());

afterAll(() => {
  setSiteGraphFactoryForTests();
  setArmGetForTests();
});

// ── Off by default ──

describe('with chosen sites off', () => {
  it('nothing runs: no Graph call, no Resource Manager call, no table', async () => {
    delete process.env[SITE_INDEX_ENV];
    memoryTables.clear();
    resetChosenSitesForTests();
    const armCalls: string[] = [];
    setArmGetForTests(async (url) => { armCalls.push(url); return { status: 500, json: {} }; });
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('disabled');
    expect(await refusal(listChosenSites(TENANT))).toBe('disabled');
    expect(graphCalls()).toEqual([]);
    expect(armCalls).toEqual([]);
    expect([...memoryTables.tables.keys()].filter((t) => t !== 'auditLog')).toEqual([]);
  });
});

// ── Who can read ──

describe('only the sync copy reads a chosen site', () => {
  it('refuses the answering copy and a process holding a session store key, before any call', async () => {
    delete process.env.MCP_RUN_MODE;
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('not-sync-copy');
    process.env.MCP_RUN_MODE = 'sync';
    process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('session-key-present');
    expect(graphCalls()).toEqual([]);
  });

  it('refuses a missing setting before any call', async () => {
    delete process.env[TRIPWIRE_MAILBOX_ENV];
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('misconfigured');
    expect(graphCalls()).toEqual([]);
  });
});

// ── The tripwire ──

describe('the tripwire', () => {
  it('passes when Graph refuses all three set-aside items, and the cycle reads the chosen site', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const probes = graphCalls().map((c) => c.path);
    expect(probes).toEqual(expect.arrayContaining([`/sites/${TRIP_SITE}`, `/users/${MAILBOX_USER}/messages`, `/users/${ONEDRIVE_USER}/drive`]));
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    const page = await site.readChanges({ driveId: DRIVE });
    expect(page.changes).toEqual([{ id: 'f1', change: 'upsert', lastModified: FILES.f1.createdDateTime }]);
    const [read] = await site.batchRead({ driveId: DRIVE }, ['f1']);
    expect(read).toMatchObject({ itemId: 'f1', outcome: 'changed' });
    expect(JSON.stringify(read)).toContain('The plan for next quarter.');
    const [check] = await site.batchCheck({ driveId: DRIVE }, ['f1']);
    expect(check).toEqual({ itemId: 'f1', outcome: 'allowed' });
  });

  it.each(['site', 'mailbox', 'onedrive'] as const)('stops sync when the set-aside %s opens, and every later cycle and read stays stopped', async (which) => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));

    tenant.opens.add(which);
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('tripped');
    expect(errors.mock.calls.flat().join(' ')).toMatch(new RegExp(`ALERT site identity tripwire opened: ${which}`));
    errors.mockRestore();

    // A cycle already running stops at its next read, before any Graph call.
    const before = graphCalls().length;
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('tripped');
    expect(await refusal(site.batchRead({ driveId: DRIVE }, ['f1']))).toBe('tripped');
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('tripped');
    expect(graphCalls().length).toBe(before);

    // Closing what opened doesn't clear it, and nor does a restart.
    tenant.opens.clear();
    resetTripwireForTests();
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('tripped');
    expect(memoryTables.rows('IndexSiteTripwire')[0]).toMatchObject({ tripped: 'true', opened: which });
  });

  it('stays stopped in this process when the trip can\'t be written down', async () => {
    tenant.opens.add('mailbox');
    memoryTables.beforeWrite = (table) => { if (table === 'IndexSiteTripwire') throw new Error('storage down'); };
    jest.spyOn(console, 'error').mockImplementation(() => undefined);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('tripped');
    memoryTables.beforeWrite = null;
    tenant.opens.clear();
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('tripped');
    jest.restoreAllMocks();
  });

  it.each([404, 429, 500])('doesn\'t run the cycle when a set-aside item answers %i', async (status) => {
    tenant.refusal = status;
    jest.spyOn(console, 'error').mockImplementation(() => undefined);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('tripwire-unavailable');
    jest.restoreAllMocks();
    // Not a trip: once the tripwire runs again, so does sync.
    tenant.refusal = 403;
    await startSiteCycle({ tenantId: TENANT, now });
  });

  it('runs again for every cycle: a cycle refuses reads once it is CYCLE_MS old', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    clockMs += CYCLE_MS;
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('cycle-ended');
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('cycle-ended');
  });

  it('turning chosen sites off stops a cycle already running, before its next Graph call', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    delete process.env[SITE_INDEX_ENV];
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('disabled');
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('disabled');
    expect(await refusal(site.batchRead({ driveId: DRIVE }, ['f1']))).toBe('disabled');
    expect(await refusal(site.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('disabled');
    expect(graphCalls().length).toBe(before);
  });

  it('a cycle already running stops when this stops being the sync copy, before its next Graph call', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    const before = graphCalls().length;
    process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('session-key-present');
    delete process.env.MCP_DATA_ENCRYPTION_KEY;
    delete process.env.MCP_RUN_MODE;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('not-sync-copy');
    expect(await refusal(site.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('not-sync-copy');
    expect(graphCalls().length).toBe(before);
  });

  it('refuses the cycle when the tripwire record can\'t be read', async () => {
    memoryTables.beforeGet = (table) => { if (table === 'IndexSiteTripwire') throw new Error('storage down'); };
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('record-unavailable');
    memoryTables.beforeGet = null;
  });
});

// ── The alert gate ──

describe('the permission alerts', () => {
  beforeEach(() => jest.spyOn(console, 'error').mockImplementation(() => undefined));
  afterEach(() => jest.restoreAllMocks());

  it.each([
    ['a rule is missing', () => arm.rules.set(RULE_EXCHANGE, null)],
    ['a rule is off', () => arm.rules.set(RULE_ENTRA, { enabled: false, query: `${PRINCIPAL_ID} ${GRANT_CLIENT_ID}` })],
    ['a rule doesn\'t name the identity', () => arm.rules.set(RULE_ENTRA, { enabled: true, query: `AuditLogs | where x has "${GRANT_CLIENT_ID}"` })],
    ['a rule doesn\'t name the grant registration', () => arm.rules.set(RULE_EXCHANGE, { enabled: true, query: `OfficeActivity | where x has "${PRINCIPAL_ID}"` })],
    ['the Exchange rule is a copy of the Entra rule', () => arm.rules.set(RULE_EXCHANGE, { enabled: true, query: ENTRA_QUERY })],
    ['the Entra rule watches Exchange\'s log', () => arm.rules.set(RULE_ENTRA, { enabled: true, query: EXCHANGE_QUERY })],
    ['a rule reads from no table at all', () => arm.rules.set(RULE_ENTRA, { enabled: true, query: `print "${PRINCIPAL_ID} ${GRANT_CLIENT_ID}"` })],
    ['the Exchange rule also reads the Entra log', () => arm.rules.set(RULE_EXCHANGE, { enabled: true, query: `${EXCHANGE_QUERY} | union (AuditLogs | where TargetResources has "${PRINCIPAL_ID}")` })],
    ['a rule has never fired', () => arm.fired.set(RULE_EXCHANGE, null)],
    ['a rule last fired more than 30 days ago', () => arm.fired.set(RULE_ENTRA, T0 - 31 * DAY)],
    ['Resource Manager refuses the read', () => { arm.status = 403; }],
  ])('no cycle runs when %s, and the tripwire isn\'t even tried', async (_name, breakIt) => {
    breakIt();
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('alerts-not-live');
    expect(graphCalls()).toEqual([]);
  });

  it.each([
    ['the same id', () => RULE_ENTRA],
    ['the same id in another case', () => RULE_ENTRA.toUpperCase().replace('/SUBSCRIPTIONS/', '/subscriptions/')],
  ])('refuses one rule named as both Entra and Exchange (%s) before any call', async (_name, exchangeId) => {
    process.env[ALERT_RULE_EXCHANGE_ENV] = exchangeId();
    let armCalls = 0;
    setArmGetForTests(async () => { armCalls += 1; return { status: 500, json: {} }; });
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('misconfigured');
    expect(armCalls).toBe(0);
    expect(graphCalls()).toEqual([]);
  });

  it('refuses a duplicated Entra rule even though it fires and names every identity', async () => {
    const copy = `/subscriptions/${SUB}/resourceGroups/rg-alerts/providers/Microsoft.Insights/scheduledQueryRules/entra-grants-copy`;
    process.env[ALERT_RULE_EXCHANGE_ENV] = copy;
    arm.rules.set(copy, { enabled: true, query: ENTRA_QUERY });
    arm.fired.set(copy, T0 - DAY);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('alerts-not-live');
    expect(graphCalls()).toEqual([]);
  });

  it('accepts rules whose queries open with comments', async () => {
    arm.rules.set(RULE_ENTRA, { enabled: true, query: `// permission grants\n\n${ENTRA_QUERY}` });
    arm.rules.set(RULE_EXCHANGE, { enabled: true, query: EXCHANGE_QUERY.replace(' | ', '\n| ') });
    await startSiteCycle({ tenantId: TENANT, now });
  });

  it('reads the table a query starts from', () => {
    expect(querySource('AuditLogs')).toBe('AuditLogs');
    expect(querySource('  // c\nOfficeActivity\n| where 1')).toBe('OfficeActivity');
    expect(querySource('let x = 1; AuditLogs')).toBeNull();
    expect(querySource('union AuditLogs, OfficeActivity')).toBeNull();
    expect(querySource('AuditLogs, OfficeActivity')).toBeNull();
  });

  it('a rule set up but not yet tested passes once its test event fires', async () => {
    arm.fired.set(RULE_ENTRA, null);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('alerts-not-live');
    arm.fired.set(RULE_ENTRA, T0 - 60_000);
    await startSiteCycle({ tenantId: TENANT, now });
  });
});

// ── Labels ──

describe('label support', () => {
  beforeEach(async () => {
    await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
    jest.spyOn(console, 'error').mockImplementation(() => undefined);
  });
  afterEach(() => jest.restoreAllMocks());

  it('while a label is blocked, no site is read without a proof', async () => {
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
  });

  it('an empty label answer for the Word file fails the proof', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
  });

  it('an empty label answer for the PDF fails the proof: PDF support is its own setting', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
  });

  it('a proof file stored less than a day after the label was published fails the proof', async () => {
    proofEnv();
    process.env[LABEL_PROOF_PUBLISHED_ENV] = new Date(Date.parse(FILES['proof-pdf'].createdDateTime) - DAY / 2).toISOString();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
  });

  it('a proof in a site that isn\'t chosen fails the proof', async () => {
    proofEnv();
    process.env[LABEL_PROOF_SITE_ENV] = OTHER;
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
  });

  it('finds the proof drive on a later page of the proof site\'s drive list', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    const next = `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(CHOSEN)}/drives?$skiptoken=p2`;
    tenant.drivePages = new Map<string, unknown>([
      ['', { value: [{ id: OTHER_DRIVE }], '@odata.nextLink': next }],
      ['p2', { value: [{ id: DRIVE }] }],
    ]);
    await expect(startSiteCycle({ tenantId: TENANT, now })).resolves.toBeDefined();
  });

  it('passes when Graph returns the known label for both files', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL.toUpperCase()]);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    // With a label blocked, reads go through the label gate, still inside the chosen site.
    expect((await site.readChanges({ driveId: DRIVE })).changes.map((c) => c.id)).toEqual(['f1']);
    expect((await site.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
    tenant.graphLabels.set('f1', [LABEL]);
    expect(await site.batchCheck({ driveId: DRIVE }, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
  });

  it('writes the proof site\'s audit rows before each of its reads', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    logAuditsInCalls();
    await startSiteCycle({ tenantId: TENANT, now });
    const seq = graphCalls().filter((c) => c.method === 'AUDIT' || chosenSiteCalls().includes(c)).map((c) => (c.method === 'AUDIT' ? c.path : `${c.method} ${c.path}`));
    const driveList = seq.indexOf(`GET /sites/${CHOSEN}/drives`);
    expect(seq.indexOf(`index.label_proof site:${CHOSEN}`)).toBeGreaterThanOrEqual(0);
    expect(seq.indexOf(`index.label_proof site:${CHOSEN}`)).toBeLessThan(driveList);
    for (const item of ['proof-docx', 'proof-pdf']) {
      const row = seq.indexOf(`index.label_proof_read site:${CHOSEN}/drive:${DRIVE}/item:${item}`);
      expect(row).toBeGreaterThan(driveList);
      const reads = seq.map((e, i) => (e.includes(`/items/${item}`) ? i : -1)).filter((i) => i >= 0);
      expect(reads.length).toBe(2);
      for (const i of reads) expect(row).toBeLessThan(i);
    }
  });

  it('reads nothing from the proof site when its audit row can\'t be written', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    logAuditsInCalls((op) => op === 'index.label_proof');
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('audit-unavailable');
    expect(chosenSiteCalls()).toEqual([]);
  });

  it('reads no proof file when the file\'s audit row can\'t be written', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    logAuditsInCalls((op) => op === 'index.label_proof_read');
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('audit-unavailable');
    expect(chosenSiteCalls().filter((c) => c.path.includes('/items/'))).toEqual([]);
  });

  it('with no label blocked, no proof is needed', async () => {
    memoryTables.tables.delete('GlobalDenyList');
    memoryTables.clear();
    memoryTables.createTables([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);
    resetChosenSitesForTests();
    resetTripwireForTests();
    await asAnsweringCopy(() => setAllowedSites(TENANT, [{ id: CHOSEN, name: 'Deals' }]));
    await pick();
    await startSiteCycle({ tenantId: TENANT, now });
  });

  describe('a label blocked during a cycle that proved nothing', () => {
    async function unblockedCycle() {
      memoryTables.clear();
      memoryTables.createTables([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);
      resetChosenSitesForTests();
      resetTripwireForTests();
      await asAnsweringCopy(() => setAllowedSites(TENANT, [{ id: CHOSEN, name: 'Deals' }]));
      await pick();
      return startSiteCycle({ tenantId: TENANT, now });
    }

    it('stops a site already open before its next Graph read, for every operation', async () => {
      const cycle = await unblockedCycle();
      const site = await cycle.openSite(CHOSEN, under(CHOSEN));
      expect((await site.readChanges({ driveId: DRIVE })).changes.map((c) => c.id)).toEqual(['f1']);
      await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
      const before = graphCalls().length;
      expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('label-proof-missing');
      expect(await refusal(site.batchRead({ driveId: DRIVE }, ['f1']))).toBe('label-proof-missing');
      expect(await refusal(site.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('label-proof-missing');
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('label-proof-missing');
      expect(graphCalls().length).toBe(before);
    });

    // The check before an operation and the operation's own read of the label
    // policy are two reads; the first label is blocked between them.
    async function blockAfterCheck(op: () => Promise<unknown>): Promise<string> {
      let reads = 0;
      memoryTables.beforeList = async (table) => {
        if (table !== 'GlobalDenyList' || ++reads !== 2) return;
        memoryTables.beforeList = null;
        await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
      };
      try {
        return await refusal(op());
      } finally {
        memoryTables.beforeList = null;
      }
    }

    it.each([
      ['readChanges', (site: SiteSession) => site.readChanges({ driveId: DRIVE })],
      ['batchRead', (site: SiteSession) => site.batchRead({ driveId: DRIVE }, ['f1'])],
      ['batchCheck', (site: SiteSession) => site.batchCheck({ driveId: DRIVE }, ['f1'])],
    ])('%s refuses a label blocked between its check and its own label read, before any Graph call', async (_name, op) => {
      const cycle = await unblockedCycle();
      const site = await cycle.openSite(CHOSEN, under(CHOSEN));
      const before = graphCalls().length;
      expect(await blockAfterCheck(() => op(site))).toBe('label-proof-missing');
      expect(graphCalls().length).toBe(before);
    });

    it('refuses when the label policy can\'t be read mid-cycle', async () => {
      const cycle = await unblockedCycle();
      const site = await cycle.openSite(CHOSEN, under(CHOSEN));
      memoryTables.beforeList = (table) => {
        if (table === 'GlobalDenyList') throw new Error('storage down');
      };
      const before = graphCalls().length;
      expect(await refusal(site.batchRead({ driveId: DRIVE }, ['f1']))).toBe('record-unavailable');
      expect(graphCalls().length).toBe(before);
    });

    it('a new cycle reads again once it proves support', async () => {
      const cycle = await unblockedCycle();
      const site = await cycle.openSite(CHOSEN, under(CHOSEN));
      await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
      expect(await refusal(site.batchRead({ driveId: DRIVE }, ['f1']))).toBe('label-proof-missing');
      expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
      proofEnv();
      tenant.graphLabels.set('proof-docx', [LABEL]);
      tenant.graphLabels.set('proof-pdf', [LABEL]);
      const next = await startSiteCycle({ tenantId: TENANT, now });
      const reopened = await next.openSite(CHOSEN, under(CHOSEN));
      expect((await reopened.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
    });
  });
});

// ── Which site ──

describe('only the chosen site, and only reads', () => {
  it('refuses a site that wasn\'t chosen, before any call to it', async () => {
    tenant.granted.add(OTHER);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(OTHER, under(OTHER)))).toBe('site-not-chosen');
    expect(graphCalls().length).toBe(before);
  });

  it('refuses a site whose lifetime has run out', async () => {
    await pick(CHOSEN, '14d');
    clockMs = T0 + 15 * DAY;
    arm.fired.set(RULE_ENTRA, clockMs - DAY);
    arm.fired.set(RULE_EXCHANGE, clockMs - DAY);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('site-not-chosen');
  });

  it('refuses a chosen site taken off the allow-list, and one taken off the chosen list mid-cycle', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    await clearInConsole();
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('site-not-chosen');
    await pick();
    const repicked = await cycle.openSite(CHOSEN, under(CHOSEN));
    await asAnsweringCopy(() => setAllowedSites(TENANT, []));
    expect(await refusal(repicked.batchRead({ driveId: DRIVE }, ['f1']))).toBe('site-not-allowed');
  });

  it('refuses a site chosen under another number than the work names, before any call to it', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN) + 1))).toBe('opt-in-mismatch');
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN) - 1))).toBe('opt-in-mismatch');
    expect(await refusal(cycle.openSite(CHOSEN, Number.NaN))).toBe('opt-in-mismatch');
    expect(graphCalls().length).toBe(before);
  });

  it('a renewal while a site is open refuses every later operation of the work opened under the old number', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const stale = await cycle.openSite(CHOSEN, under(CHOSEN));
    expect((await stale.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
    // The console renews the row in place: same site, newer opt-in number.
    await pick();
    const before = graphCalls().length;
    expect(await refusal(stale.readChanges({ driveId: DRIVE }))).toBe('opt-in-mismatch');
    expect(await refusal(stale.batchRead({ driveId: DRIVE }, ['f1']))).toBe('opt-in-mismatch');
    expect(await refusal(stale.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('opt-in-mismatch');
    expect(graphCalls().length).toBe(before);
    // Work named under the new number reads, in the same cycle.
    const renewed = await cycle.openSite(CHOSEN, under(CHOSEN));
    expect((await renewed.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
  });

  it('refuses a chosen site Graph hasn\'t granted', async () => {
    tenant.granted.clear();
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('site-not-granted');
  });

  it('refuses a drive the index names that isn\'t the site\'s own', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    expect(site.driveIds).toEqual([DRIVE]);
    expect(await refusal(site.readChanges({ driveId: OTHER_DRIVE }))).toBe('drive-refused');
    expect(await refusal(site.batchCheck({ driveId: OTHER_DRIVE }, ['f1']))).toBe('drive-refused');
  });

  describe('drive discovery', () => {
    const DRIVE_2 = 'b!chosen-drive-2';
    const DRIVE_3 = 'b!chosen-drive-3';
    const pageLink = (token: string) => `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(CHOSEN)}/drives?$select=id&$skiptoken=${token}`;
    const drivePagesCalled = () => graphCalls().filter((c) => c.path === `/sites/${CHOSEN}/drives`).length;

    it('follows every page of the site\'s drive list, and reads a drive from a later page', async () => {
      tenant.drivePages = new Map<string, unknown>([
        ['', { value: [{ id: DRIVE }], '@odata.nextLink': pageLink('p2') }],
        ['p2', { value: [{ id: DRIVE_2 }], '@odata.nextLink': pageLink('p3') }],
        ['p3', { value: [{ id: DRIVE_3 }] }],
      ]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      const site = await cycle.openSite(CHOSEN, under(CHOSEN));
      expect(site.driveIds).toEqual([DRIVE, DRIVE_2, DRIVE_3]);
      expect(drivePagesCalled()).toBe(3);
      await expect(site.readChanges({ driveId: DRIVE_3 })).resolves.toBeDefined();
    });

    it('an empty page with no next link is an empty site, not a refusal', async () => {
      tenant.drivePages = new Map<string, unknown>([['', { value: [] }]]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect((await cycle.openSite(CHOSEN, under(CHOSEN))).driveIds).toEqual([]);
    });

    it.each<[string, unknown]>([
      ['no value', {}],
      ['a value that is not a list', { value: { id: DRIVE } }],
      ['a drive with no id', { value: [{ id: DRIVE }, { name: 'Documents' }] }],
      ['a null next link', { value: [{ id: DRIVE }], '@odata.nextLink': null }],
      ['an empty next link', { value: [{ id: DRIVE }], '@odata.nextLink': '' }],
      ['a next link off Graph', { value: [{ id: DRIVE }], '@odata.nextLink': `https://evil.example.com/v1.0/sites/${encodeURIComponent(CHOSEN)}/drives` }],
      ['a relative next link', { value: [{ id: DRIVE }], '@odata.nextLink': `/sites/${encodeURIComponent(CHOSEN)}/drives?$skiptoken=p2` }],
      ['a next link to beta', { value: [{ id: DRIVE }], '@odata.nextLink': `https://graph.microsoft.com/beta/sites/${encodeURIComponent(CHOSEN)}/drives` }],
    ])('refuses the site when a drive page has %s', async (_name, page) => {
      tenant.drivePages = new Map<string, unknown>([['', page]]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    });

    it('refuses a malformed later page rather than keeping the drives before it', async () => {
      tenant.drivePages = new Map<string, unknown>([
        ['', { value: [{ id: DRIVE }], '@odata.nextLink': pageLink('p2') }],
        ['p2', { value: null }],
      ]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    });

    it('refuses a next link that leads to another site\'s drives', async () => {
      tenant.granted.add(OTHER);
      tenant.drivePages = new Map<string, unknown>([
        ['', { value: [{ id: DRIVE }], '@odata.nextLink': `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(OTHER)}/drives?$skiptoken=p2` }],
      ]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      const before = graphCalls().length;
      // The link leaves the drive list, so it is refused before restrictToSite would have to.
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
      expect(graphCalls().slice(before).some((c) => c.path.includes(OTHER))).toBe(false);
    });

    it('refuses a next link that comes back a second time', async () => {
      tenant.drivePages = new Map<string, unknown>([
        ['', { value: [{ id: DRIVE }], '@odata.nextLink': pageLink('p2') }],
        ['p2', { value: [{ id: DRIVE_2 }], '@odata.nextLink': pageLink('p2') }],
      ]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
      expect(drivePagesCalled()).toBe(2);
    });

    it(`refuses a drive list longer than ${MAX_DRIVE_PAGES} pages, without asking for the page past it`, async () => {
      const pages = new Map<string, unknown>([['', { value: [{ id: 'b!d0' }], '@odata.nextLink': pageLink('p1') }]]);
      for (let i = 1; i <= MAX_DRIVE_PAGES + 5; i++) pages.set(`p${i}`, { value: [{ id: `b!d${i}` }], '@odata.nextLink': pageLink(`p${i + 1}`) });
      tenant.drivePages = pages;
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
      expect(drivePagesCalled()).toBe(MAX_DRIVE_PAGES);
    });

    it('a later page Graph fails to answer refuses the site', async () => {
      tenant.drivePages = new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': pageLink('gone') }]]);
      const cycle = await startSiteCycle({ tenantId: TENANT, now });
      expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    });
  });

  it('refuses a read when its audit row can\'t be written', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    memoryTables.beforeWrite = (table) => { if (table === 'auditLog') throw new Error('storage down'); };
    expect(await refusal(site.readChanges({ driveId: DRIVE }))).toBe('audit-unavailable');
    memoryTables.beforeWrite = null;
  });

  it('reads nothing from a site when its open row can\'t be written', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const before = chosenSiteCalls().length;
    logAuditsInCalls((op) => op === 'index.site_open');
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('audit-unavailable');
    expect(chosenSiteCalls().length).toBe(before);
  });

  it('writes the open row before listing the site\'s drives', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    logAuditsInCalls();
    await cycle.openSite(CHOSEN, under(CHOSEN));
    expect(graphCalls().slice(-2)).toEqual([
      { method: 'AUDIT', path: `index.site_open site:${CHOSEN}` },
      { method: 'GET', path: `/sites/${CHOSEN}/drives` },
    ]);
  });

  it('writes an audit row naming the site for every read', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    await site.readChanges({ driveId: DRIVE });
    const rows = memoryTables.rows('auditLog').filter((r) => String(r.operation).startsWith('index.site_'));
    expect(rows.map((r) => [r.operation, r.resource])).toEqual(expect.arrayContaining([
      ['index.site_open', `site:${CHOSEN}`],
      ['index.site_changes', `site:${CHOSEN}/drive:${DRIVE}`],
    ]));
  });
});

describe('the site\'s drive list is read in full', () => {
  const page = (token: string) => `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(CHOSEN)}/drives?$skiptoken=${token}`;

  it('follows every next link, so a library on a later page is indexed', async () => {
    tenant.drivePages = new Map<string, unknown>([
      ['', { value: [{ id: DRIVE }], '@odata.nextLink': page('2') }],
      ['2', { value: [{ id: 'drive-later' }], '@odata.nextLink': page('3') }],
      ['3', { value: [{ id: 'drive-last' }] }],
    ]);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const site = await cycle.openSite(CHOSEN, under(CHOSEN));
    expect(site.driveIds).toEqual([DRIVE, 'drive-later', 'drive-last']);
    expect(tenant.calls.filter((c) => c.path === `/sites/${CHOSEN}/drives`)).toHaveLength(3);
    expect((await site.readChanges({ driveId: 'drive-last' })).changes.map((c) => c.id)).toEqual(['f1']);
  });

  it.each([
    ['a page without a value list', new Map<string, unknown>([['', { '@odata.context': 'x' }]])],
    ['a later page without a value list', new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': page('2') }], ['2', {}]])],
    ['a value that is not a list', new Map<string, unknown>([['', { value: { id: DRIVE } }]])],
    ['a drive without an id', new Map<string, unknown>([['', { value: [{ id: DRIVE }, { name: 'x' }] }]])],
    ['a next link that is not a string', new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': 7 }]])],
    ['a next link off Graph v1.0', new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': `https://graph.microsoft.com/beta/sites/${CHOSEN}/drives?$skiptoken=2` }]])],
    ['a next link that leaves the drive list', new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': `https://graph.microsoft.com/v1.0/sites/${encodeURIComponent(CHOSEN)}?$skiptoken=2` }]])],
    ['a next link that repeats a page', new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': page('2') }], ['2', { value: [], '@odata.nextLink': page('2') }]])],
  ])('refuses the site on %s', async (_name, pages) => {
    tenant.drivePages = pages;
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
  });

  it('refuses the site when the walk runs out of pages, without reading past it', async () => {
    tenant.drivePages = new Map<string, unknown>([['', { value: [{ id: DRIVE }], '@odata.nextLink': page('1') }]]);
    for (let i = 1; i <= 60; i++) tenant.drivePages.set(String(i), { value: [{ id: `d${i}` }], '@odata.nextLink': page(String(i + 1)) });
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    expect(tenant.calls.filter((c) => c.path === `/sites/${CHOSEN}/drives`)).toHaveLength(50);
  });
});

describe('the site identity\'s Graph client', () => {
  const drives = new Set([DRIVE]);
  const client = () => restrictToSite(fakeGraph(), CHOSEN, drives);
  const enc = encodeURIComponent;

  it.each([
    `/sites/${enc(OTHER)}`,
    `/sites/${enc(OTHER)}/drives/${enc(DRIVE)}/items/f1`,
    `/drives/${enc(OTHER_DRIVE)}/items/f1`,
    `/drives/${enc(OTHER_DRIVE)}/root/delta`,
    `/users/${MAILBOX_USER}/messages`,
    `/users/${ONEDRIVE_USER}/drive`,
    '/me/drive',
    '/sites?search=*',
    '/sites/getAllSites',
    '/search/query',
    '/$batch',
    `/sites/${enc(CHOSEN)}/permissions`,
    `/sites/${enc(CHOSEN)}/lists`,
    `/drives/${enc(DRIVE)}/items/f1/children`,
    `/drives/${enc(DRIVE)}/items/f1/permissions`,
    `/drives/${enc(DRIVE)}/items/f1/listItem/versions`,
    `/sites/${enc(CHOSEN)}/drives/${enc(DRIVE)}/items/f1/listItem/fields`,
    `/drives/${enc(DRIVE)}/items/f1/..%2F..%2Fother`,
    `https://graph.microsoft.com/beta/drives/${enc(DRIVE)}/items/f1`,
    `https://evil.example.com/v1.0/drives/${enc(DRIVE)}/items/f1`,
    `//graph.microsoft.com/v1.0/drives/${enc(DRIVE)}/items/f1`,
  ])('refuses %s before it is sent', (path) => {
    expect(() => client().api(path)).toThrow(SiteRefused);
  });

  it.each(['post', 'put', 'patch', 'update', 'delete', 'del', 'create', 'putStream'])('refuses %s on the chosen site\'s own files', async (method) => {
    const req = client().api(`/drives/${enc(DRIVE)}/items/f1`) as unknown as Record<string, (...a: unknown[]) => unknown>;
    expect(() => req[method]({ name: 'x' })).toThrow(/read-only|only reads/);
    expect(graphCalls()).toEqual([]);
  });

  it('refuses every write on the label action but the bodiless label read itself', async () => {
    const req = client().api(`/drives/${enc(DRIVE)}/items/f1/extractSensitivityLabels`) as unknown as Record<string, (...a: unknown[]) => unknown>;
    for (const m of ['put', 'patch', 'delete']) expect(() => req[m]({})).toThrow(SiteRefused);
    expect(() => req.post({ labels: [] })).toThrow(SiteRefused);
    await expect(req.post(undefined)).resolves.toEqual({ labels: [] });
  });

  it('allows reads of the chosen site\'s own files and Graph\'s delta links for its drives', async () => {
    await client().api(`/sites/${enc(CHOSEN)}/drives`).get();
    await client().api(`/drives/${enc(DRIVE)}/items/f1`).get();
    await client().api(`/sites/${enc(CHOSEN)}/drives/${enc(DRIVE)}/items/f1`).get();
    await client().api(`https://graph.microsoft.com/v1.0/drives/${enc(DRIVE)}/root/delta?token=1`).get();
  });

  it('builds a read of a file\'s own list item, for the library columns named for tags', () => {
    expect(() => client().api(`/sites/${enc(CHOSEN)}/drives/${enc(DRIVE)}/items/f1/listItem`)).not.toThrow();
    expect(() => client().api(`/drives/${enc(DRIVE)}/items/f1/listItem`)).not.toThrow();
  });
});

// ── The chosen list is the console's ──

describe('the chosen list is the one the search index console keeps', () => {
  it('reads every site the console picked, with the console\'s expiry', async () => {
    await pick(OTHER, 'always');
    const fromConsole = await asAnsweringCopy(() => listConsoleChosenSites(TENANT));
    const read = await listChosenSites(TENANT);
    expect(read).toEqual(fromConsole);
    expect(read.map((s) => s.siteId).sort()).toEqual([CHOSEN, OTHER].sort());
    expect(read.find((s) => s.siteId === OTHER)).toMatchObject({ name: 'Other', lifetime: 'always', expiresAt: null });
    tenant.granted.add(OTHER);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    await expect(cycle.openSite(OTHER, under(OTHER))).resolves.toBeDefined();
  });

  it('a site cleared in the console is not read, and nothing of it is left behind', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    await clearInConsole();
    expect(memoryTables.rows('IndexChosenSites')).toEqual([]);
    expect(await listChosenSites(TENANT)).toEqual([]);
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('site-not-chosen');
    expect(graphCalls().length).toBe(before);
  });

  it('a firm-wide clear in the console stops every site', async () => {
    await pick(OTHER);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    await clearInConsole(null);
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('site-not-chosen');
    expect(await refusal(cycle.openSite(OTHER, under(OTHER)))).toBe('site-not-chosen');
  });

  it('a row in any other shape chooses nothing, here or in the console', async () => {
    await clearInConsole();
    // The shape an earlier build of this feature wrote: a SHA-256 key, chosenAt and chosenBy.
    const sha = createHash('sha256').update(CHOSEN).digest('hex');
    memoryTables.table('IndexChosenSites').set(`${TENANT}\u0000${sha}`, {
      partitionKey: TENANT, rowKey: sha, siteId: CHOSEN, name: 'Deals', lifetime: '90d', chosenAt: new Date(T0).toISOString(), chosenBy: 'a',
    } as never);
    expect(await listChosenSites(TENANT)).toEqual([]);
    expect(await asAnsweringCopy(() => listConsoleChosenSites(TENANT))).toEqual([]);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('site-not-chosen');
  });

  it('a row moved under another site\'s key chooses nothing, so a per-site clear leaves nothing readable', async () => {
    const row = memoryTables.rows('IndexChosenSites')[0];
    const otherKey = Buffer.from(OTHER, 'utf8').toString('base64url');
    memoryTables.table('IndexChosenSites').set(`${row.partitionKey}\u0000${otherKey}`, { ...row, rowKey: otherKey });
    await clearInConsole();
    expect(memoryTables.rows('IndexChosenSites').length).toBe(1);
    expect(await listChosenSites(TENANT)).toEqual([]);
    expect(await asAnsweringCopy(() => listConsoleChosenSites(TENANT))).toEqual([]);
  });

  it('a row edited to name another site chooses nothing', async () => {
    const row = memoryTables.rows('IndexChosenSites')[0];
    memoryTables.table('IndexChosenSites').set(`${row.partitionKey}\u0000${row.rowKey}`, { ...row, siteId: OTHER });
    expect(await listChosenSites(TENANT)).toEqual([]);
  });

  it('with index grants off no site is chosen, and the sync copy reads none', async () => {
    delete process.env[INDEX_GRANTS_ENV];
    expect(await refusal(listChosenSites(TENANT))).toBe('disabled');
  });

  it('the sync copy writes nothing to the chosen list', () => {
    expect(SYNC_READ_TABLES).toContain('IndexChosenSites');
    expect(SYNC_READ_WRITE_TABLES).not.toContain('IndexChosenSites');
  });
});

describe('a clear waiting for the index holds the site', () => {
  /**
   * Ask for a rebuild the way the console does (indexConsole/requests.ts): the
   * hold, then the kept request. No index is configured here, so the request
   * stays waiting, unrecorded, and its hold stays open.
   */
  async function rebuildWaiting(target: { kind: 'site'; site: string } | { kind: 'firm' }): Promise<string> {
    const view = await asAnsweringCopy(() => requestClear({ tenantId: TENANT, kind: 'rebuild', target, requestedBy: { kind: 'administrator', id: 'admin@fabrikam.com' }, now: clockMs }));
    expect(view.state).toBe('not_cleared_yet');
    return view.requestId;
  }

  it('reads nothing from a site while its rebuild waits: the open and every operation are held, the row is kept, and reads resume once recorded', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const open = await cycle.openSite(CHOSEN, under(CHOSEN));
    const requestId = await rebuildWaiting({ kind: 'site', site: CHOSEN });
    const before = chosenSiteCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('held');
    expect(await refusal(open.readChanges({ driveId: DRIVE }))).toBe('held');
    expect(await refusal(open.batchRead({ driveId: DRIVE }, ['f1']))).toBe('held');
    expect(await refusal(open.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('held');
    expect(chosenSiteCalls().length).toBe(before);
    // A rebuild keeps the site chosen; the hold is all that stops it.
    expect((await listChosenSites(TENANT)).map((c) => c.siteId)).toContain(CHOSEN);

    // The hold covers that site only.
    tenant.granted.add(OTHER);
    await pick(OTHER);
    await cycle.openSite(OTHER, under(OTHER));

    // The index records the clear and the console releases the hold.
    await asAnsweringCopy(() => releaseHold(TENANT, requestId, clockMs));
    expect((await open.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
  });

  it('a firm-wide rebuild waiting for the index holds every site', async () => {
    tenant.granted.add(OTHER);
    await pick(OTHER);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const open = await cycle.openSite(CHOSEN, under(CHOSEN));
    await rebuildWaiting({ kind: 'firm' });
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('held');
    expect(await refusal(cycle.openSite(OTHER, under(OTHER)))).toBe('held');
    expect(await refusal(open.readChanges({ driveId: DRIVE }))).toBe('held');
    expect(graphCalls().length).toBe(before);
  });

  it('a hold this build can\'t read holds every site', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    await asAnsweringCopy(() => writeHold(TENANT, 'req-0123456789abcdef', { kind: 'library', site: CHOSEN } as never, clockMs));
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('held');
    expect(graphCalls().length).toBe(before);
  });

  it('refuses the site when the holds can\'t be read, before any call to it', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const open = await cycle.openSite(CHOSEN, under(CHOSEN));
    memoryTables.beforeList = (t) => {
      if (t === 'IndexGrantStops') throw new Error('storage down');
    };
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    expect(await refusal(open.batchRead({ driveId: DRIVE }, ['f1']))).toBe('record-unavailable');
    expect(graphCalls().length).toBe(before);
  });

  it('a rebuild of the proof site holds the label proof', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
    await rebuildWaiting({ kind: 'site', site: CHOSEN });
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('label-proof-missing');
    expect(chosenSiteCalls()).toEqual([]);
  });
});

describe('an administrator\'s suspend stops every site read', () => {
  const suspend = (on: boolean) => asAnsweringCopy(() => writeSuspend(TENANT, on, 'admin@fabrikam.com', clockMs));

  it('refuses the open and every operation of an open site with no Graph read, keeps the row, and reads again after Resume', async () => {
    tenant.granted.add(OTHER);
    await pick(OTHER);
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const open = await cycle.openSite(CHOSEN, under(CHOSEN));
    await suspend(true);
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('suspended');
    expect(await refusal(cycle.openSite(OTHER, under(OTHER)))).toBe('suspended');
    expect(await refusal(open.readChanges({ driveId: DRIVE }))).toBe('suspended');
    expect(await refusal(open.batchRead({ driveId: DRIVE }, ['f1']))).toBe('suspended');
    expect(await refusal(open.batchCheck({ driveId: DRIVE }, ['f1']))).toBe('suspended');
    expect(graphCalls().length).toBe(before);
    // Suspend keeps the choice.
    expect((await listChosenSites(TENANT)).map((c) => c.siteId)).toEqual(expect.arrayContaining([CHOSEN, OTHER]));

    // Resume: the same session reads again, and the site opens without being chosen again.
    await suspend(false);
    expect((await open.batchRead({ driveId: DRIVE }, ['f1']))[0]).toMatchObject({ outcome: 'changed' });
    await cycle.openSite(CHOSEN, under(CHOSEN));
  });

  it('starts no cycle while suspended, before the tripwire or any site is read', async () => {
    await suspend(true);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('suspended');
    expect(graphCalls()).toEqual([]);
    await suspend(false);
    await (await startSiteCycle({ tenantId: TENANT, now })).openSite(CHOSEN, under(CHOSEN));
  });

  it('a switch row this build can\'t read counts as suspended', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    const open = await cycle.openSite(CHOSEN, under(CHOSEN));
    await asAnsweringCopy(() => getTableClient('IndexGrantStops').createEntity({ partitionKey: controlTarget(TENANT), rowKey: `suspend_${String(clockMs).padStart(15, '0')}_0123456789abcdef`, suspended: 'perhaps' }));
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('suspended');
    expect(await refusal(open.batchRead({ driveId: DRIVE }, ['f1']))).toBe('suspended');
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('suspended');
    expect(graphCalls().length).toBe(before);
  });

  it('refuses when the switch can\'t be read, before any call to the site', async () => {
    const cycle = await startSiteCycle({ tenantId: TENANT, now });
    memoryTables.beforeList = (t) => {
      if (t === 'IndexGrantStops') throw new Error('storage down');
    };
    const before = graphCalls().length;
    expect(await refusal(cycle.openSite(CHOSEN, under(CHOSEN)))).toBe('record-unavailable');
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('record-unavailable');
    expect(graphCalls().length).toBe(before);
  });

  it('the label proof reads nothing from the proof site while suspended', async () => {
    proofEnv();
    tenant.graphLabels.set('proof-docx', [LABEL]);
    tenant.graphLabels.set('proof-pdf', [LABEL]);
    await asAnsweringCopy(() => addGlobalDenyEntry(TENANT, 'label', LABEL, 'admin@fabrikam.com'));
    await suspend(true);
    expect(await refusal(startSiteCycle({ tenantId: TENANT, now }))).toBe('suspended');
    expect(chosenSiteCalls()).toEqual([]);
    await suspend(false);
    await startSiteCycle({ tenantId: TENANT, now });
    expect(chosenSiteCalls().length).toBeGreaterThan(0);
  });
});

describe('the sync loop reads a chosen site through the cycle', () => {
  /** A site's work, from due to the last write, against an index that takes everything. */
  async function siteWork(cycles: SiteCycles, optInRecord: number): Promise<{ result: unknown; calls: Array<{ call: string; body: Record<string, unknown> }> }> {
    const calls: Array<{ call: string; body: Record<string, unknown> }> = [];
    const writer = new WriterClient(async (call, body) => {
      calls.push({ call, body: body as Record<string, unknown> });
      const b = body as Record<string, unknown>;
      const answer = call === 'sources' ? { part: b.part } : call === 'write' ? { written: (b.items as unknown[]).length, removed: 0 } : {};
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, ...answer };
    });
    const deps: SyncDeps = {
      writer,
      openGrant: () => Promise.reject(new Error('a site work opened a grant')),
      openSite: (siteId, n, until) => cycles.open(siteId, n, until),
      noteSucceeded: async () => undefined,
      recordIndexStop: async () => undefined,
      policyRevision: async () => 1,
      endedOwners: async () => [],
      readSwitch: async () => 'running',
      claimFullWalk: async () => 'allowed',
      readTags: async () => ({ kind: 'off' }),
      enabled: () => true,
      now,
      sleep: async () => true,
      stopped: () => false,
    };
    const work = { partition: { kind: 'site' as const, site: CHOSEN }, epoch: 1, optInRecord, cursors: [], check: [], pinned: null, presenceCheck: false, lease: 'lease', heldUntil: new Date(clockMs + 600_000).toISOString() };
    return { result: await processWork(work, deps, newTagState()), calls };
  }

  it('sends the chosen site\'s drives and its files, touching only the sync copy\'s tables and writing only the read-write ones', async () => {
    const touched = new Set<string>();
    const written = new Set<string>();
    memoryTables.beforeGet = (t) => void touched.add(t);
    memoryTables.beforeList = (t) => void touched.add(t);
    memoryTables.beforeWrite = (t) => {
      touched.add(t);
      written.add(t);
    };
    const { result, calls } = await siteWork(new SiteCycles(productionSiteDeps(now)), optInNumber);
    expect(result).toMatchObject({ outcome: 'done' });
    expect(calls.find((c) => c.call === 'sources')?.body.sources).toEqual(expect.arrayContaining([{ kind: 'drive', driveId: DRIVE }]));
    expect(calls.filter((c) => c.call === 'write').map((c) => c.body.source)).toContainEqual({ kind: 'drive', driveId: DRIVE });

    const listed = [...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES] as string[];
    expect([...touched].filter((t) => !listed.includes(t))).toEqual([]);
    expect([...written].filter((t) => !(SYNC_READ_WRITE_TABLES as readonly string[]).includes(t))).toEqual([]);
    for (const t of ['mcpSessions', 'mcpMsalCache', 'mcpInstallNonces']) expect(touched).not.toContain(t);
    expect(written).toContain('IndexSiteTripwire');
    expect(written).toContain('auditLog');
  });

  it('reads nothing from a site chosen under another number than the index named', async () => {
    const before = chosenSiteCalls().length;
    const { result, calls } = await siteWork(new SiteCycles(productionSiteDeps(now)), optInNumber + 1);
    expect(result).toEqual({ outcome: 'not_read', why: 'site:opt-in-mismatch' });
    expect(calls).toEqual([]);
    expect(chosenSiteCalls().length).toBe(before);
  });

  it('reads nothing once the tripwire opens something', async () => {
    tenant.opens.add('site');
    const { result, calls } = await siteWork(new SiteCycles(productionSiteDeps(now)), optInNumber);
    expect(result).toEqual({ outcome: 'not_read', why: 'site:tripped' });
    expect(calls).toEqual([]);
    expect(chosenSiteCalls()).toEqual([]);
  });

  it('reads nothing from a site while its rebuild waits for the index, and keeps the cycle', async () => {
    const production = productionSiteDeps(now);
    let started = 0;
    const cycles = new SiteCycles({ ...production, startCycle: () => (started++, production.startCycle()) });
    const view = await asAnsweringCopy(() => requestClear({ tenantId: TENANT, kind: 'rebuild', target: { kind: 'site', site: CHOSEN }, requestedBy: { kind: 'administrator', id: 'admin@fabrikam.com' }, now: clockMs }));
    expect(view.state).toBe('not_cleared_yet');
    const before = chosenSiteCalls().length;
    const { result, calls } = await siteWork(cycles, optInNumber);
    expect(result).toEqual({ outcome: 'not_read', why: 'site:held' });
    expect(calls).toEqual([]);
    expect(chosenSiteCalls().length).toBe(before);
    // Once the index has recorded it, the same cycle reads the site.
    await asAnsweringCopy(() => releaseHold(TENANT, view.requestId, clockMs));
    expect((await siteWork(cycles, optInNumber)).result).toMatchObject({ outcome: 'done' });
    expect(started).toBe(1);
  });

  it('reads nothing while suspended, sends nothing to the index, keeps the cycle and leaves the tripwire alone', async () => {
    const production = productionSiteDeps(now);
    let started = 0;
    const cycles = new SiteCycles({ ...production, startCycle: () => (started++, production.startCycle()) });
    expect((await siteWork(cycles, optInNumber)).result).toMatchObject({ outcome: 'done' });
    await asAnsweringCopy(() => writeSuspend(TENANT, true, 'admin@fabrikam.com', clockMs));
    const before = chosenSiteCalls().length;
    const { result, calls } = await siteWork(cycles, optInNumber);
    expect(result).toEqual({ outcome: 'not_read', why: 'site:suspended' });
    expect(calls).toEqual([]);
    expect(chosenSiteCalls().length).toBe(before);
    expect(memoryTables.rows('IndexSiteTripwire').some((r) => (r as { tripped?: unknown }).tripped === 'true')).toBe(false);
    await asAnsweringCopy(() => writeSuspend(TENANT, false, 'admin@fabrikam.com', clockMs));
    expect((await siteWork(cycles, optInNumber)).result).toMatchObject({ outcome: 'done' });
    expect(started).toBe(1);
  });

  it('a cycle refused as suspended starts at the next work after Resume, not after the retry wait', async () => {
    await asAnsweringCopy(() => writeSuspend(TENANT, true, 'admin@fabrikam.com', clockMs));
    const cycles = new SiteCycles(productionSiteDeps(now));
    const { result, calls } = await siteWork(cycles, optInNumber);
    expect(result).toEqual({ outcome: 'not_read', why: 'site:suspended' });
    expect(calls).toEqual([]);
    expect(graphCalls()).toEqual([]);
    await asAnsweringCopy(() => writeSuspend(TENANT, false, 'admin@fabrikam.com', clockMs));
    expect((await siteWork(cycles, optInNumber)).result).toMatchObject({ outcome: 'done' });
  });
});
