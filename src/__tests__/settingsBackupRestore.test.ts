/**
 * Settings backup and point-in-time restore, end to end against the real
 * settings services over an in-memory Table Storage (fixtures/memoryTables.ts).
 *
 * The two cases the feature is done on:
 *   - settings changed several times, every table wiped, restored to a chosen
 *     time: the settings come back exactly as they were then;
 *   - an agent key revoked after the snapshot stays revoked after a restore,
 *     and its signed-out session stays gone.
 * Plus the change hook, the hourly check across replicas, loosening, the
 * refusals, a restore stopped part way, and the restore command.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';
import { mkdtempSync, readdirSync, readFileSync, writeFileSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';
process.env.AZURE_TENANT_ID = 'tenant-a';
process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');

import { memoryTables } from './fixtures/memoryTables';
import { addGlobalDenyEntry, addUserDenyEntry, agentKeyDenySubject, listGlobalDenyEntries, removeGlobalDenyEntry } from '../services/denyList.js';
import { getEnabledServices, setAllowedSites, setEnabledServices, setReadOnlyServices } from '../services/serviceSettings.js';
import { setUserServiceOverrides } from '../services/userServiceOverrides.js';
import { setMailConfig } from '../services/userMailConfig.js';
import { setEmailOutputModePolicy, setUserEmailSettings } from '../services/userEmailSettings.js';
import { getOutboundPolicy, setOutboundPolicy } from '../services/outboundPolicy.js';
import {
  createAgentKey,
  generateAgentKeyId,
  generateAgentKeyToken,
  loadAgentKeyByToken,
  markAgentKeyRevoked,
  setTenantAgentKeyPolicy,
} from '../services/agentKeys.js';
import { canonicalJson, parseSnapshot, readSettingsTables, SNAPSHOT_TABLES } from '../services/settingsSnapshot.js';
import type { SnapshotTables } from '../services/settingsSnapshot.js';
import { MemorySnapshotStore, listSnapshotRefs, setSnapshotStoreForTests } from '../services/settingsSnapshotStore.js';
import {
  BACKUP_ALERT_MARKER,
  flushSettingsBackup,
  maybeSnapshotSettings,
  resetSettingsBackupStateForTests,
  runSnapshotCheck,
  settingsBackupStatus,
  SNAPSHOT_INTERVAL_MS,
} from '../services/settingsBackup.js';
import { applyRestore, diffSettings, findSnapshotAt, planRestore, RestoreRefused } from '../services/settingsRestore.js';
import type { RestoreActor } from '../services/settingsRestore.js';
import { runRestoreCommand } from '../cli/restoreSettings.js';

const TENANT = 'tenant-a';
const ALICE = '11111111-1111-1111-1111-111111111111';
const BOB = '22222222-2222-2222-2222-222222222222';
const ACTOR: RestoreActor = { tenantId: TENANT, userId: 'admin', userEmail: 'admin@fabrikam.com', source: 'http' };
const T0 = Date.parse('2026-03-02T09:00:00.000Z');
const MIN = 60 * 1000;

let store: MemorySnapshotStore;

// Only Date is faked: promises, timers and I/O run as normal.
function setNow(ms: number): void {
  jest.setSystemTime(ms);
}

beforeAll(() => {
  jest.useFakeTimers({
    now: T0,
    doNotFake: ['nextTick', 'setImmediate', 'clearImmediate', 'setTimeout', 'clearTimeout', 'setInterval', 'clearInterval', 'queueMicrotask', 'hrtime', 'performance'],
  });
});

afterAll(() => {
  jest.useRealTimers();
});

beforeEach(() => {
  memoryTables.clear();
  memoryTables.beforeWrite = null;
  store = new MemorySnapshotStore();
  setSnapshotStoreForTests(store);
  resetSettingsBackupStateForTests();
  setNow(T0);
  jest.spyOn(console, 'log').mockImplementation(() => undefined);
});

afterEach(() => {
  jest.restoreAllMocks();
  setSnapshotStoreForTests(undefined);
});

/** Every row of every settings table, without etag or timestamp. */
async function settings(): Promise<SnapshotTables> {
  return readSettingsTables();
}

async function firstRoundOfChanges(): Promise<void> {
  await setEnabledServices(TENANT, ['mail', 'sharepoint', 'calendar']);
  await setReadOnlyServices(TENANT, ['calendar']);
  await setAllowedSites(TENANT, [{ id: 'site-1', name: 'Finance' }]);
  await addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin', 'board mail', 'Admin');
  await addGlobalDenyEntry(TENANT, 'label', '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0', 'admin');
  await addUserDenyEntry(ALICE, 'sharepoint', '/sites/hr/Private', 'Alice');
  await setUserServiceOverrides(TENANT, ALICE, ['calendar']);
  await setMailConfig(TENANT, BOB, { disable_mail_indexing: true }, 'admin');
  await setUserEmailSettings(TENANT, ALICE, { emailOutputMode: 'send' });
  await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, true, 'admin');
  await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block', calendarInvites: 'internal' }, 'admin');
  await setOutboundPolicy(TENANT, { scope: 'user', userId: BOB }, { eventResponses: 'block' }, 'admin');
  await setTenantAgentKeyPolicy(TENANT, { allowKeys: true, disabledServices: ['teams'], readOnlyServices: ['mail'], maxKeyLifetimeDays: 30, ownersMayWiden: false });
  await flushSettingsBackup();
}

async function secondRoundOfChanges(): Promise<void> {
  await removeGlobalDenyEntry(TENANT, 'mail', 'Finance');
  await setEnabledServices(TENANT, ['mail', 'sharepoint', 'calendar', 'teams']);
  await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, false, 'admin');
  await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'allow' }, 'admin');
  await setUserServiceOverrides(TENANT, ALICE, []);
  await addGlobalDenyEntry(TENANT, 'sharepoint', '/sites/legal', 'admin');
  await flushSettingsBackup();
}

async function thirdRoundOfChanges(): Promise<void> {
  await setMailConfig(TENANT, BOB, { disable_mail_indexing: false }, 'admin');
  await setAllowedSites(TENANT, []);
  await setReadOnlyServices(TENANT, []);
  await flushSettingsBackup();
}

describe('point-in-time restore', () => {
  it('changes settings several times, wipes the tables, restores to a chosen time and gets the exact settings back', async () => {
    setNow(T0);
    await firstRoundOfChanges();
    const atFirst = await settings();

    setNow(T0 + 30 * MIN);
    await secondRoundOfChanges();
    const atSecond = await settings();

    setNow(T0 + 60 * MIN);
    await thirdRoundOfChanges();

    // Change snapshots at each round; a burst of changes shares one taken after all of them.
    const times = new Set((await listSnapshotRefs(store)).filter((r) => r.reason === 'change').map((r) => r.takenAt));
    expect([...times].sort()).toEqual([T0, T0 + 30 * MIN, T0 + 60 * MIN].map((t) => new Date(t).toISOString()));

    memoryTables.clear();
    expect(canonicalJson(await settings())).toBe(canonicalJson(Object.fromEntries(SNAPSHOT_TABLES.map((t) => [t, []]))));

    setNow(T0 + 90 * MIN);
    const chosen = await findSnapshotAt(store, new Date(T0 + 10 * MIN));
    expect(chosen).not.toBeNull();
    const result = await applyRestore(chosen!.snapshot, { name: chosen!.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(result.applied).toBeGreaterThan(0);
    expect(canonicalJson(await settings())).toBe(canonicalJson(atFirst));

    // The services read the restored rows the way they wrote them.
    expect(await getEnabledServices(TENANT)).toEqual(['mail', 'sharepoint', 'calendar']);
    expect((await listGlobalDenyEntries(TENANT, 'mail')).map((e) => e.path)).toEqual(['Finance']);
    expect(await getOutboundPolicy(TENANT, { scope: 'tenant' })).toMatchObject({ teamsMessages: 'block', calendarInvites: 'internal' });

    // A second restore, to a later time, moves forward again just as exactly.
    const later = await findSnapshotAt(store, new Date(T0 + 45 * MIN));
    await applyRestore(later!.snapshot, { name: later!.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(atSecond));

    // Running the same restore again changes nothing.
    expect((await planRestore(later!.snapshot, later!.ref.name)).changes).toEqual([]);
  });

  it('snapshots the current state first and audits the restore', async () => {
    await firstRoundOfChanges();
    const target = await findSnapshotAt(store, new Date(T0));
    setNow(T0 + 5 * MIN);
    await setEnabledServices(TENANT, ['mail']);
    await flushSettingsBackup();
    const before = await settings();

    setNow(T0 + 10 * MIN);
    const result = await applyRestore(target!.snapshot, { name: target!.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    const pre = parseSnapshot(await store.get(result.preRestoreSnapshot));
    expect(pre.reason).toBe('pre-restore');
    expect(canonicalJson(pre.tables)).toBe(canonicalJson(before));
    expect(result.postRestoreSnapshot).toMatch(/_restore_/);

    await new Promise((r) => setImmediate(r));
    const audit = memoryTables.rows('auditLog').filter((r) => r.operation === 'policy.settings.restore');
    expect(audit.map((r) => String(r.reason))).toEqual(expect.arrayContaining([
      expect.stringMatching(/^restore started/),
      expect.stringMatching(/^restore completed/),
    ]));
    expect(audit.every((r) => r.userEmail === 'admin@fabrikam.com')).toBe(true);
  });

  it('leaves sessions, the MSAL cache, install nonces and agent keys out of every snapshot', async () => {
    await firstRoundOfChanges();
    const snap = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
    expect(Object.keys(snap.tables).sort()).toEqual([...SNAPSHOT_TABLES].sort());
    const text = canonicalJson(snap);
    for (const table of ['mcpSessions', 'mcpMsalCache', 'mcpInstallNonces', 'agentKeys', 'auditLog', 'settingsBackupState']) {
      expect(text).not.toContain(table);
    }
    expect(snap.schemaVersion).toBe(1);
    expect(snap.checksum).toMatch(/^sha256:[0-9a-f]{64}$/);
  });
});

describe('agent keys and sessions across a restore', () => {
  it('a key revoked after the snapshot stays revoked, and its session stays signed out', async () => {
    const token = generateAgentKeyToken();
    const sessionKey = 'session-row-for-key';
    await memoryTables.tables.set('mcpSessions', new Map());
    const sessions = memoryTables.tables.get('mcpSessions')!;
    sessions.set(`session\u0000${sessionKey}`, { partitionKey: 'session', rowKey: sessionKey, userId: ALICE });
    const record = await createAgentKey(token, generateAgentKeyId(), {
      tenantId: TENANT, userId: ALICE, userEmail: 'alice@fabrikam.com', label: 'nightly',
      sessionStorageKey: sessionKey, policy: { services: ['mail'], readOnlyServices: [], allowedSites: [] },
      expiresAt: T0 + 30 * 24 * 60 * MIN,
    });
    // The key's own deny entry lives in a settings table and is part of the snapshot.
    await addUserDenyEntry(agentKeyDenySubject(record.keyId), 'mail', 'Payroll', 'Alice');
    await setTenantAgentKeyPolicy(TENANT, { allowKeys: true, disabledServices: [], readOnlyServices: [], maxKeyLifetimeDays: 90, ownersMayWiden: true });
    await flushSettingsBackup();
    const snapshotTime = new Date();

    setNow(T0 + 15 * MIN);
    const live = await loadAgentKeyByToken(token);
    await markAgentKeyRevoked(live!, ALICE);
    sessions.delete(`session\u0000${sessionKey}`);
    await setTenantAgentKeyPolicy(TENANT, { allowKeys: false, disabledServices: [], readOnlyServices: [], maxKeyLifetimeDays: 90, ownersMayWiden: true });
    await flushSettingsBackup();

    setNow(T0 + 30 * MIN);
    const chosen = await findSnapshotAt(store, snapshotTime);
    const plan = await planRestore(chosen!.snapshot, chosen!.ref.name);
    expect(plan.changes.filter((c) => c.loosens).map((c) => c.summary)).toEqual(['Tenant agent key policy: allows agent keys again']);
    await applyRestore(chosen!.snapshot, { name: chosen!.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });

    const after = await loadAgentKeyByToken(token);
    expect(after?.revokedAt).toBeGreaterThan(0);
    expect(after?.revokedBy).toBe(ALICE);
    expect(sessions.has(`session\u0000${sessionKey}`)).toBe(false);
    expect(memoryTables.rows('agentKeys')).toHaveLength(1);
  });
});

describe('backup on change', () => {
  it('a failed snapshot neither blocks nor undoes the change, raises the alert, and is caught up later', async () => {
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    const put = jest.spyOn(store, 'put').mockRejectedValueOnce(new Error('storage down'));

    await expect(setEnabledServices(TENANT, ['mail', 'calendar'])).resolves.toBeUndefined();
    await flushSettingsBackup();
    expect(await getEnabledServices(TENANT)).toEqual(['mail', 'calendar']);
    expect(errors.mock.calls.some((c) => String(c[0]).includes(BACKUP_ALERT_MARKER))).toBe(true);
    await new Promise((r) => setImmediate(r));
    expect(memoryTables.rows('auditLog').some((r) => r.operation === 'settings.backup' && r.result === 'denied')).toBe(true);
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(true);

    put.mockRestore();
    setNow(T0 + 1000);
    expect(await runSnapshotCheck(store, 'periodic')).toMatch(/_catch-up_/);
    const status = await settingsBackupStatus();
    expect(status.changeWithoutSnapshot).toBe(false);
    expect(status.lastSnapshot?.ageSeconds).toBe(0);
  });

  it('coalesces a burst of changes and still captures the last one', async () => {
    for (const s of [['mail'], ['mail', 'teams'], ['mail', 'teams', 'planner']]) void setEnabledServices(TENANT, s);
    await new Promise((r) => setImmediate(r));
    await flushSettingsBackup();
    await flushSettingsBackup();
    const latest = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
    expect(latest.tables.serviceSettings.find((r) => r.rowKey === 'enabledServices')?.properties.services).toBe(JSON.stringify(['mail', 'teams', 'planner']));
  });
});

describe('startup and hourly snapshots', () => {
  it('takes one at startup and then at most one an hour across replicas', async () => {
    await setEnabledServices(TENANT, ['mail']);
    await flushSettingsBackup();
    const count = async () => (await listSnapshotRefs(store)).length;
    expect(await count()).toBe(1);

    maybeSnapshotSettings(T0);
    await flushSettingsBackup();
    expect((await listSnapshotRefs(store))[0].reason).toBe('startup');

    // Another replica's hourly check, minutes later, finds a fresh snapshot and writes nothing.
    setNow(T0 + 20 * MIN);
    expect(await runSnapshotCheck(store, 'periodic')).toBeNull();
    // Same process within the hour: not even a check.
    maybeSnapshotSettings(T0 + 20 * MIN);
    await flushSettingsBackup();
    expect(await count()).toBe(2);

    setNow(T0 + SNAPSHOT_INTERVAL_MS + MIN);
    maybeSnapshotSettings(T0 + SNAPSHOT_INTERVAL_MS + MIN);
    await flushSettingsBackup();
    expect(await count()).toBe(3);
    expect((await listSnapshotRefs(store))[0].reason).toBe('periodic');
  });

  it('notices an edit made directly in storage at the next hourly snapshot', async () => {
    await setEnabledServices(TENANT, ['mail']);
    await flushSettingsBackup();
    memoryTables.table('serviceSettings').get(`${TENANT}\u0000enabledServices`)!.services = JSON.stringify(['mail', 'teams']);
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    await runSnapshotCheck(store, 'periodic');
    const latest = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
    expect(latest.tables.serviceSettings[0].properties.services).toBe(JSON.stringify(['mail', 'teams']));
  });
});

describe('restore safety', () => {
  async function snapshotThenLoosenThenTighten() {
    await addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin');
    await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, false, 'admin');
    await flushSettingsBackup();
    const target = (await findSnapshotAt(store, new Date()))!;
    setNow(T0 + 5 * MIN);
    // After the snapshot: Finance is un-denied, then draft mode is enforced. Restoring
    // re-denies Finance (tightening) and turns draft mode off again (loosening).
    await removeGlobalDenyEntry(TENANT, 'mail', 'Finance');
    await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, true, 'admin');
    await flushSettingsBackup();
    return target;
  }

  it('calls out the changes that loosen access and refuses them unacknowledged', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const plan = await planRestore(target.snapshot, target.ref.name);
    expect(plan.changes.map((c) => [c.table, c.loosens])).toEqual(expect.arrayContaining([
      ['GlobalDenyList', false],
      ['EmailOutputModePolicy', true],
    ]));
    await expect(applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: false }))
      .rejects.toThrow(RestoreRefused);
    expect(memoryTables.rows('GlobalDenyList')).toHaveLength(0);
  });

  it('refuses when the settings changed after the preview', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const plan = await planRestore(target.snapshot, target.ref.name);
    await setReadOnlyServices(TENANT, ['mail']);
    await expect(applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true, expectedCurrentDigest: plan.currentDigest }))
      .rejects.toThrow(/changed since the preview/);
  });

  it('refuses a tampered snapshot and another tenant\'s', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const tampered = structuredClone(target.snapshot);
    tampered.tables.GlobalDenyList = [];
    await expect(applyRestore(tampered, { name: null, actor: ACTOR, store, acknowledgeLoosening: true })).rejects.toThrow(/checksum/);
    expect(() => parseSnapshot(canonicalJson(tampered))).toThrow(/checksum/);

    process.env.AZURE_TENANT_ID = 'tenant-b';
    try {
      await expect(applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true })).rejects.toThrow(/tenant/);
    } finally {
      process.env.AZURE_TENANT_ID = TENANT;
    }
  });

  it('refuses to start when the current state cannot be snapshotted first', async () => {
    const target = await snapshotThenLoosenThenTighten();
    jest.spyOn(store, 'put').mockRejectedValue(new Error('storage down'));
    await expect(applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true })).rejects.toThrow(/snapshot the current settings first/);
    expect(memoryTables.rows('GlobalDenyList')).toHaveLength(0);
  });

  it('a restore stopped part way has tightened before loosening, and running it again finishes it', async () => {
    const target = await snapshotThenLoosenThenTighten();
    memoryTables.beforeWrite = (table) => {
      if (table === 'EmailOutputModePolicy') throw new Error('injected failure');
    };
    await expect(applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true })).rejects.toThrow('injected failure');
    // The tightening change landed; the loosening one did not.
    expect(memoryTables.rows('GlobalDenyList')).toHaveLength(1);
    expect(memoryTables.rows('EmailOutputModePolicy')[0].enforceDraft).toBe(true);

    memoryTables.beforeWrite = null;
    await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });
});

describe('diffSettings', () => {
  const empty = (): SnapshotTables => Object.fromEntries(SNAPSHOT_TABLES.map((t) => [t, []])) as unknown as SnapshotTables;
  const row = (partitionKey: string, rowKey: string, properties: Record<string, string | boolean>) => ({ partitionKey, rowKey, properties });

  it.each([
    ['enables a service', 'serviceSettings', row(TENANT, 'enabledServices', { services: '["mail"]' }), row(TENANT, 'enabledServices', { services: '["mail","teams"]' }), true],
    ['disables a service', 'serviceSettings', row(TENANT, 'enabledServices', { services: '["mail","teams"]' }), row(TENANT, 'enabledServices', { services: '["mail"]' }), false],
    ['empties the site allow-list', 'serviceSettings', row(TENANT, 'allowedSites', { sites: '[{"id":"a","name":"A"}]' }), null, true],
    ['restricts sites', 'serviceSettings', null, row(TENANT, 'allowedSites', { sites: '[{"id":"a","name":"A"}]' }), false],
    ['clears a per-user override', 'UserServiceOverrides', row(TENANT, ALICE, { disabledServices: '["mail"]' }), null, true],
    ['re-enables mail access', 'UserMailConfig', row(TENANT, BOB, { config: '{"disable_mail_indexing":true}' }), row(TENANT, BOB, { config: '{"disable_mail_indexing":false}' }), true],
    ['moves a user to send', 'UserEmailSettings', row(TENANT, ALICE, { emailOutputMode: 'draft' }), row(TENANT, ALICE, { emailOutputMode: 'send' }), true],
    ['tightens an outbound channel', 'OutboundPolicy', row(TENANT, '__tenant__', { teamsMessages: 'internal' }), row(TENANT, '__tenant__', { teamsMessages: 'block' }), false],
    ['loosens an outbound channel', 'OutboundPolicy', row(TENANT, '__tenant__', { teamsMessages: 'block' }), null, true],
    ['removes a key\'s deny entry', 'UserDenyList', row('key:abc:mail', 'x', { path: 'Payroll' }), null, true],
    ['an unknown setting', 'serviceSettings', null, row(TENANT, 'somethingNew', { value: 'x' }), true],
  ] as const)('%s', (_name, table, now, then, loosens) => {
    const current = empty();
    const target = empty();
    if (now) current[table].push(now);
    if (then) target[table].push(then);
    const changes = diffSettings(current, target);
    expect(changes).toHaveLength(1);
    expect(changes[0].loosens).toBe(loosens);
  });
});

describe('restore command', () => {
  it('is compiled into the image, where the runbook runs it from dist/cli', () => {
    const tsconfig = JSON.parse(readFileSync(join(__dirname, '..', '..', 'tsconfig.json'), 'utf8')) as { include: string[] };
    expect(tsconfig.include).toContain('src/cli/**/*');
  });

  it('lists, previews without writing, and restores from a downloaded snapshot into a fresh install', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'settings-restore-'));
    await firstRoundOfChanges();
    const expected = await settings();
    const name = (await listSnapshotRefs(store))[0].name;
    const file = join(dir, 'downloaded.json');
    writeFileSync(file, await store.get(name));
    memoryTables.clear();

    const lines: string[] = [];
    const log = (l: string) => lines.push(l);
    expect(await runRestoreCommand(['--file', file, '--dir', dir], process.env, log)).toBe(0);
    expect(lines.join('\n')).toMatch(/Preview only/);
    expect(memoryTables.tables.has('serviceSettings')).toBe(false);

    expect(await runRestoreCommand(['--file', file, '--dir', dir, '--yes'], process.env, log)).toBe(2);
    expect(await runRestoreCommand(['--file', file, '--dir', dir, '--yes', '--by', 'ops@fabrikam.com'], process.env, log)).toBe(1);
    expect(lines.join('\n')).toMatch(/loosen access and were not acknowledged/);

    expect(await runRestoreCommand(['--file', file, '--dir', dir, '--yes', '--by', 'ops@fabrikam.com', '--allow-loosening'], process.env, log)).toBe(0);
    expect(canonicalJson(await settings())).toBe(canonicalJson(expected));
    // The (empty) state before the restore, and the restored one, were written to the directory.
    expect(readdirSync(join(dir, 'snapshots')).some((n) => n.includes('_pre-restore_'))).toBe(true);

    lines.length = 0;
    expect(await runRestoreCommand(['--list', '--dir', dir], process.env, log)).toBe(0);
    expect(lines.at(-1)).toMatch(/2 snapshot\(s\)/);
  });

  it('restores to a time from the configured store', async () => {
    await firstRoundOfChanges();
    const expected = await settings();
    setNow(T0 + 30 * MIN);
    await secondRoundOfChanges();
    const lines: string[] = [];
    expect(await runRestoreCommand(['--at', new Date(T0 + 10 * MIN).toISOString(), '--yes', '--by', 'ops', '--allow-loosening'], process.env, (l) => lines.push(l))).toBe(0);
    expect(canonicalJson(await settings())).toBe(canonicalJson(expected));
  });
});
