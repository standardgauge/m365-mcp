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
import { addGlobalDenyEntry, addUserDenyEntry, agentKeyDenySubject, clearUserDenyList, listGlobalDenyEntries, removeGlobalDenyEntry } from '../services/denyList.js';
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
  withSettingsCapture,
  writeSnapshot,
} from '../services/settingsBackup.js';
import { applyRestore, describeStoppedRestore, diffSettings, findSnapshotAt, planRestore, restoreProgressOf, RestoreInterrupted, RestoreRefused } from '../services/settingsRestore.js';
import {
  acquireRestoreLock,
  acquireWriteLock,
  RESTORE_LOCK_TTL_MS,
  SettingsLeaseLost,
  SettingsLocked,
  setLeaseHeartbeatMsForTests,
  setWriteLockWaitAttemptsForTests,
  WRITE_LOCK_TTL_MS,
} from '../services/settingsWriteLock.js';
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
  memoryTables.afterWrite = null;
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  memoryTables.beforeDelete = null;
  store = new MemorySnapshotStore();
  setSnapshotStoreForTests(store);
  resetSettingsBackupStateForTests();
  setNow(T0);
  jest.spyOn(console, 'log').mockImplementation(() => undefined);
});

afterEach(() => {
  setLeaseHeartbeatMsForTests();
  setWriteLockWaitAttemptsForTests();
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
    // No flush: the marker and the alert are in place by the time the setter returns.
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

  it('writes a restore point for every change before the setter returns', async () => {
    const values = [['mail'], ['mail', 'teams'], ['mail', 'teams', 'planner']];
    for (const v of values) {
      await setEnabledServices(TENANT, v);
      // Nothing flushed: a replica recycled here has already lost nothing.
      const latest = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
      expect(latest.reason).toBe('change');
      expect(latest.tables.serviceSettings.find((r) => r.rowKey === 'enabledServices')?.properties.services).toBe(JSON.stringify(v));
    }
    expect((await listSnapshotRefs(store)).filter((r) => r.reason === 'change')).toHaveLength(3);
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
  });

  it('gives each change in a concurrent burst its own snapshot of the state it left', async () => {
    await Promise.all([
      setEnabledServices(TENANT, ['mail', 'teams']),
      setReadOnlyServices(TENANT, ['mail']),
      addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin'),
      setAllowedSites(TENANT, [{ id: 'site-1', name: 'Finance' }]),
    ]);
    const refs = (await listSnapshotRefs(store)).filter((r) => r.reason === 'change').reverse();
    expect(refs).toHaveLength(4);
    const snaps = await Promise.all(refs.map(async (r) => parseSnapshot(await store.get(r.name))));
    // Oldest first: the first snapshot holds exactly one change, and each one
    // after it exactly one more. Two writes landing between a write and its
    // capture would show up as a step of two and a repeated state.
    const empty = Object.fromEntries(SNAPSHOT_TABLES.map((t) => [t, []])) as unknown as SnapshotTables;
    let prev = empty;
    for (const snap of snaps) {
      expect(diffSettings(prev, snap.tables)).toHaveLength(1);
      prev = snap.tables;
    }
    expect(canonicalJson(prev)).toBe(canonicalJson(await settings()));
  });

  it('snapshots a change whose write committed but whose response was lost, then reports the failure', async () => {
    let fired = false;
    // The row is stored, then the connection drops before the answer arrives.
    memoryTables.afterWrite = (table) => {
      if (table !== 'serviceSettings' || fired) return;
      fired = true;
      throw Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
    };
    await expect(setEnabledServices(TENANT, ['mail', 'teams'])).rejects.toThrow('socket hang up');
    memoryTables.afterWrite = null;
    expect(await getEnabledServices(TENANT)).toEqual(['mail', 'teams']);
    // No flush: the restore point is there by the time the setter rejects.
    const latest = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
    expect(latest.reason).toBe('change');
    expect(canonicalJson(latest.tables)).toBe(canonicalJson(await settings()));
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
  });

  it('snapshots what landed when a multi-row clear fails part way', async () => {
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/hr/Private', 'Alice');
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/legal', 'Alice');
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/board', 'Alice');
    const before = (await listSnapshotRefs(store)).length;
    let deletes = 0;
    memoryTables.afterWrite = (table, op) => {
      if (table !== 'UserDenyList' || op !== 'delete') return;
      deletes += 1;
      if (deletes === 2) throw new Error('request timed out');
    };
    await expect(clearUserDenyList(ALICE, 'sharepoint')).rejects.toThrow('request timed out');
    memoryTables.afterWrite = null;
    const refs = await listSnapshotRefs(store);
    expect(refs).toHaveLength(before + 1);
    const latest = parseSnapshot(await store.get(refs[0].name));
    expect(latest.reason).toBe('change');
    expect(canonicalJson(latest.tables)).toBe(canonicalJson(await settings()));
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
  });

  it('waits for every parallel delete of a failed clear before it snapshots', async () => {
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/hr/Private', 'Alice');
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/legal', 'Alice');
    await addUserDenyEntry(ALICE, 'sharepoint', '/sites/board', 'Alice');
    const before = (await listSnapshotRefs(store)).length;
    // The first delete is slow and lands after the second has failed.
    let releaseSlow!: () => void;
    const slow = new Promise<void>((resolve) => { releaseSlow = resolve; });
    let secondFailed!: () => void;
    const failedSeen = new Promise<void>((resolve) => { secondFailed = resolve; });
    let deletes = 0;
    memoryTables.beforeDelete = async (table) => {
      if (table !== 'UserDenyList') return;
      deletes += 1;
      if (deletes === 1) await slow;
      if (deletes === 2) {
        secondFailed();
        throw new Error('request timed out');
      }
    };
    let settled = false;
    const clearing = clearUserDenyList(ALICE, 'sharepoint').finally(() => { settled = true; });
    clearing.catch(() => undefined);
    await failedSeen;
    for (let i = 0; i < 20; i++) await new Promise((r) => setImmediate(r));
    // Promise.all would have rejected and snapshotted by now, with the slow
    // delete still in flight.
    expect(settled).toBe(false);
    expect(await listSnapshotRefs(store)).toHaveLength(before);
    releaseSlow();
    await expect(clearing).rejects.toThrow('request timed out');
    memoryTables.beforeDelete = null;
    const refs = await listSnapshotRefs(store);
    expect(refs).toHaveLength(before + 1);
    const latest = parseSnapshot(await store.get(refs[0].name));
    expect(latest.reason).toBe('change');
    // The slow delete landed before the snapshot, so it is the final state.
    expect(canonicalJson(latest.tables)).toBe(canonicalJson(await settings()));
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
  });

  it('records nothing for a write that failed before it changed anything', async () => {
    memoryTables.beforeGet = async (table) => {
      if (table === 'OutboundPolicy') throw new Error('storage down');
    };
    await expect(setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, 'admin')).rejects.toThrow('storage down');
    memoryTables.beforeGet = null;
    expect(await listSnapshotRefs(store)).toHaveLength(0);
    expect((await settingsBackupStatus()).lastChange).toBeNull();
  });

  it('holds a write back while another replica\'s write holds the lease, then snapshots it on its own', async () => {
    const other = await acquireWriteLock('another replica');
    let done = false;
    const pending = setReadOnlyServices(TENANT, ['mail']).then(() => { done = true; });
    await new Promise((r) => setTimeout(r, 350));
    expect(done).toBe(false);
    expect(memoryTables.rows('serviceSettings')).toHaveLength(0);
    await other.release();
    await pending;
    const latest = parseSnapshot(await store.get((await listSnapshotRefs(store))[0].name));
    expect(latest.tables.serviceSettings.map((r) => r.properties.services)).toEqual([JSON.stringify(['mail'])]);
  });

  it('refuses a write that cannot get the lease from a writer that never lets go', async () => {
    setWriteLockWaitAttemptsForTests(3);
    setLeaseHeartbeatMsForTests(null);
    await acquireWriteLock('stuck replica');
    await expect(setReadOnlyServices(TENANT, ['mail'])).rejects.toThrow(SettingsLocked);
    await expect(setReadOnlyServices(TENANT, ['mail'])).rejects.toThrow(/Another settings change is in progress/);
    setWriteLockWaitAttemptsForTests();
    // Once the stuck lease expires the next write takes it over.
    setNow(T0 + WRITE_LOCK_TTL_MS + 1);
    await expect(setReadOnlyServices(TENANT, ['mail'])).resolves.toBeUndefined();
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
    // Same process: a check once the check interval has passed, and still nothing to write.
    maybeSnapshotSettings(T0 + 20 * MIN);
    await flushSettingsBackup();
    expect(await count()).toBe(2);

    setNow(T0 + SNAPSHOT_INTERVAL_MS + MIN);
    maybeSnapshotSettings(T0 + SNAPSHOT_INTERVAL_MS + MIN);
    await flushSettingsBackup();
    expect(await count()).toBe(3);
    expect((await listSnapshotRefs(store))[0].reason).toBe('periodic');
  });

  it('never leaves much more than an hour between snapshots, though each is taken after its check started', async () => {
    // A probe arrives every 7 seconds; the snapshot's takenAt is 9 seconds after the check that
    // wrote it started, so an hour after that check the newest snapshot is not yet an hour old.
    const before = (await listSnapshotRefs(store)).length;
    for (let t = T0; t <= T0 + 6 * SNAPSHOT_INTERVAL_MS; t += 7000) {
      setNow(t + 9000);
      maybeSnapshotSettings(t);
      await flushSettingsBackup();
    }
    const times = (await listSnapshotRefs(store)).map((r) => Date.parse(r.takenAt)).sort((a, b) => a - b).slice(before);
    const gaps = times.slice(1).map((t, i) => t - times[i]);
    expect(gaps.length).toBeGreaterThanOrEqual(5);
    expect(Math.min(...gaps)).toBeGreaterThanOrEqual(SNAPSHOT_INTERVAL_MS - 9000);
    expect(Math.max(...gaps)).toBeLessThanOrEqual(SNAPSHOT_INTERVAL_MS + 11 * MIN);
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

describe('every capture under one fenced lease', () => {
  /** The lease row, as another replica that took it over would leave it. */
  function takeOverLeaseFromAnotherReplica(kind: string): void {
    const t = memoryTables.table('settingsBackupState');
    t.set('state\u0000settingsLock', memoryTables.stamp({
      partitionKey: 'state', rowKey: 'settingsLock', holder: 'another-replica', kind, actor: 'another replica',
      expiresAt: new Date(Date.now() + WRITE_LOCK_TTL_MS).toISOString(),
    }));
  }

  function setRow(table: string, partitionKey: string, rowKey: string, properties: Record<string, unknown>): void {
    if (!memoryTables.tables.has(table)) memoryTables.tables.set(table, new Map());
    memoryTables.table(table).set(`${partitionKey}\u0000${rowKey}`, memoryTables.stamp({ partitionKey, rowKey, ...properties }));
  }

  async function newest(reason: string) {
    const ref = (await listSnapshotRefs(store)).find((r) => r.reason === reason);
    return ref ? parseSnapshot(await store.get(ref.name)) : null;
  }

  it('holds a write back while a periodic capture reads, so the capture is the state before it', async () => {
    await setEnabledServices(TENANT, ['mail']);
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    let pending: Promise<void> | null = null;
    memoryTables.beforeList = (table) => {
      if (table !== 'serviceSettings' || pending) return;
      // Another replica's write arrives while the capture is part way through its reads.
      pending = setReadOnlyServices(TENANT, ['mail']);
    };
    const name = await runSnapshotCheck(store, 'periodic');
    expect(name).toMatch(/_periodic_/);
    await pending;
    const periodic = parseSnapshot(await store.get(name!));
    expect(periodic.tables.serviceSettings.map((r) => r.rowKey)).toEqual(['enabledServices']);
    // The write ran after the capture let go, and has its own snapshot.
    const change = await newest('change');
    expect(change!.tables.serviceSettings.map((r) => r.rowKey).sort()).toEqual(['enabledServices', 'readOnlyServices']);
  });

  it('holds a manual capture back while a write holds the lease', async () => {
    const writer = await acquireWriteLock('another replica');
    let done = false;
    const pending = withSettingsCapture('manual', (lease) => writeSnapshot(store, 'manual', { lease })).then(() => { done = true; });
    await new Promise((r) => setTimeout(r, 300));
    expect(done).toBe(false);
    await writer.release();
    await pending;
    expect(await newest('manual')).not.toBeNull();
  });

  it('never stores a mix when a write that bypasses the lease lands part way through a capture', async () => {
    await addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin');
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    const writtenAt = T0 + SNAPSHOT_INTERVAL_MS + 1000;
    let fired = false;
    memoryTables.beforeList = (table) => {
      if (table !== 'serviceSettings' || fired) return;
      fired = true;
      // A request from a holder that lost its lease, or an edit in storage:
      // it changes a table the capture has read (GlobalDenyList, first) and
      // one it has not (OutboundPolicy, last).
      setNow(writtenAt);
      memoryTables.table('GlobalDenyList').clear();
      setRow('OutboundPolicy', TENANT, '__tenant__', { teamsMessages: 'block' });
    };
    const name = await runSnapshotCheck(store, 'periodic');
    const snap = parseSnapshot(await store.get(name!));
    // Without the second read this would hold the Finance entry and the new
    // outbound row together, a state the settings were never in.
    expect(snap.tables.GlobalDenyList).toEqual([]);
    expect(snap.tables.OutboundPolicy.map((r) => r.properties.teamsMessages)).toEqual(['block']);
    expect(Date.parse(snap.takenAt)).toBeGreaterThanOrEqual(writtenAt);
  });

  it('gives up rather than store a snapshot of settings that keep changing under it', async () => {
    await setEnabledServices(TENANT, ['mail']);
    let n = 0;
    memoryTables.beforeList = (table) => {
      if (table === 'GlobalDenyList') setRow('OutboundPolicy', TENANT, '__tenant__', { teamsMessages: n++ % 2 ? 'block' : 'allow' });
    };
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    await expect(runSnapshotCheck(store, 'periodic')).rejects.toThrow(/kept changing/);
    expect(await newest('periodic')).toBeNull();
  });

  it('stores nothing when its lease expired part way and another replica took it over', async () => {
    await setEnabledServices(TENANT, ['mail']);
    setLeaseHeartbeatMsForTests(null); // a capture stalled long enough to miss its renewals
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    let taken: Promise<void> | null = null;
    memoryTables.beforeList = async (table) => {
      if (table !== 'serviceSettings' || taken) return;
      setNow(T0 + SNAPSHOT_INTERVAL_MS + WRITE_LOCK_TTL_MS + 1);
      // Another replica's write takes the expired lease over, writes, snapshots and lets go.
      taken = setReadOnlyServices(TENANT, ['mail']);
      await taken;
    };
    await expect(runSnapshotCheck(store, 'periodic')).rejects.toThrow(SettingsLeaseLost);
    expect(await newest('periodic')).toBeNull();
    expect((await newest('change'))!.tables.serviceSettings).toHaveLength(2);
  });

  it('refuses a stalled write whose lease was taken over, before it changes anything', async () => {
    setLeaseHeartbeatMsForTests(null); // a writer stalled long enough to miss its renewals
    let fired = false;
    memoryTables.beforeGet = async (table) => {
      // setOutboundPolicy has taken the lease and is reading the row it will change.
      if (table !== 'OutboundPolicy' || fired) return;
      fired = true;
      setNow(T0 + WRITE_LOCK_TTL_MS + 1);
      // Another replica takes the expired lease over and makes a real settings change, with its snapshot.
      await setEnabledServices(TENANT, ['mail']);
    };
    await expect(setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, 'admin')).rejects.toThrow(SettingsLeaseLost);
    memoryTables.beforeGet = null;
    // The stale write never landed, so the successor's snapshot is the whole truth: no restore point is missing.
    expect(memoryTables.rows('OutboundPolicy')).toHaveLength(0);
    const change = await newest('change');
    expect(change!.tables.serviceSettings.map((r) => r.properties.services)).toEqual([JSON.stringify(['mail'])]);
    expect(canonicalJson(change!.tables)).toBe(canonicalJson(await settings()));
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
    // Once retried under a lease of its own, the write lands with its own snapshot.
    await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, 'admin');
    expect((await newest('change'))!.tables.OutboundPolicy).toHaveLength(1);
  });

  it('a write still in flight when its lease is taken over stores no snapshot, alerts, and is caught up', async () => {
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    let fired = false;
    memoryTables.beforeWrite = (table) => {
      if (table !== 'serviceSettings' || fired) return;
      fired = true;
      takeOverLeaseFromAnotherReplica('capture');
    };
    await expect(setReadOnlyServices(TENANT, ['mail'])).resolves.toBeUndefined();
    memoryTables.beforeWrite = null;
    expect(memoryTables.rows('serviceSettings')).toHaveLength(1);
    expect(await newest('change')).toBeNull();
    expect(errors.mock.calls.some((c) => String(c[0]).includes(BACKUP_ALERT_MARKER))).toBe(true);
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(true);
    // Letting go did not delete the lease the other replica now holds.
    expect(memoryTables.rows('settingsBackupState').find((r) => r.rowKey === 'settingsLock')?.holder).toBe('another-replica');

    setNow(T0 + WRITE_LOCK_TTL_MS + 1);
    expect(await runSnapshotCheck(store, 'periodic')).toMatch(/_catch-up_/);
    expect((await settingsBackupStatus()).changeWithoutSnapshot).toBe(false);
  });

  it('keeps a live holder\'s lease past its length by renewing it', async () => {
    setLeaseHeartbeatMsForTests(20);
    setWriteLockWaitAttemptsForTests(1);
    const lease = await acquireWriteLock('slow replica');
    setNow(T0 + 10 * WRITE_LOCK_TTL_MS);
    await new Promise((r) => setTimeout(r, 100));
    // The heartbeat renewed it from the new time: it is not taken over.
    await expect(setReadOnlyServices(TENANT, ['mail'])).rejects.toThrow(/Another settings change is in progress/);
    await expect(lease.assertHeld()).resolves.toBeUndefined();
    await lease.release();
    await expect(setReadOnlyServices(TENANT, ['mail'])).resolves.toBeUndefined();
  });

  it('refuses every capture while a restore holds the lease', async () => {
    setNow(T0 + SNAPSHOT_INTERVAL_MS);
    const restore = await acquireRestoreLock('other-admin@fabrikam.com');
    await expect(runSnapshotCheck(store, 'periodic')).rejects.toThrow(/restore is in progress/);
    await restore.release();
    expect(await runSnapshotCheck(store, 'periodic')).not.toBeNull();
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

  it('calls out a restore that rewrites the path of a deny entry it keeps, and refuses it unacknowledged', async () => {
    // Enforcement reads a deny row's path, not its row key. The snapshot holds
    // the Finance row with its path rewritten to Archive (a direct storage edit
    // that a later change captured); restoring it puts Archive back on that row
    // and stops denying Finance, though the row itself stays.
    await addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin');
    const [finance] = memoryTables.rows('GlobalDenyList');
    const key = `${finance.partitionKey}\u0000${finance.rowKey}`;
    memoryTables.table('GlobalDenyList').set(key, memoryTables.stamp({ ...finance, path: 'Archive' }));
    await setReadOnlyServices(TENANT, ['calendar']);
    await flushSettingsBackup();
    const target = (await findSnapshotAt(store, new Date()))!;
    setNow(T0 + 5 * MIN);
    memoryTables.table('GlobalDenyList').set(key, memoryTables.stamp({ ...finance, path: 'Finance' }));
    await setReadOnlyServices(TENANT, ['calendar', 'mail']);
    await flushSettingsBackup();

    const plan = await planRestore(target.snapshot, target.ref.name);
    const deny = plan.changes.find((c) => c.table === 'GlobalDenyList')!;
    expect(deny).toMatchObject({ kind: 'change', loosens: true });
    expect(deny.summary).toMatch(/"Finance" is no longer denied/);
    await expect(applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: false }))
      .rejects.toThrow(RestoreRefused);
    expect(memoryTables.rows('GlobalDenyList')[0].path).toBe('Finance');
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

  it('says so when a restore stops after the first of several acknowledged loosening changes', async () => {
    const target = await snapshotThenLoosenThenTighten();
    // A second loosening change: the snapshot has no outbound policy, so restoring it deletes this block.
    setNow(T0 + 6 * MIN);
    await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, 'admin');
    const plan = await planRestore(target.snapshot, target.ref.name);
    expect(plan.loosening).toBe(2);
    const looseningTables = new Set(plan.changes.filter((c) => c.loosens).map((c) => c.table as string));
    let loosened = 0;
    memoryTables.beforeWrite = (table) => {
      if (!looseningTables.has(table)) return;
      if (++loosened === 2) throw new Error('injected failure');
    };
    const err = await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true }).catch((e: unknown) => e);
    memoryTables.beforeWrite = null;
    expect(String(err)).toMatch('injected failure');
    // The injected failure is not a refusal storage answered, so the second loosening write counts as uncertain.
    expect(restoreProgressOf(err)).toEqual({ applied: 2, total: 3, looseningApplied: 1, looseningTotal: 2, uncertain: 'loosening' });
    // The tightening change and exactly one loosening change landed.
    expect(memoryTables.rows('GlobalDenyList')).toHaveLength(1);
    const outboundGone = memoryTables.rows('OutboundPolicy').length === 0;
    const draftOff = memoryTables.rows('EmailOutputModePolicy')[0]?.enforceDraft === false;
    expect([outboundGone, draftOff].filter(Boolean)).toHaveLength(1);
    const words = describeStoppedRestore(restoreProgressOf(err));
    expect(words).toMatch(/1 of the 2 acknowledged change\(s\) that loosen access, so settings may now be looser than before it started/);
    await new Promise((r) => setImmediate(r));
    expect(memoryTables.rows('auditLog').some((r) => r.operation === 'policy.settings.restore' && r.result === 'denied' && String(r.reason).includes('may now be looser'))).toBe(true);

    // Running it again finishes the job.
    await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });

  // The storage client resends a request whose response was lost. When the
  // first attempt committed, the resend is refused: 409 on an add, 412 on an
  // update or delete (the first attempt changed the ETag), 404 on a delete.
  const committedThenRefused = (op: string): Error =>
    Object.assign(new Error(op === 'create' ? 'EntityAlreadyExists' : 'UpdateConditionNotSatisfied'), { statusCode: op === 'create' ? 409 : 412 });

  it('counts a loosening write whose resend was refused as landed when a later loosening write conflicts', async () => {
    const target = await snapshotThenLoosenThenTighten();
    setNow(T0 + 6 * MIN);
    await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, 'admin');
    const plan = await planRestore(target.snapshot, target.ref.name);
    expect(plan.loosening).toBe(2);
    const looseningTables = new Set(plan.changes.filter((c) => c.loosens).map((c) => c.table as string));
    let first: string | null = null;
    memoryTables.afterWrite = (table, op) => {
      if (!looseningTables.has(table) || first) return;
      first = table;
      // Another writer changes the other loosening row before the restore gets to it.
      for (const other of looseningTables) {
        if (other === table) continue;
        const rows = memoryTables.table(other);
        for (const [k, row] of rows) rows.set(k, memoryTables.stamp(row));
      }
      throw committedThenRefused(op);
    };
    const err = await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true }).catch((e: unknown) => e);
    memoryTables.afterWrite = null;
    expect(err).toBeInstanceOf(RestoreInterrupted);
    // The first loosening write landed and is counted; the second definitely did not.
    expect(restoreProgressOf(err)).toEqual({ applied: 2, total: 3, looseningApplied: 1, looseningTotal: 2, uncertain: null });
    const outboundGone = memoryTables.rows('OutboundPolicy').length === 0;
    const draftOff = memoryTables.rows('EmailOutputModePolicy')[0]?.enforceDraft === false;
    expect([outboundGone, draftOff].filter(Boolean)).toHaveLength(1);
    const words = describeStoppedRestore(restoreProgressOf(err));
    expect(words).toMatch(/1 of the 2 acknowledged change\(s\) that loosen access, so settings may now be looser than before it started/);
    expect(words).not.toMatch(/no looser/);
    await new Promise((r) => setImmediate(r));
    expect(memoryTables.rows('auditLog').some((r) => r.operation === 'policy.settings.restore' && r.result === 'denied' && String(r.reason).includes('may now be looser'))).toBe(true);
    // What was written gets a snapshot like any other change.
    expect((await listSnapshotRefs(store)).some((r) => r.reason === 'change' && r.takenAt > target.ref.takenAt)).toBe(true);
  });

  it('finishes a restore whose loosening write committed and whose resend was refused', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const plan = await planRestore(target.snapshot, target.ref.name);
    const looseningTables = new Set(plan.changes.filter((c) => c.loosens).map((c) => c.table as string));
    let fired = false;
    memoryTables.afterWrite = (table, op) => {
      if (!looseningTables.has(table) || fired) return;
      fired = true;
      throw committedThenRefused(op);
    };
    const result = await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    memoryTables.afterWrite = null;
    expect(fired).toBe(true);
    expect(result.applied).toBe(plan.changes.length);
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });

  it('counts a refused loosening write as uncertain when the row cannot be read back', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const plan = await planRestore(target.snapshot, target.ref.name);
    const looseningTables = new Set(plan.changes.filter((c) => c.loosens).map((c) => c.table as string));
    let refused: string | null = null;
    memoryTables.afterWrite = (table, op) => {
      if (!looseningTables.has(table) || refused) return;
      refused = table;
      throw committedThenRefused(op);
    };
    memoryTables.beforeGet = (table) => {
      if (table === refused) throw Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
    };
    const err = await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true }).catch((e: unknown) => e);
    memoryTables.afterWrite = null;
    memoryTables.beforeGet = null;
    expect(err).not.toBeInstanceOf(RestoreInterrupted);
    const progress = restoreProgressOf(err);
    expect(progress).toMatchObject({ looseningApplied: 0, uncertain: 'loosening' });
    expect(describeStoppedRestore(progress)).toMatch(/may now be looser than before it started/);
    expect((await listSnapshotRefs(store)).some((r) => r.reason === 'change' && r.takenAt > target.ref.takenAt)).toBe(true);
  });

  it('says it is no looser when it stops before any loosening change', async () => {
    expect(describeStoppedRestore({ applied: 1, total: 2, looseningApplied: 0, looseningTotal: 1, uncertain: null })).toMatch(/before any change that loosens access, so settings are no looser/);
    expect(describeStoppedRestore({ applied: 1, total: 2, looseningApplied: 0, looseningTotal: 1, uncertain: 'tightening' })).toMatch(/so settings are no looser than before it started\. One more, which tightens access, .* may have landed/);
  });

  it('says it may be looser when a loosening write committed but its response was lost', async () => {
    const target = await snapshotThenLoosenThenTighten();
    const plan = await planRestore(target.snapshot, target.ref.name);
    const looseningTables = new Set(plan.changes.filter((c) => c.loosens).map((c) => c.table as string));
    expect(looseningTables.size).toBeGreaterThan(0);
    let fired = false;
    // The write is stored, then the connection drops before the answer arrives.
    memoryTables.afterWrite = (table) => {
      if (!looseningTables.has(table) || fired) return;
      fired = true;
      throw Object.assign(new Error('socket hang up'), { code: 'ECONNRESET' });
    };
    const err = await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true }).catch((e: unknown) => e);
    memoryTables.afterWrite = null;
    expect(String(err)).toMatch('socket hang up');
    const progress = restoreProgressOf(err);
    expect(progress).toMatchObject({ looseningApplied: 0, uncertain: 'loosening' });
    // The loosening change did land.
    expect(memoryTables.rows('EmailOutputModePolicy')[0].enforceDraft).toBe(false);
    const words = describeStoppedRestore(progress);
    expect(words).toMatch(/may now be looser than before it started/);
    expect(words).not.toMatch(/no looser/);
    await new Promise((r) => setImmediate(r));
    expect(memoryTables.rows('auditLog').some((r) => r.operation === 'policy.settings.restore' && r.result === 'denied' && String(r.reason).includes('may now be looser'))).toBe(true);
    // What may have been written gets a snapshot like any other change.
    expect((await listSnapshotRefs(store)).some((r) => r.reason === 'change' && r.takenAt > target.ref.takenAt)).toBe(true);
    // Running it again finishes the job.
    await applyRestore(target.snapshot, { name: target.ref.name, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });
});

describe('restore against concurrent writers', () => {
  async function snapshotThenChange() {
    await addGlobalDenyEntry(TENANT, 'mail', 'Finance', 'admin');
    await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, false, 'admin');
    const target = (await findSnapshotAt(store, new Date()))!;
    setNow(T0 + 5 * MIN);
    await removeGlobalDenyEntry(TENANT, 'mail', 'Finance');
    await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, true, 'admin');
    return target;
  }

  /** What another replica's writer does: one row replaced, with a new ETag. */
  function writeFromAnotherReplica(table: string, partitionKey: string, rowKey: string, properties: Record<string, unknown>): void {
    memoryTables.table(table).set(`${partitionKey}\u0000${rowKey}`, memoryTables.stamp({ partitionKey, rowKey, ...properties }));
  }

  it('refuses settings writes on every replica, and a second restore, while the lease is held', async () => {
    const target = await snapshotThenChange();
    const lease = await acquireRestoreLock('other-admin@fabrikam.com');
    await expect(setReadOnlyServices(TENANT, ['mail'])).rejects.toThrow(SettingsLocked);
    await expect(addGlobalDenyEntry(TENANT, 'mail', 'HR', 'admin')).rejects.toThrow(SettingsLocked);
    await expect(applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true }))
      .rejects.toThrow(/restore is in progress by other-admin/);
    await lease.release();
    await expect(setReadOnlyServices(TENANT, ['mail'])).resolves.toBeUndefined();
  });

  it('waits for a write in progress to finish before it starts', async () => {
    const target = await snapshotThenChange();
    const writer = await acquireWriteLock('another replica');
    setTimeout(() => void writer.release(), 200);
    await applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });

  it('lets a dead restore\'s lease expire, and the next restore take it over', async () => {
    const target = await snapshotThenChange();
    setLeaseHeartbeatMsForTests(null);
    await acquireRestoreLock('crashed-restore');
    setLeaseHeartbeatMsForTests();
    setNow(T0 + 5 * MIN + RESTORE_LOCK_TTL_MS + 1);
    await applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true });
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
    // The lease is released after the restore.
    await expect(setReadOnlyServices(TENANT, ['mail'])).resolves.toBeUndefined();
  });

  it('keeps going past its lease length by renewing before every write', async () => {
    const target = await snapshotThenChange();
    memoryTables.beforeWrite = (table) => {
      // Each restore write lands a whole lease length later.
      if (table === 'GlobalDenyList' || table === 'EmailOutputModePolicy') setNow(Date.now() + RESTORE_LOCK_TTL_MS + 1);
    };
    await applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true });
    memoryTables.beforeWrite = null;
    expect(canonicalJson(await settings())).toBe(canonicalJson(target.snapshot.tables));
  });

  it('stops before its next write once its lease has been taken over', async () => {
    const target = await snapshotThenChange();
    let fired = false;
    memoryTables.beforeWrite = (table) => {
      if (table !== 'GlobalDenyList' || fired) return;
      fired = true;
      memoryTables.table('settingsBackupState').set('state\u0000settingsLock', memoryTables.stamp({
        partitionKey: 'state', rowKey: 'settingsLock', holder: 'another-replica', kind: 'write', actor: 'another replica',
        expiresAt: new Date(Date.now() + WRITE_LOCK_TTL_MS).toISOString(),
      }));
    };
    const err = await applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true }).catch((e: unknown) => e);
    memoryTables.beforeWrite = null;
    expect(err).toBeInstanceOf(SettingsLeaseLost);
    // The tightening write landed; the loosening one after the lost lease did not.
    expect(memoryTables.rows('GlobalDenyList')).toHaveLength(1);
    expect(memoryTables.rows('EmailOutputModePolicy')[0].enforceDraft).toBe(true);
    expect(restoreProgressOf(err)).toMatchObject({ applied: 1, looseningApplied: 0 });
  });

  it('stops rather than overwrite a newer write to a row it is restoring', async () => {
    const target = await snapshotThenChange();
    const plan = await planRestore(target.snapshot, null);
    // A writer that passed its lease check just before the restore took the
    // lease lands while the restore is writing its first, tightening, row.
    let fired = false;
    memoryTables.beforeWrite = (table) => {
      if (table !== 'GlobalDenyList' || fired) return;
      fired = true;
      writeFromAnotherReplica('EmailOutputModePolicy', TENANT, '__tenant__', { enforceDraft: true, updatedBy: 'other-replica' });
    };
    const err = await applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true, expectedCurrentDigest: plan.currentDigest })
      .catch((e: unknown) => e);
    expect(err).toBeInstanceOf(RestoreInterrupted);
    memoryTables.beforeWrite = null;
    // Storage refused the conditional write, so it is known not to have landed.
    expect(restoreProgressOf(err)).toMatchObject({ uncertain: null });
    // The newer write survives; the restore's loosening change did not run over it.
    const policy = memoryTables.rows('EmailOutputModePolicy')[0];
    expect(policy.enforceDraft).toBe(true);
    expect(policy.updatedBy).toBe('other-replica');
    await new Promise((r) => setImmediate(r));
    expect(memoryTables.rows('auditLog').some((r) => r.operation === 'policy.settings.restore' && r.result === 'denied' && String(r.reason).includes('changed while the restore was running'))).toBe(true);
    // The lease is released, and what the restore did write has a snapshot.
    await expect(setReadOnlyServices(TENANT, [])).resolves.toBeUndefined();
    expect((await listSnapshotRefs(store)).some((r) => r.reason === 'change')).toBe(true);
  });

  it('reports a newer write to a row it did not touch instead of finishing as a silent mix', async () => {
    const target = await snapshotThenChange();
    let fired = false;
    memoryTables.beforeWrite = (table) => {
      if (table !== 'GlobalDenyList' || fired) return;
      fired = true;
      writeFromAnotherReplica('OutboundPolicy', TENANT, '__tenant__', { teamsMessages: 'block' });
    };
    await expect(applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: true }))
      .rejects.toThrow(/OutboundPolicy .* changed while the restore was running|1 setting\(s\) changed while the restore was running/);
    memoryTables.beforeWrite = null;
    expect(memoryTables.rows('OutboundPolicy')[0].teamsMessages).toBe('block');
  });

  it('refuses an unacknowledged restore that replaces an unreadable, fail-closed value', async () => {
    await setAllowedSites(TENANT, []);
    const target = (await findSnapshotAt(store, new Date()))!;
    setNow(T0 + 5 * MIN);
    writeFromAnotherReplica('serviceSettings', TENANT, 'allowedSites', { sites: '[{"id":' });
    const plan = await planRestore(target.snapshot, null);
    expect(plan.loosening).toBe(1);
    await expect(applyRestore(target.snapshot, { name: null, actor: ACTOR, store, acknowledgeLoosening: false }))
      .rejects.toThrow(/loosen access and were not acknowledged/);
    expect(memoryTables.rows('serviceSettings')[0].sites).toBe('[{"id":');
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
    // Same row, rewritten path: enforcement reads the path, so the old value stops being denied.
    ['rewrites a deny entry\'s path on the same row', 'UserDenyList', row(`${ALICE}:sharepoint`, 'k', { path: '/sites/hr/Private' }), row(`${ALICE}:sharepoint`, 'k', { path: '/sites/hr/Public' }), true],
    ['rewrites a global deny entry\'s path on the same row', 'GlobalDenyList', row(`${TENANT}:mail`, 'k', { path: 'Finance' }), row(`${TENANT}:mail`, 'k', { path: 'Archive' }), true],
    ['restores only a deny entry\'s description', 'GlobalDenyList', row(`${TENANT}:mail`, 'k', { path: 'Finance', description: 'now' }), row(`${TENANT}:mail`, 'k', { path: 'Finance', description: 'then' }), false],
    ['rewrites a deny path to one enforced identically', 'GlobalDenyList', row(`${TENANT}:sharepoint`, 'k', { path: '/drives/d1/root:/Finance' }), row(`${TENANT}:sharepoint`, 'k', { path: 'finance' }), false],
    ['swaps a blocked label for another', 'GlobalDenyList', row(`${TENANT}:label`, 'k', { path: '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0' }), row(`${TENANT}:label`, 'k', { path: '1f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0' }), true],
    ['rewrites a blocked label\'s case', 'GlobalDenyList', row(`${TENANT}:label`, 'k', { path: '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0' }), row(`${TENANT}:label`, 'k', { path: '0F1E2D3C-4B5A-6978-8796-A5B4C3D2E1F0' }), false],
    ['turns a blocked label into a value that is ignored', 'GlobalDenyList', row(`${TENANT}:label`, 'k', { path: '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0' }), row(`${TENANT}:label`, 'k', { path: 'Confidential' }), true],
    ['replaces an ignored label value with a label id', 'GlobalDenyList', row(`${TENANT}:label`, 'k', { path: 'Confidential' }), row(`${TENANT}:label`, 'k', { path: '0f1e2d3c-4b5a-6978-8796-a5b4c3d2e1f0' }), false],
    // A deny path that is not a string makes every check fail closed.
    ['replaces a deny entry with no readable path', 'UserDenyList', row(`${ALICE}:mail`, 'k', { description: 'x' }), row(`${ALICE}:mail`, 'k', { path: 'Payroll' }), true],
    ['replaces a deny entry whose path is not a string', 'GlobalDenyList', row(`${TENANT}:mail`, 'k', { path: true }), row(`${TENANT}:mail`, 'k', { path: 'Payroll' }), true],
    ['writes back a deny entry whose path is not a string', 'GlobalDenyList', row(`${TENANT}:mail`, 'k', { path: 'Payroll' }), row(`${TENANT}:mail`, 'k', { path: true }), false],
    ['an unknown setting', 'serviceSettings', null, row(TENANT, 'somethingNew', { value: 'x' }), true],
    // A value the enforcing code cannot parse is enforced as restricted, so replacing it may loosen.
    ['replaces unreadable allowed sites with none', 'serviceSettings', row(TENANT, 'allowedSites', { sites: 'not json' }), null, true],
    ['replaces unreadable allowed sites with an empty list', 'serviceSettings', row(TENANT, 'allowedSites', { sites: '{"id":"a"}' }), row(TENANT, 'allowedSites', { sites: '[]' }), true],
    ['replaces unreadable enabled services', 'serviceSettings', row(TENANT, 'enabledServices', { services: '["mail"' }), row(TENANT, 'enabledServices', { services: '["mail"]' }), true],
    ['replaces unreadable read-only services', 'serviceSettings', row(TENANT, 'readOnlyServices', { services: 'calendar' }), null, true],
    ['replaces an unreadable agent key policy', 'serviceSettings', row(TENANT, 'agentKeyPolicy', { policy: '{allowKeys:false}' }), null, true],
    ['replaces unreadable user overrides', 'UserServiceOverrides', row(TENANT, ALICE, { disabledServices: '"mail"' }), null, true],
    ['replaces an unreadable mail config', 'UserMailConfig', row(TENANT, BOB, { config: '{disable_mail_indexing:true' }), row(TENANT, BOB, { config: '{"disable_mail_indexing":true}' }), true],
    ['replaces a mail config that parses to null', 'UserMailConfig', row(TENANT, BOB, { config: 'null' }), null, true],
    ['writes back an unreadable value', 'serviceSettings', row(TENANT, 'allowedSites', { sites: '[{"id":"a","name":"A"}]' }), row(TENANT, 'allowedSites', { sites: 'not json' }), false],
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
