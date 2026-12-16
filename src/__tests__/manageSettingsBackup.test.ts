/**
 * The console's settings backup routes: who can reach them, and the
 * preview-then-confirm flow, over the real services and an in-memory store.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

const mockConsoleAuth = jest.fn<() => Promise<unknown>>();
const mockIsAdmin = jest.fn<() => Promise<boolean>>();
jest.mock('../services/authMiddleware.js', () => ({
  authenticateConsoleRequest: () => mockConsoleAuth(),
  authorizeAdmin: () => mockIsAdmin(),
}));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (h: unknown) => h }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { app } from '@azure/functions';
import '../functions/admin/manageSettingsBackup.js';
import { memoryTables } from './fixtures/memoryTables';
import { MemorySnapshotStore, setSnapshotStoreForTests } from '../services/settingsSnapshotStore.js';
import { flushSettingsBackup, resetSettingsBackupStateForTests } from '../services/settingsBackup.js';
import { getEmailOutputModePolicy, setEmailOutputModePolicy } from '../services/userEmailSettings.js';
import { acquireRestoreLock } from '../services/settingsWriteLock.js';

type Handler = (req: HttpRequest, ctx: InvocationContext) => Promise<{ status: number; jsonBody?: Record<string, unknown> }>;
const routes = new Map<string, Handler>(
  (app.http as unknown as jest.Mock).mock.calls.map((c) => {
    const opts = c[1] as { route: string; handler: Handler };
    return [opts.route, opts.handler];
  }),
);
const ctx = { error: jest.fn() } as unknown as InvocationContext;
const req = (body?: unknown) => ({ json: async () => body ?? {} }) as unknown as HttpRequest;
const call = (route: string, body?: unknown) => routes.get(`api/manage/settings-backup${route}`)!(req(body), ctx);

const SESSION = { userId: 'admin', email: 'admin@fabrikam.com', tenantId: 'tenant-a' };
let store: MemorySnapshotStore;

beforeEach(() => {
  memoryTables.clear();
  store = new MemorySnapshotStore();
  setSnapshotStoreForTests(store);
  resetSettingsBackupStateForTests();
  mockConsoleAuth.mockResolvedValue({ userId: 'admin', session: SESSION });
  mockIsAdmin.mockResolvedValue(true);
  jest.spyOn(console, 'log').mockImplementation(() => undefined);
});

afterEach(() => jest.restoreAllMocks());

describe('access', () => {
  it('refuses a request with no console session, which is every agent key and installed client', async () => {
    mockConsoleAuth.mockResolvedValue(null);
    for (const route of ['', '/snapshot', '/preview', '/restore']) {
      expect((await call(route, {})).status).toBe(401);
    }
  });

  it('refuses a signed-in user who is not a Global Administrator', async () => {
    mockIsAdmin.mockResolvedValue(false);
    for (const route of ['', '/snapshot', '/preview', '/restore']) {
      expect((await call(route, {})).status).toBe(403);
    }
  });

  it('says so when backup is not configured', async () => {
    setSnapshotStoreForTests(null);
    expect((await call('')).jsonBody).toMatchObject({ configured: false });
    expect((await call('/preview', { at: new Date().toISOString() })).status).toBe(409);
  });
});

describe('preview and restore', () => {
  it('shows the age of the last snapshot and restores to a chosen time after confirmation', async () => {
    await setEmailOutputModePolicy('tenant-a', { scope: 'tenant' }, true, 'admin');
    await flushSettingsBackup();
    const chosen = new Date(Date.now() + 1).toISOString();
    await new Promise((r) => setTimeout(r, 5));
    await setEmailOutputModePolicy('tenant-a', { scope: 'tenant' }, false, 'admin');
    await flushSettingsBackup();

    const status = await call('');
    expect(status.jsonBody).toMatchObject({ configured: true, changeWithoutSnapshot: false });
    expect((status.jsonBody!.lastSnapshot as { ageSeconds: number }).ageSeconds).toBeGreaterThanOrEqual(0);

    const preview = await call('/preview', { at: chosen });
    expect(preview.status).toBe(200);
    const plan = preview.jsonBody as { snapshot: { name: string }; currentDigest: string; changes: Array<{ loosens: boolean; table: string }> };
    expect(plan.changes).toEqual([expect.objectContaining({ table: 'EmailOutputModePolicy', loosens: false })]);

    expect((await call('/restore', { snapshot: plan.snapshot.name })).status).toBe(400);
    const restored = await call('/restore', { snapshot: plan.snapshot.name, currentDigest: plan.currentDigest });
    expect(restored.status).toBe(200);
    expect((await getEmailOutputModePolicy('tenant-a', { scope: 'tenant' })).enforceDraft).toBe(true);
  });

  it('refuses an unacknowledged loosening and a stale preview with 409', async () => {
    await setEmailOutputModePolicy('tenant-a', { scope: 'tenant' }, false, 'admin');
    await flushSettingsBackup();
    const chosen = new Date(Date.now() + 1).toISOString();
    await new Promise((r) => setTimeout(r, 5));
    await setEmailOutputModePolicy('tenant-a', { scope: 'tenant' }, true, 'admin');
    await flushSettingsBackup();

    const plan = (await call('/preview', { at: chosen })).jsonBody as { snapshot: { name: string }; currentDigest: string; loosening: number };
    expect(plan.loosening).toBe(1);
    expect((await call('/restore', { snapshot: plan.snapshot.name, currentDigest: plan.currentDigest })).status).toBe(409);
    expect((await call('/restore', { snapshot: plan.snapshot.name, currentDigest: 'sha256:stale', acknowledgeLoosening: true })).status).toBe(409);
    expect((await call('/restore', { snapshot: plan.snapshot.name, currentDigest: plan.currentDigest, acknowledgeLoosening: true })).status).toBe(200);
    expect((await getEmailOutputModePolicy('tenant-a', { scope: 'tenant' })).enforceDraft).toBe(false);
  });

  it('takes a manual snapshot under the settings lease, and answers 409 while a restore holds it', async () => {
    const lease = await acquireRestoreLock('other-admin@fabrikam.com');
    const refused = (await call('/snapshot')) as { status: number; headers?: Record<string, string>; jsonBody?: Record<string, unknown> };
    expect(refused.status).toBe(409);
    expect(refused.headers).toMatchObject({ 'Retry-After': '30' });
    expect(String(refused.jsonBody?.error)).toMatch(/restore is in progress/);
    await lease.release();
    const taken = await call('/snapshot');
    expect(taken.status).toBe(200);
    expect(String(taken.jsonBody?.name)).toMatch(/_manual_/);
  });

  it('rejects a preview time that is not a time, and one before every snapshot', async () => {
    expect((await call('/preview', { at: 'yesterday-ish' })).status).toBe(400);
    expect((await call('/preview', { at: '2000-01-01T00:00:00Z' })).status).toBe(404);
  });
});
