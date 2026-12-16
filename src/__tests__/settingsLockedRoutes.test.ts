/**
 * A settings write refused by the settings lease (settingsWriteLock.ts) is a
 * 409 Conflict on the HTTP routes, not a 500. Real routes, real services, the
 * real lease, over an in-memory Table Storage.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

const SESSION = { userId: 'admin', email: 'admin@fabrikam.com', tenantId: 'tenant-a' };
jest.mock('../services/authMiddleware.js', () => ({
  authenticateConsoleRequest: async () => ({ userId: 'admin', session: SESSION }),
  authorizeAdmin: async () => true,
  auditAdminRefusal: () => undefined,
  checkGlobalAdmin: async () => true,
}));
jest.mock('../services/tokenCache.js', () => ({
  getTenantId: async () => 'tenant-a',
  getTenantIdFromSession: () => 'tenant-a',
}));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (h: unknown) => h }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { app } from '@azure/functions';
import '../functions/admin/manageServices.js';
import '../functions/admin/getDenyList.js';
import { memoryTables } from './fixtures/memoryTables';
import { MemorySnapshotStore, setSnapshotStoreForTests } from '../services/settingsSnapshotStore.js';
import { resetSettingsBackupStateForTests } from '../services/settingsBackup.js';
import { acquireRestoreLock } from '../services/settingsWriteLock.js';

type Handler = (req: HttpRequest, ctx: InvocationContext) => Promise<{ status: number; headers?: Record<string, string>; jsonBody?: Record<string, unknown> }>;
const routes = new Map<string, Handler>(
  (app.http as unknown as jest.Mock).mock.calls.map((c) => {
    const opts = c[1] as { route: string; handler: Handler };
    return [opts.route, opts.handler];
  }),
);
const ctx = { error: jest.fn() } as unknown as InvocationContext;
const post = (route: string, body: unknown) =>
  routes.get(route)!({ method: 'POST', query: new URLSearchParams(), json: async () => body } as unknown as HttpRequest, ctx);

beforeEach(() => {
  memoryTables.clear();
  setSnapshotStoreForTests(new MemorySnapshotStore());
  resetSettingsBackupStateForTests();
  jest.spyOn(console, 'log').mockImplementation(() => undefined);
});

afterEach(() => {
  jest.restoreAllMocks();
  setSnapshotStoreForTests(undefined);
});

describe('a settings write during a restore', () => {
  it.each([
    ['api/manage/services', { readOnlyServices: ['mail'] }, 'serviceSettings'],
    ['api/manage/deny-list/global', { type: 'mail', path: 'Finance' }, 'GlobalDenyList'],
  ])('%s answers 409 with a Retry-After and writes nothing, then succeeds once the restore ends', async (route, body, table) => {
    const lease = await acquireRestoreLock('other-admin@fabrikam.com');
    const refused = await post(route, body);
    expect(refused.status).toBe(409);
    expect(refused.headers?.['Retry-After']).toBe('30');
    expect(String(refused.jsonBody?.error)).toMatch(/restore is in progress by other-admin/);
    expect(memoryTables.rows(table)).toHaveLength(0);

    await lease.release();
    expect((await post(route, body)).status).toBe(200);
    expect(memoryTables.rows(table)).toHaveLength(1);
  });
});
