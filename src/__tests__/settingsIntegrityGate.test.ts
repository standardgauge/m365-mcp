/**
 * Where the settings integrity refusal (services/settingsIntegrity.ts) is
 * enforced: the MCP tools/call dispatcher and the REST policy wrapper refuse
 * and audit it, and the admin endpoint stays usable so the settings can be
 * restored or confirmed. The check itself is covered in settingsIntegrity.test.ts.
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import type { AuthResult } from '../services/authMiddleware.js';
import type { SettingsIntegrity } from '../services/settingsIntegrity.js';

const TENANT = 'gate-tenant';
const USER = 'gate-user';
const SESSION = { userId: USER, tenantId: TENANT, email: 'gate@test' };
const AUTH = { userId: USER, session: SESSION } as unknown as AuthResult;

const mockEnforce = jest.fn<(tenantId: string) => Promise<void>>();
const mockGetIntegrity = jest.fn<(tenantId: string) => Promise<SettingsIntegrity>>();
const mockConfirm = jest.fn<(tenantId: string, by: string) => Promise<SettingsIntegrity>>();
const mockLogAccess = jest.fn<(entry: Record<string, unknown>) => void>();
const mockIsAdmin = jest.fn<() => Promise<boolean>>();
const graphCalls: string[] = [];

jest.mock('../services/settingsIntegrity.js', () => ({
  ...jest.requireActual<object>('../services/settingsIntegrity.js'),
  enforceSettingsIntegrity: (t: string) => mockEnforce(t),
  getSettingsIntegrity: (t: string) => mockGetIntegrity(t),
  confirmSettings: (t: string, by: string) => mockConfirm(t, by),
}));

jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: async () => AUTH,
  authenticateConsoleRequest: async () => AUTH,
  authorizeAdmin: async () => mockIsAdmin(),
  checkGlobalAdmin: async () => mockIsAdmin(),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: async () => ['mail', 'sharepoint'],
  getReadOnlyServices: async () => [],
  getAllowedSites: async () => [],
}));
jest.mock('../services/userServiceOverrides.js', () => ({
  isServiceDisabledForUser: async () => false,
  getUserServiceOverrides: async () => [],
}));
jest.mock('../services/userMailConfig.js', () => ({ isMailIndexingDisabled: async () => false }));
jest.mock('../services/userEmailSettings.js', () => ({
  getUserEmailSettings: async () => ({ emailOutputMode: 'draft' }),
  setUserEmailSettings: async () => undefined,
}));
jest.mock('../services/denyList.js', () => ({
  ...jest.requireActual<object>('../services/denyList.js'),
  isPathDenied: async () => false,
  filterDeniedPaths: async (_t: unknown, _u: unknown, _type: unknown, items: unknown[]) => items,
  loadDeniedPaths: async () => [],
}));
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: async () => new Set<string>() }));
jest.mock('../services/auditLog.js', () => ({
  ...jest.requireActual<object>('../services/auditLog.js'),
  logAccess: (e: Record<string, unknown>) => mockLogAccess(e),
}));
jest.mock('../services/tokenCache.js', () => ({
  getTenantId: async () => TENANT,
  getTenantIdFromSession: (s: { tenantId?: string }) => s?.tenantId ?? TENANT,
  getValidAccessTokenForSession: async () => 'fake-token',
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: () => ({
    api: (path: string) => {
      const b: Record<string, unknown> = {};
      for (const m of ['select', 'top', 'filter', 'expand', 'header', 'orderby']) b[m] = () => b;
      b.get = async () => { graphCalls.push(path); return { value: [] }; };
      return b;
    },
  }),
}));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import '../functions/admin/manageSettingsIntegrity.js';
import { withPolicyEnforcement } from '../services/policyEnforcement.js';
import { SettingsIntegrityError, SETTINGS_MISSING_MARKER } from '../services/settingsIntegrity.js';

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
function registered(name: string) {
  const reg = httpMock.mock.calls.find((c) => c[0] === name);
  if (!reg) throw new Error(`${name} was not registered`);
  return reg[1].handler;
}
const mcpHandler = registered('mcpEndpoint');
const adminHandler = registered('manageSettingsIntegrity');

const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;

const REFUSAL = `${SETTINGS_MISSING_MARKER} (Global deny list), so Microsoft 365 calls are refused until an administrator restores them or confirms them in the admin console.`;

function rpcRequest(body: unknown): HttpRequest {
  return {
    method: 'POST',
    headers: new Map<string, string>(),
    query: new URLSearchParams(),
    json: async () => body,
    text: async () => JSON.stringify(body),
  } as unknown as HttpRequest;
}

async function callTool(name: string, args: Record<string, unknown>) {
  const res = await mcpHandler(rpcRequest({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name, arguments: args } }), ctx);
  const body = res.jsonBody as { result?: { content?: Array<{ text: string }>; isError?: boolean } };
  return { text: body.result?.content?.[0]?.text ?? '', isError: body.result?.isError ?? false };
}

function restRequest(method = 'GET'): HttpRequest {
  return {
    method,
    url: 'https://example.test/api/mail/folders',
    query: new URLSearchParams(),
    params: {},
    headers: new Map<string, string>(),
  } as unknown as HttpRequest;
}

function adminRequest(method: string, body?: unknown): HttpRequest {
  return { method, headers: new Map<string, string>(), query: new URLSearchParams(), json: async () => body ?? {} } as unknown as HttpRequest;
}

beforeEach(() => {
  jest.clearAllMocks();
  graphCalls.length = 0;
  mockEnforce.mockResolvedValue(undefined);
  mockIsAdmin.mockResolvedValue(true);
});

describe('MCP tools/call', () => {
  it('refuses every tool while settings are missing, says why, and audits it', async () => {
    mockEnforce.mockRejectedValue(new SettingsIntegrityError(REFUSAL, 403));

    const res = await callTool('list_mailboxes', {});

    expect(res.isError).toBe(true);
    expect(res.text).toBe(REFUSAL);
    expect(mockEnforce).toHaveBeenCalledWith(TENANT);
    expect(graphCalls).toEqual([]);
    expect(mockLogAccess).toHaveBeenCalledWith(expect.objectContaining({
      operation: 'list_mailboxes', result: 'denied', reason: REFUSAL, source: 'mcp',
    }));
  });

  it('runs the tool when settings are intact', async () => {
    const res = await callTool('list_mailboxes', {});
    expect(res.text).not.toContain(SETTINGS_MISSING_MARKER);
    expect(graphCalls.length).toBeGreaterThan(0);
  });
});

describe('REST policy wrapper', () => {
  it('refuses a data route while settings are missing and never runs the handler', async () => {
    mockEnforce.mockRejectedValue(new SettingsIntegrityError(REFUSAL, 403));
    const inner = jest.fn(async () => ({ status: 200 }));

    const res = await withPolicyEnforcement('mail', inner)(restRequest(), ctx);

    expect(res.status).toBe(403);
    expect(res.jsonBody).toEqual({ error: REFUSAL });
    expect(inner).not.toHaveBeenCalled();
    expect(mockLogAccess).toHaveBeenCalledWith(expect.objectContaining({ result: 'denied', reason: REFUSAL, source: 'http' }));
  });

  it('answers 503 when the check could not read storage', async () => {
    mockEnforce.mockRejectedValue(new SettingsIntegrityError('could not be checked', 503));
    const inner = jest.fn(async () => ({ status: 200 }));
    const res = await withPolicyEnforcement('mail', inner)(restRequest(), ctx);
    expect(res.status).toBe(503);
    expect(inner).not.toHaveBeenCalled();
  });

  it('runs the handler when settings are intact', async () => {
    const inner = jest.fn(async () => ({ status: 200 }));
    const res = await withPolicyEnforcement('mail', inner)(restRequest(), ctx);
    expect(res.status).toBe(200);
    expect(inner).toHaveBeenCalled();
  });
});

describe('admin endpoint', () => {
  const MISSING: SettingsIntegrity = { status: 'missing', missing: [{ id: 'globalDenyList', table: 'GlobalDenyList', label: 'Global deny list' }] };

  it('shows the administrator what is missing while calls are refused', async () => {
    mockEnforce.mockRejectedValue(new SettingsIntegrityError(REFUSAL, 403));
    mockGetIntegrity.mockResolvedValue(MISSING);
    const res = await adminHandler(adminRequest('GET'), ctx);
    expect(res.status).toBe(200);
    expect(res.jsonBody).toEqual(MISSING);
    expect(mockEnforce).not.toHaveBeenCalled();
  });

  it('confirms, and audits which rows were written back', async () => {
    mockConfirm.mockResolvedValue({ status: 'ok', missing: MISSING.missing, confirmedBy: USER });
    const res = await adminHandler(adminRequest('POST', { confirm: true }), ctx);
    expect(res.status).toBe(200);
    expect(mockConfirm).toHaveBeenCalledWith(TENANT, USER);
    expect(mockLogAccess).toHaveBeenCalledWith(expect.objectContaining({
      operation: 'policy.settings.confirm',
      result: 'allowed',
      before: JSON.stringify({ missing: ['globalDenyList'] }),
    }));
  });

  it('refuses a confirmation without an explicit body', async () => {
    const res = await adminHandler(adminRequest('POST', {}), ctx);
    expect(res.status).toBe(400);
    expect(mockConfirm).not.toHaveBeenCalled();
  });

  it('is for Global Administrators only', async () => {
    mockIsAdmin.mockResolvedValue(false);
    expect((await adminHandler(adminRequest('GET'), ctx)).status).toBe(403);
    expect((await adminHandler(adminRequest('POST', { confirm: true }), ctx)).status).toBe(403);
    expect(mockConfirm).not.toHaveBeenCalled();
  });
});
