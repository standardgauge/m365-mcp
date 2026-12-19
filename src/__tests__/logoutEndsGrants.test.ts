/**
 * Signing out everywhere ends the person's index grant along with their
 * sessions. The grant goes first, so a failure leaves the sessions in place to
 * retry with rather than a signed-out person whose grant still works. With
 * grants off, logout is unchanged and never touches the grant store.
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import type { AuthResult } from '../services/authMiddleware.js';

const order: string[] = [];
const mockAuthenticateRequest = jest.fn<(req: HttpRequest) => Promise<AuthResult | null>>();
const mockDeleteAllUserSessions = jest.fn<(userId: string) => Promise<void>>();
const mockEndGrantsForOwner = jest.fn<(tenantId: string | undefined, ownerId: string) => Promise<void>>();

jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: (req: unknown) => mockAuthenticateRequest(req as HttpRequest),
}));
jest.mock('../services/tokenCache.js', () => ({
  deleteAllUserSessions: (userId: unknown) => mockDeleteAllUserSessions(userId as string),
}));
jest.mock('../services/indexGrants/grantStore.js', () => ({
  endGrantsForOwner: (tenantId: unknown, ownerId: unknown) => mockEndGrantsForOwner(tenantId as string | undefined, ownerId as string),
}));
jest.mock('../services/consoleSession.js', () => ({
  checkBrowserOrigin: () => ({ ok: true }),
  expiredConsoleCookie: () => ({ name: 'mcp_console', value: '', maxAge: 0 }),
}));
jest.mock('../services/frontendUrl.js', () => ({
  resolveFrontendUrl: () => 'https://app.example.com/',
}));
jest.mock('../services/auditLog.js', () => ({
  logAccess: jest.fn(),
  auditActor: (s: { userId: string }) => ({ tenantId: 't', userId: s.userId, userEmail: 'u@fabrikam.com' }),
}));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

import { app } from '@azure/functions';
import '../functions/auth/logout.js';
import { INDEX_GRANTS_ENV } from '../services/indexGrants/config.js';

type Response = { status: number; headers?: Record<string, string>; cookies?: Array<{ name: string }> };
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: { handler: (req: HttpRequest, ctx: InvocationContext) => Promise<Response> }) => void>;
const logout = httpMock.mock.calls.find((c) => c[0] === 'authLogout')![1].handler;

const AUTH = { userId: 'user-1', session: { userId: 'user-1', tenantId: 'tenant-a', homeAccountId: 'home-1' } } as unknown as AuthResult;
const req = () => ({ method: 'POST', headers: new Map<string, string>() }) as unknown as HttpRequest;
const ctx = () => ({ error: jest.fn(), warn: jest.fn(), log: jest.fn() }) as unknown as InvocationContext;

beforeEach(() => {
  jest.clearAllMocks();
  order.length = 0;
  mockAuthenticateRequest.mockResolvedValue(AUTH);
  mockDeleteAllUserSessions.mockImplementation(async () => { order.push('sessions'); });
  mockEndGrantsForOwner.mockImplementation(async () => { order.push('grant'); });
});

afterAll(() => {
  delete process.env[INDEX_GRANTS_ENV];
});

it('with grants off, signs out as before and never touches the grant store', async () => {
  delete process.env[INDEX_GRANTS_ENV];
  const res = await logout(req(), ctx());
  expect(res.status).toBe(303);
  expect(mockEndGrantsForOwner).not.toHaveBeenCalled();
  expect(order).toEqual(['sessions']);
});

it('with grants on, ends the grant before the sessions', async () => {
  process.env[INDEX_GRANTS_ENV] = 'true';
  const res = await logout(req(), ctx());
  expect(res.status).toBe(303);
  expect(mockEndGrantsForOwner).toHaveBeenCalledWith('tenant-a', 'user-1');
  expect(order).toEqual(['grant', 'sessions']);
});

it('when the grant can\'t be ended, answers 503 and leaves the person signed in to retry', async () => {
  process.env[INDEX_GRANTS_ENV] = 'true';
  mockEndGrantsForOwner.mockRejectedValue(new Error('stop record unavailable'));
  const res = await logout(req(), ctx());
  expect(res.status).toBe(503);
  expect(res.headers?.['Retry-After']).toBeDefined();
  expect(res.cookies).toBeUndefined();
  expect(mockDeleteAllUserSessions).not.toHaveBeenCalled();
});
