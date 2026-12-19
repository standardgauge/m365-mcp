/**
 * read_message `includeHeaders`: the opt-in that adds a message's internet headers.
 *
 * Covers both surfaces that serve read_message:
 *   1. The MCP tool (/api/mcp JSON-RPC): without the flag the result is exactly what
 *      it was (the Graph message, no header fetch); with it, every header Graph
 *      returns comes back under internetMessageHeaders, in order. A message refused
 *      by the deny list never has its headers read.
 *   2. The REST route (GET /api/mail/messages/{id}?includeHeaders=true), which the
 *      manifest names as read_message's endpoint.
 * Plus the manifest/tools/list schema sync for the new parameter.
 *
 * All Graph, auth, and storage dependencies are mocked.
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

// ── Mock declarations ────────────────────────────────────────────────────────

const mockAuthenticateRequest = jest.fn<() => Promise<unknown>>();
const mockIsPathDenied = jest.fn<(t: string, u: string, type: string, path: string) => Promise<boolean>>();
const mockResolveMailFolderName = jest.fn<() => Promise<string | null>>();

interface GraphCall {
  path: string;
  select?: string;
}
const graphCalls: GraphCall[] = [];
const mockGraphGet = jest.fn<(call: GraphCall) => Promise<unknown>>();

function makeChain(path: string) {
  const call: GraphCall = { path };
  const chain: Record<string, unknown> = {};
  for (const m of ['top', 'orderby', 'filter', 'expand', 'header', 'search']) chain[m] = () => chain;
  chain.select = (fields: string) => {
    call.select = fields;
    return chain;
  };
  chain.get = async () => {
    graphCalls.push(call);
    return mockGraphGet(call);
  };
  return chain;
}

jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: async () => new Set<string>() }));
jest.mock('../services/mailboxOwner.js', () => ({
  resolveDenySubject: (_g: unknown, callerId: string) => Promise.resolve(callerId),
}));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: () => mockAuthenticateRequest(),
}));
jest.mock('../services/tokenCache.js', () => ({
  getValidAccessTokenForSession: () => Promise.resolve('access-token'),
  getTenantIdFromSession: () => 'test-tenant',
  getTenantId: () => Promise.resolve('test-tenant'),
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: () => ({ api: (path: string) => makeChain(path) }),
}));
jest.mock('../services/denyList.js', () => ({
  filterDeniedPaths: (_t: unknown, _u: unknown, _s: unknown, items: unknown) => Promise.resolve(items),
  filterDeniedSearchHits: (_t: unknown, _u: unknown, _s: unknown, items: unknown) => Promise.resolve(items),
  isPathDenied: (...args: unknown[]) =>
    mockIsPathDenied(args[0] as string, args[1] as string, args[2] as string, args[3] as string),
}));
jest.mock('../services/containerResolver.js', () => ({
  resolveMailFolderName: () => mockResolveMailFolderName(),
  resolveDefaultCalendarId: () => Promise.resolve('cal'),
  resolveCalendarName: () => Promise.resolve('Calendar'),
  resolveContactParentFolder: () => Promise.resolve(null),
  resolveDefaultContactFolder: () => Promise.resolve(null),
  resolveSectionNotebook: () => Promise.resolve(null),
  normalizeContactFolderId: (_g: unknown, _u: unknown, id: string) => Promise.resolve(id),
}));
jest.mock('../services/sharepointFilter.js', () => ({
  filterAndDisambiguateSites: (sites: unknown) => sites,
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => Promise.resolve(['mail']),
  getReadOnlyServices: () => Promise.resolve([]),
  getAllowedSites: () => Promise.resolve([]),
}));
jest.mock('../services/userServiceOverrides.js', () => ({
  getUserServiceOverrides: () => Promise.resolve([]),
}));
jest.mock('../services/userEmailSettings.js', () => ({
  getUserEmailSettings: () => Promise.resolve({ emailOutputMode: 'draft' }),
  setUserEmailSettings: () => Promise.resolve(undefined),
}));
jest.mock('../services/userMailConfig.js', () => ({
  isMailIndexingDisabled: jest.fn<() => Promise<boolean>>().mockResolvedValue(false),
}));
jest.mock('../services/auditLog.js', () => ({ logAccess: jest.fn() }));
// The REST route's wrappers: policy enforcement has its own suites; here it only passes auth through.
jest.mock('../services/policyEnforcement.js', () => ({
  withPolicyEnforcement:
    (_service: string, h: (req: unknown, ctx: unknown, auth: unknown) => unknown) =>
    (req: unknown, ctx: unknown) =>
      h(req, ctx, { userId: 'test-user', session: { userId: 'test-user', tenantId: 'test-tenant' } }),
}));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (h: unknown) => h }));
jest.mock('../services/opaqueId.js', () => ({
  assertOpaqueId: jest.fn(),
  assertOpaqueIds: jest.fn(),
  encodeGraphId: (value: string) => encodeURIComponent(value),
  ValidationError: class ValidationError extends Error {},
}));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

// ── Import after mocks ──────────────────────────────────────────────────────

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import '../functions/mail/readMessage.js';

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
function handlerFor(name: string) {
  const reg = httpMock.mock.calls.find((call) => call[0] === name);
  if (!reg) throw new Error(`${name} handler was not registered`);
  return reg[1].handler;
}
const mcpHandler = handlerFor('mcpEndpoint');
const restHandler = handlerFor('readMessage');

const USER = 'test-user';
const AUTH = { userId: USER, session: { userId: USER, tenantId: 'test-tenant', accessToken: 'fake', sessionToken: 'sess' } };
const MESSAGE_ID = 'AAMkInboundMsgGuid001';
const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;

const MESSAGE = {
  id: MESSAGE_ID,
  subject: 'Quarterly review',
  from: { emailAddress: { address: 'sender@fabrikam.com' } },
  toRecipients: [{ emailAddress: { address: 'me@example.com' } }],
  body: { contentType: 'html', content: '<p>See attached.</p>' },
  parentFolderId: 'inbox-folder-id',
};

// Repeated names are legal (one Received per hop); every entry must come back, in order.
const HEADERS = [
  { name: 'Received', value: 'from mail.fabrikam.com (192.0.2.10) by mx.example.com; Thu, 17 Dec 2026 10:00:02 +0000' },
  { name: 'Received', value: 'from relay.fabrikam.com by mail.fabrikam.com; Thu, 17 Dec 2026 10:00:01 +0000' },
  { name: 'Authentication-Results', value: 'spf=pass smtp.mailfrom=fabrikam.com; dkim=pass header.d=fabrikam.com' },
  { name: 'X-Sending-Tool', value: 'example-mailer/2.1' },
];

function rpc(method: string, params: Record<string, unknown>) {
  const payload = { jsonrpc: '2.0', id: 1, method, params };
  const req = {
    method: 'POST',
    headers: new Map<string, string>(),
    json: () => Promise.resolve(payload),
    text: () => Promise.resolve(JSON.stringify(payload)),
  } as unknown as HttpRequest;
  return mcpHandler(req, ctx);
}

const callTool = (args: Record<string, unknown>) => rpc('tools/call', { name: 'read_message', arguments: args });

function toolResult(res: { jsonBody?: unknown }): { parsed: any; isError: boolean; text: string } {
  const body = res.jsonBody as { result?: { content?: Array<{ text: string }>; isError?: boolean } };
  const text = body.result?.content?.[0]?.text ?? '{}';
  const isError = body.result?.isError ?? false;
  return { parsed: isError ? null : JSON.parse(text), isError, text };
}

function restRequest(query: Record<string, string>): HttpRequest {
  return {
    query: { get: (k: string) => query[k] ?? null },
    params: { messageId: MESSAGE_ID },
    headers: new Map<string, string>(),
  } as unknown as HttpRequest;
}

const headerFetches = () => graphCalls.filter((c) => c.select?.includes('internetMessageHeaders'));

beforeEach(() => {
  jest.clearAllMocks();
  graphCalls.length = 0;
  mockAuthenticateRequest.mockResolvedValue(AUTH);
  mockIsPathDenied.mockResolvedValue(false);
  mockResolveMailFolderName.mockResolvedValue('Inbox');
  mockGraphGet.mockImplementation(async (call) => {
    if (call.select === 'internetMessageHeaders') return { id: MESSAGE_ID, internetMessageHeaders: HEADERS };
    return MESSAGE;
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// MCP tool
// ─────────────────────────────────────────────────────────────────────────────

describe('read_message MCP tool — includeHeaders', () => {
  it('without the flag returns the message unchanged and never asks Graph for headers', async () => {
    const { parsed, isError } = toolResult(await callTool({ messageId: MESSAGE_ID }));
    expect(isError).toBe(false);
    expect(parsed).toEqual(MESSAGE);
    expect(parsed).not.toHaveProperty('internetMessageHeaders');
    expect(headerFetches()).toHaveLength(0);
  });

  it('with includeHeaders false behaves as if it were absent', async () => {
    const { parsed } = toolResult(await callTool({ messageId: MESSAGE_ID, includeHeaders: false }));
    expect(parsed).toEqual(MESSAGE);
    expect(headerFetches()).toHaveLength(0);
  });

  it('with includeHeaders true adds every header name and value Graph returns, in order', async () => {
    const { parsed, isError } = toolResult(await callTool({ messageId: MESSAGE_ID, includeHeaders: true }));
    expect(isError).toBe(false);
    expect(parsed.internetMessageHeaders).toEqual(HEADERS);
    // The rest of the message is untouched.
    const { internetMessageHeaders: _h, ...rest } = parsed;
    expect(rest).toEqual(MESSAGE);
    expect(headerFetches()).toEqual([{ path: `/me/messages/${MESSAGE_ID}`, select: 'internetMessageHeaders' }]);
  });

  it('reads headers from the named mailbox', async () => {
    await callTool({ messageId: MESSAGE_ID, mailboxId: 'shared@example.com', includeHeaders: true });
    expect(headerFetches().map((c) => c.path)).toEqual([`/users/shared@example.com/messages/${MESSAGE_ID}`]);
  });

  it('returns an empty list when Graph has no headers for the message', async () => {
    mockGraphGet.mockImplementation(async (call) => (call.select === 'internetMessageHeaders' ? { id: MESSAGE_ID } : MESSAGE));
    const { parsed } = toolResult(await callTool({ messageId: MESSAGE_ID, includeHeaders: true }));
    expect(parsed.internetMessageHeaders).toEqual([]);
  });

  it('does not read headers of a message in a deny-listed folder', async () => {
    mockResolveMailFolderName.mockResolvedValue('Payroll');
    mockIsPathDenied.mockResolvedValue(true);
    const { isError, text } = toolResult(await callTool({ messageId: MESSAGE_ID, includeHeaders: true }));
    expect(isError).toBe(true);
    expect(text).toContain('deny list');
    expect(text).not.toContain('Received');
    expect(headerFetches()).toHaveLength(0);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// REST route
// ─────────────────────────────────────────────────────────────────────────────

describe('GET /api/mail/messages/{id} — includeHeaders', () => {
  it('without the query parameter returns no internetMessageHeaders field', async () => {
    const res = await restHandler(restRequest({}), ctx);
    expect(res.status).toBe(200);
    expect(res.jsonBody).not.toHaveProperty('internetMessageHeaders');
    expect(headerFetches()).toHaveLength(0);
  });

  it('with includeHeaders=true returns every header', async () => {
    const res = await restHandler(restRequest({ includeHeaders: 'true' }), ctx);
    expect(res.status).toBe(200);
    expect((res.jsonBody as { internetMessageHeaders: unknown }).internetMessageHeaders).toEqual(HEADERS);
  });

  it('does not read headers of a message in a deny-listed folder', async () => {
    mockIsPathDenied.mockResolvedValue(true);
    const res = await restHandler(restRequest({ includeHeaders: 'true' }), ctx);
    expect(res.status).toBe(403);
    expect(headerFetches()).toHaveLength(0);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// Manifest
// ─────────────────────────────────────────────────────────────────────────────

describe('read_message schema', () => {
  it('getManifest() and live tools/list both expose includeHeaders as an optional boolean', async () => {
    const { getManifest } = await import('../mcp/toolManifest.js');
    const manifest = getManifest() as { tools: Array<{ name: string; inputSchema: any }> };
    const res = await rpc('tools/list', {});
    const listed = (res.jsonBody as { result: { tools: Array<{ name: string; inputSchema: any }> } }).result.tools;
    for (const schema of [manifest.tools, listed].map((tools) => tools.find((t) => t.name === 'read_message')!.inputSchema)) {
      expect(schema.properties.includeHeaders.type).toBe('boolean');
      expect(schema.required).not.toContain('includeHeaders');
      expect(Object.keys(schema.properties).sort()).toEqual(['includeHeaders', 'mailboxId', 'messageId']);
    }
  });
});
