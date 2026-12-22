/**
 * eval_search on the MCP surface (mcpEndpoint.ts, docs/eval-search.md).
 *
 * Covered:
 *
 *   - off by default: with EVAL_SEARCH_ENABLED unset (or anything but `true`)
 *     tools/list and the manifest are what they were, for a marked key too,
 *     and a call is an unknown tool;
 *   - on: listed only to an agent key marked for the evaluation's
 *     participant, and hidden from an unmarked key, a signed-in session and a
 *     marked key that holds neither mail nor SharePoint; to anyone it isn't
 *     listed for, a marked key without either service included, a call is an
 *     unknown tool;
 *   - the static manifest never names it, since it can't say who is marked;
 *   - no request to the index carries the caller's bearer: the index is asked
 *     with this server's managed identity token alone, and neither the agent
 *     key the call came with nor the caller's Graph token appears in any
 *     header or body sent to it.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

const mockAuthenticateRequest = jest.fn<() => Promise<unknown>>();
const mockEnabled = jest.fn<() => Promise<string[]>>();

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/labelPolicy.js', () => ({
  loadBlockedLabelIds: async () => new Set<string>(),
  loadAdministratorBlockedLabelIds: async () => new Set<string>(),
}));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({ authenticateRequest: () => mockAuthenticateRequest() }));
jest.mock('../services/tokenCache.js', () => ({
  getValidAccessTokenForSession: () => Promise.resolve(GRAPH_TOKEN),
  getTenantIdFromSession: () => 'tenant-1',
}));
const graphPaths: string[] = [];
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: () => ({
    api: (path: string) => {
      graphPaths.push(path);
      const chain: Record<string, unknown> = {};
      for (const m of ['select', 'expand', 'top', 'filter', 'search', 'orderby', 'header', 'option']) chain[m] = () => chain;
      chain.get = () => Promise.resolve({ value: [] });
      chain.post = () => Promise.resolve({ value: [] });
      return chain;
    },
  }),
}));
jest.mock('../services/denyList.js', () => ({
  filterDeniedPaths: (_t: unknown, _u: unknown, _s: unknown, items: unknown) => Promise.resolve(items),
  isPathDenied: () => Promise.resolve(false),
  denyListTier: () => Promise.resolve('allowed'),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => mockEnabled(),
  getReadOnlyServices: () => Promise.resolve([]),
  getAllowedSites: () => Promise.resolve([]),
}));
jest.mock('../services/settingsIntegrity.js', () => ({
  enforceSettingsIntegrity: () => Promise.resolve(),
  SettingsIntegrityError: class extends Error {},
}));
jest.mock('../services/userServiceOverrides.js', () => ({ getUserServiceOverrides: () => Promise.resolve([]) }));
jest.mock('../services/userMailConfig.js', () => ({ isMailIndexingDisabled: () => Promise.resolve(false) }));
jest.mock('../services/auditLog.js', () => ({ logAccess: jest.fn(), auditActor: () => ({}) }));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import { getManifest } from '../mcp/toolManifest.js';
import { memoryTables } from './fixtures/memoryTables';
import { setIndexEnrolment } from '../services/meaningSearch.js';
import { INDEX_PROTOCOL_VERSION, __resetMeaningBackendForTests } from '../services/meaningBackend.js';
import { __resetMeaningLimitsForTests } from '../services/meaningLimits.js';

const GRAPH_TOKEN = 'graph-access-token-of-the-caller';
const AGENT_KEY_TOKEN = 'm365k_the-participants-own-agent-key-value';
const MI_TOKEN = 'managed-identity-token-for-the-index';
const INDEX_URL = 'https://index.example.com';

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
const registration = httpMock.mock.calls.find((call) => call[0] === 'mcpEndpoint');
if (!registration) throw new Error('mcpEndpoint handler was not registered');
const handler = registration[1].handler;

const USER = '0b6f1a52-6a8f-4f5e-9b1e-2f6a6c1d9e01';
const POLICY = { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [] };
const SESSION = { userId: USER, tenantId: 'tenant-1', email: 'u@fabrikam.com', accessToken: GRAPH_TOKEN, sessionToken: 'sess' };
const MARKED = { userId: USER, session: { ...SESSION, agentKey: { keyId: 'k1', label: 'eval', policy: POLICY, evalParticipant: true } } };
const UNMARKED = { userId: USER, session: { ...SESSION, agentKey: { keyId: 'k2', label: 'other', policy: POLICY } } };
const BROWSER = { userId: USER, session: SESSION };

function rpc(method: string, params: Record<string, unknown> = {}) {
  const body = { jsonrpc: '2.0', id: 1, method, params };
  const req = {
    method: 'POST',
    // The call arrives with the participant's agent key as its bearer.
    headers: new Map<string, string>([['authorization', `Bearer ${AGENT_KEY_TOKEN}`]]),
    json: () => Promise.resolve(body),
    text: () => Promise.resolve(JSON.stringify(body)),
  } as unknown as HttpRequest;
  const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;
  return handler(req, ctx);
}

async function listedNames(): Promise<string[]> {
  const res = await rpc('tools/list');
  return (res.jsonBody as { result: { tools: Array<{ name: string }> } }).result.tools.map((t) => t.name);
}

const call = (args: Record<string, unknown> = { question: 'what did we agree on identity?' }) => rpc('tools/call', { name: 'eval_search', arguments: args });
const UNKNOWN = { jsonrpc: '2.0', id: 1, error: { code: -32601, message: 'Unknown tool: eval_search' } };

beforeEach(() => {
  delete process.env.EVAL_SEARCH_ENABLED;
  delete process.env.SEARCH_BY_MEANING_ENABLED;
  delete process.env.SEARCH_BY_MEANING_TAGS_ENABLED;
  mockAuthenticateRequest.mockResolvedValue(MARKED);
  mockEnabled.mockResolvedValue(['mail', 'sharepoint']);
});

afterAll(() => {
  delete process.env.EVAL_SEARCH_ENABLED;
});

describe('off by default', () => {
  it.each([undefined, '', 'false', '1', 'yes'])('EVAL_SEARCH_ENABLED=%p: nothing changes, for a marked key too', async (value) => {
    mockAuthenticateRequest.mockResolvedValue(UNMARKED);
    const baseline = await listedNames();
    const baselineManifest = getManifest();
    if (value !== undefined) process.env.EVAL_SEARCH_ENABLED = value;
    mockAuthenticateRequest.mockResolvedValue(MARKED);
    expect(await listedNames()).toEqual(baseline);
    expect(baseline).not.toContain('eval_search');
    expect(getManifest()).toEqual(baselineManifest);
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });
});

describe('on', () => {
  beforeEach(() => {
    process.env.EVAL_SEARCH_ENABLED = 'true';
  });

  it('is listed to a marked key, with tags as a parameter', async () => {
    const res = await rpc('tools/list');
    const tool = (res.jsonBody as { result: { tools: Array<{ name: string; inputSchema: { properties: Record<string, unknown> } }> } }).result.tools
      .find((t) => t.name === 'eval_search');
    expect(tool).toBeDefined();
    expect(Object.keys(tool!.inputSchema.properties).sort()).toEqual(['includeMail', 'question', 'since', 'siteIds', 'tags', 'until', 'useTags']);
  });

  it.each([
    ['an unmarked key', UNMARKED],
    ['a signed-in session', BROWSER],
  ])('is neither listed to nor callable by %s', async (_name, auth) => {
    mockAuthenticateRequest.mockResolvedValue(auth);
    expect(await listedNames()).not.toContain('eval_search');
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });

  it('is unknown to a caller who isn\'t signed in', async () => {
    mockAuthenticateRequest.mockResolvedValue(null);
    expect(await listedNames()).not.toContain('eval_search');
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });

  it('is neither listed to nor callable by a marked key that holds neither mail nor SharePoint', async () => {
    mockAuthenticateRequest.mockResolvedValue({ userId: USER, session: { ...MARKED.session, agentKey: { ...MARKED.session.agentKey, policy: { ...POLICY, services: ['calendar'] } } } });
    expect(await listedNames()).not.toContain('eval_search');
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });

  it('is unknown to a marked key when the tenant has neither mail nor SharePoint on', async () => {
    mockEnabled.mockResolvedValue(['calendar']);
    expect(await listedNames()).not.toContain('eval_search');
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });

  it('is unknown, not an error, when the settings that decide it can\'t be read', async () => {
    mockEnabled.mockRejectedValue(new Error('table unavailable'));
    expect((await call()).jsonBody).toEqual(UNKNOWN);
  });

  it('is never in the static manifest, which can\'t say who is marked', () => {
    expect((getManifest() as { tools: Array<{ name: string }> }).tools.map((t) => t.name)).not.toContain('eval_search');
  });

  it('leaves search_by_meaning as it was', async () => {
    expect(await listedNames()).not.toContain('search_by_meaning');
  });
});

describe('the caller\'s bearer stops here', () => {
  const sent: Array<{ url: string; headers: Record<string, string>; body: string }> = [];

  beforeEach(() => {
    process.env.EVAL_SEARCH_ENABLED = 'true';
    process.env.SEARCH_BY_MEANING_INDEX_URL = INDEX_URL;
    process.env.SEARCH_BY_MEANING_INDEX_AUDIENCE = 'api://index';
    process.env.IDENTITY_ENDPOINT = 'http://169.254.0.1/msi/token';
    process.env.IDENTITY_HEADER = 'identity-header';
    __resetMeaningBackendForTests();
    __resetMeaningLimitsForTests();
    memoryTables.clear();
    graphPaths.length = 0;
    sent.length = 0;
    setIndexEnrolment({ mailboxEnrolled: async () => true, enrolledSites: async () => [] });
    jest.spyOn(globalThis, 'fetch').mockImplementation(async (input, init) => {
      const url = String(input);
      if (url.startsWith('http://169.254.0.1/')) {
        return new Response(JSON.stringify({ access_token: MI_TOKEN, expires_on: Math.floor(Date.now() / 1000) + 3600 }));
      }
      const headers = Object.fromEntries(new Headers(init?.headers).entries());
      sent.push({ url, headers, body: String(init?.body ?? '') });
      const body = JSON.parse(String(init?.body)) as { partitions?: unknown[] };
      if (url === `${INDEX_URL}/find`) {
        return new Response(JSON.stringify({
          contract: INDEX_PROTOCOL_VERSION, ok: true,
          candidates: [{ partition: { kind: 'mailbox', owner: USER }, source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'gone-1', chunk: 0, rank: 1 }],
          partitions: (body.partitions ?? []).map((partition) => ({ partition, searched: true, lastSuccess: '2026-12-22T10:00:00Z', coverage: 100, firstPass: 'finished' })),
        }));
      }
      return new Response(JSON.stringify({ contract: INDEX_PROTOCOL_VERSION, ok: true, forgotten: 1 }));
    });
  });

  afterEach(() => {
    jest.restoreAllMocks();
    setIndexEnrolment(null);
    for (const k of ['SEARCH_BY_MEANING_INDEX_URL', 'SEARCH_BY_MEANING_INDEX_AUDIENCE', 'IDENTITY_ENDPOINT', 'IDENTITY_HEADER']) delete process.env[k];
    __resetMeaningBackendForTests();
  });

  it('asks the index with the managed identity\'s token alone, and nothing of the caller\'s', async () => {
    const res = await call();
    const text = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
    expect(text.isError).toBeUndefined();
    expect(JSON.parse(text.content[0].text)).toMatchObject({ answeredBy: 'meaning', results: [] });

    // find, then forget for the candidate the live read showed isn't in the caller's mailbox.
    expect(sent.map((s) => s.url)).toEqual([`${INDEX_URL}/find`, `${INDEX_URL}/forget`]);
    for (const request of sent) {
      expect(request.headers.authorization).toBe(`Bearer ${MI_TOKEN}`);
      const everything = JSON.stringify(request);
      for (const secret of [AGENT_KEY_TOKEN, GRAPH_TOKEN, SESSION.sessionToken]) expect(everything).not.toContain(secret);
    }
    // The caller's token went to Graph only, for the live read; no keyword search ran.
    expect(graphPaths).toContain('/me/messages/gone-1');
    expect(graphPaths).not.toContain('/search/query');
  });
});
