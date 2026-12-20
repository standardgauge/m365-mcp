/**
 * search_by_meaning on the MCP surface (mcpEndpoint.ts, toolManifest.ts).
 *
 * Covered:
 *
 *   - off by default: with SEARCH_BY_MEANING_ENABLED unset (or anything but
 *     `true`) tools/list and the manifest are exactly what they were, and a
 *     call is an unknown tool;
 *   - on: the tool is listed when mail or SharePoint is open to the caller and
 *     their key, hidden when neither is, and both discovery surfaces declare
 *     the same parameters;
 *   - on, with no backend reachable, a call gives the keyword answer with its
 *     reason rather than an error;
 *   - tags: with SEARCH_BY_MEANING_TAGS_ENABLED off the schema and manifest are
 *     what they were and `tags` is refused as unsupported; on, both surfaces
 *     declare `tags`, and a call takes it.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

const mockAuthenticateRequest = jest.fn<() => Promise<unknown>>();
const mockEnabled = jest.fn<() => Promise<string[]>>();

jest.mock('../services/labelPolicy.js', () => ({
  loadBlockedLabelIds: async () => new Set<string>(),
  loadAdministratorBlockedLabelIds: async () => new Set<string>(),
}));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({ authenticateRequest: () => mockAuthenticateRequest() }));
jest.mock('../services/tokenCache.js', () => ({
  getValidAccessTokenForSession: () => Promise.resolve('access-token'),
  getTenantIdFromSession: () => 'tenant-1',
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: () => ({
    api: () => {
      const chain: Record<string, unknown> = {};
      for (const m of ['select', 'expand', 'top', 'filter', 'search', 'orderby', 'header']) chain[m] = () => chain;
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

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import { getManifest, TOOLS } from '../mcp/toolManifest.js';

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
const registration = httpMock.mock.calls.find((call) => call[0] === 'mcpEndpoint');
if (!registration) throw new Error('mcpEndpoint handler was not registered');
const handler = registration[1].handler;

const USER = '0b6f1a52-6a8f-4f5e-9b1e-2f6a6c1d9e01';
const AUTH = { userId: USER, session: { userId: USER, tenantId: 'tenant-1', email: 'u@fabrikam.com', accessToken: 'fake', sessionToken: 'sess' } };

function rpc(method: string, params: Record<string, unknown> = {}) {
  const body = { jsonrpc: '2.0', id: 1, method, params };
  const req = {
    method: 'POST',
    headers: new Map<string, string>(),
    json: () => Promise.resolve(body),
    text: () => Promise.resolve(JSON.stringify(body)),
  } as unknown as HttpRequest;
  const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;
  return handler(req, ctx);
}

async function listed(): Promise<Array<{ name: string; inputSchema: any }>> {
  const res = await rpc('tools/list');
  return (res.jsonBody as { result: { tools: Array<{ name: string; inputSchema: unknown }> } }).result.tools;
}

const names = (tools: Array<{ name: string }>) => tools.map((t) => t.name);

beforeEach(() => {
  delete process.env.SEARCH_BY_MEANING_ENABLED;
  delete process.env.SEARCH_BY_MEANING_TAGS_ENABLED;
  delete process.env.SEARCH_BY_MEANING_INDEX_URL;
  delete process.env.SEARCH_BY_MEANING_INDEX_AUDIENCE;
  mockAuthenticateRequest.mockResolvedValue(AUTH);
  mockEnabled.mockResolvedValue(['mail', 'sharepoint']);
});

afterAll(() => {
  delete process.env.SEARCH_BY_MEANING_ENABLED;
  delete process.env.SEARCH_BY_MEANING_TAGS_ENABLED;
});

describe('off by default', () => {
  it.each([undefined, '', 'false', '1', 'yes'])('SEARCH_BY_MEANING_ENABLED=%p changes nothing', async (value) => {
    delete process.env.SEARCH_BY_MEANING_ENABLED;
    const baseline = await listed();
    const baselineManifest = getManifest();
    if (value !== undefined) process.env.SEARCH_BY_MEANING_ENABLED = value;
    const tools = await listed();
    expect(tools).toEqual(baseline);
    expect(names(tools)).not.toContain('search_by_meaning');
    expect(getManifest()).toEqual(baselineManifest);
    expect((getManifest() as { tools: Array<{ name: string }> }).tools.map((t) => t.name)).toEqual(TOOLS.map((t) => t.name));

    const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'anything' } });
    expect(res.jsonBody).toEqual({ jsonrpc: '2.0', id: 1, error: { code: -32601, message: 'Unknown tool: search_by_meaning' } });
  });

  it('is unknown even to a caller who isn\'t signed in', async () => {
    mockAuthenticateRequest.mockResolvedValue(null);
    expect(names(await listed())).not.toContain('search_by_meaning');
  });
});

describe('on', () => {
  beforeEach(() => {
    process.env.SEARCH_BY_MEANING_ENABLED = 'true';
  });

  it('is listed, on both discovery surfaces, with the same parameters', async () => {
    const tools = await listed();
    const live = tools.find((t) => t.name === 'search_by_meaning');
    expect(live).toBeDefined();
    const manifest = (getManifest() as { tools: Array<{ name: string; inputSchema: { properties: Record<string, { type: string }>; required: string[] } }> }).tools;
    const entry = manifest.find((t) => t.name === 'search_by_meaning');
    expect(entry).toBeDefined();
    expect(Object.keys(entry!.inputSchema.properties).sort()).toEqual(Object.keys(live!.inputSchema.properties).sort());
    for (const [k, v] of Object.entries(entry!.inputSchema.properties)) expect(v.type).toBe(live!.inputSchema.properties[k].type);
    expect(live!.inputSchema.required).toEqual(['question']);
  });

  it('is listed with only one of mail and SharePoint on, and hidden with neither', async () => {
    mockEnabled.mockResolvedValue(['sharepoint']);
    expect(names(await listed())).toContain('search_by_meaning');
    mockEnabled.mockResolvedValue(['calendar']);
    expect(names(await listed())).not.toContain('search_by_meaning');
  });

  it('is hidden from a key that holds neither mail nor SharePoint', async () => {
    const agentKey = { keyId: 'k1', label: 'cal', policy: { services: ['calendar'], readOnlyServices: [], allowedSites: [] } };
    mockAuthenticateRequest.mockResolvedValue({ ...AUTH, session: { ...AUTH.session, agentKey } });
    expect(names(await listed())).not.toContain('search_by_meaning');
  });

  it('answers by keyword, with the reason, when no index is configured', async () => {
    const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'identity rollout' } });
    const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
    expect(result.isError).toBeUndefined();
    expect(JSON.parse(result.content[0].text)).toEqual(expect.objectContaining({ results: [], count: 0, answeredBy: 'keyword', keywordOnlyReason: 'nothing_indexed' }));
  });

  it('refuses with a reason code', async () => {
    const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'x'.repeat(1501) } });
    const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
    expect(result.isError).toBe(true);
    expect(result.content[0].text).toContain('Refused (question_too_long)');
  });
});

describe('tags', () => {
  beforeEach(() => {
    process.env.SEARCH_BY_MEANING_ENABLED = 'true';
  });

  const meaningSchema = async () => (await listed()).find((t) => t.name === 'search_by_meaning')!.inputSchema;
  const manifestEntry = () => (getManifest() as { tools: Array<{ name: string; inputSchema: { properties: Record<string, unknown> } }> }).tools.find((t) => t.name === 'search_by_meaning')!;

  it.each([undefined, '', 'false', 'yes'])('SEARCH_BY_MEANING_TAGS_ENABLED=%p changes neither surface', async (value) => {
    const baseline = await listed();
    const baselineManifest = getManifest();
    if (value !== undefined) process.env.SEARCH_BY_MEANING_TAGS_ENABLED = value;
    expect(await listed()).toEqual(baseline);
    expect(getManifest()).toEqual(baselineManifest);
    expect(Object.keys((await meaningSchema()).properties)).not.toContain('tags');
  });

  it('off, refuses a tags argument as unsupported, as before', async () => {
    const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'identity rollout', tags: ['Tailwind'] } });
    const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
    expect(result.isError).toBe(true);
    expect(result.content[0].text).toMatch(/^Unsupported parameter\(s\) for search_by_meaning: tags\./);
  });

  it('on, both surfaces declare tags, and only that changes', async () => {
    const before = await meaningSchema();
    process.env.SEARCH_BY_MEANING_TAGS_ENABLED = 'true';
    const after = await meaningSchema();
    expect(after.properties.tags).toEqual(expect.objectContaining({ type: 'array', items: { type: 'string' }, maxItems: 10 }));
    const { tags: _tags, ...rest } = after.properties;
    expect(rest).toEqual(before.properties);
    expect(after.required).toEqual(['question']);
    expect(manifestEntry().inputSchema.properties.tags).toEqual(expect.objectContaining({ type: 'array' }));
  });

  it('on, a call takes tags and answers', async () => {
    process.env.SEARCH_BY_MEANING_TAGS_ENABLED = 'true';
    const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'identity rollout', tags: ['Tailwind'] } });
    const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
    expect(result.isError).toBeUndefined();
    const answer = JSON.parse(result.content[0].text);
    expect(answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    expect(answer.notes).toContain('Tags could not be read just now, so none were used.');
  });

  it('on, refuses a malformed tags argument with a reason code', async () => {
    process.env.SEARCH_BY_MEANING_TAGS_ENABLED = 'true';
    for (const tags of ['Tailwind', [1], [''], Array.from({ length: 11 }, (_, i) => `t${i}`)]) {
      const res = await rpc('tools/call', { name: 'search_by_meaning', arguments: { question: 'identity rollout', tags } });
      const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
      expect(result.isError).toBe(true);
      expect(result.content[0].text).toContain('Refused (bad_argument)');
    }
  });
});
