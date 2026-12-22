/**
 * Tags in search_by_meaning, with two people on either side of a wall
 * (docs/search-by-meaning-tags.md).
 *
 * Avery works on one deal and Blake on another, and the firm's tag list has
 * an entry for each that only its own team can open, plus a client entry
 * both can. Both ask through the real MCP endpoint, the real search and the
 * real tag list read, against a fake Graph that trims list items by who may
 * open them (fixtures/twoPersonTenant.ts) and a fake index that holds every
 * item tagged by number.
 *
 * Each person must see only their own names: recognised in a question,
 * filtered by, and reported back. A name from the other side of the wall
 * must behave exactly like a name on no entry at all, in the answer, in what
 * goes to the index, and in every log line and audit row, so nothing says
 * that it exists.
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

// The world the mocks below read. Set in beforeEach.
var world: {
  tenant: TwoPersonTenant;
  index: TaggedIndex;
  keys: Map<string, string>;
  /** The agent key policy each key carries, when it carries one. */
  keyPolicies: Map<string, { services: string[]; readOnlyServices: string[]; allowedSites: Array<{ id: string; name: string }> }>;
  tenantAllowedSites: Array<{ id: string; name: string }>;
};

const mockLogAccess = jest.fn();
jest.mock('../services/auditLog.js', () => ({
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string; deviceLabel?: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email, deviceLabel: s.deviceLabel }),
}));
jest.mock('../services/labelPolicy.js', () => ({
  loadBlockedLabelIds: async () => new Set<string>(),
  loadAdministratorBlockedLabelIds: async () => new Set<string>(),
}));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: async (req: { headers: Map<string, string> }) => {
    const key = (req.headers.get('authorization') ?? '').replace(/^Bearer /, '');
    const userId = world.keys.get(key);
    if (!userId) return null;
    const person = world.tenant.people.get(userId)!;
    const policy = world.keyPolicies.get(key);
    const agentKey = policy ? { agentKey: { keyId: `id-${key}`, label: `label-${key}`, policy } } : {};
    return { userId, session: { userId, tenantId: TENANT, email: person.email, deviceLabel: `key-${person.name}`, accessToken: 'unused', sessionToken: key, ...agentKey } };
  },
}));
jest.mock('../services/tokenCache.js', () => ({
  getValidAccessTokenForSession: async (session: { userId: string }) => world.tenant.tokenFor(session.userId),
  getTenantIdFromSession: (session: { tenantId: string }) => session.tenantId,
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: (token: string) => world.tenant.client(token),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: async () => ['mail', 'sharepoint'],
  getReadOnlyServices: async () => [],
  getAllowedSites: async () => world.tenantAllowedSites,
}));
jest.mock('../services/settingsIntegrity.js', () => ({
  enforceSettingsIntegrity: () => Promise.resolve(),
  SettingsIntegrityError: class extends Error {},
}));
jest.mock('../services/userServiceOverrides.js', () => ({ getUserServiceOverrides: () => Promise.resolve([]) }));
jest.mock('../services/userMailConfig.js', () => ({ isMailIndexingDisabled: () => Promise.resolve(false) }));
jest.mock('../services/meaningBackend.js', () => {
  const actual = jest.requireActual<typeof import('../services/meaningBackend.js')>('../services/meaningBackend.js');
  return { ...actual, configuredBackend: () => new actual.IndexBackend((call, body, signal) => world.index.call(call as 'find' | 'forget', body, signal)) };
});
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { app } from '@azure/functions';
import { memoryTables } from './fixtures/memoryTables';
import { TwoPersonTenant } from './fixtures/twoPersonTenant';
import '../functions/mcp/mcpEndpoint.js';
import { __resetSiteOpenCacheForTests, setIndexEnrolment } from '../services/meaningSearch.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import { __resetMeaningLimitsForTests } from '../services/meaningLimits.js';
import { readTagList, TAG_COLUMNS } from '../services/tagList.js';

const TENANT = 'tenant-two-teams';
const SITE_DEALS = 'fabrikam.sharepoint.com,5a1e0003,0003';
const SITE_LISTS = 'fabrikam.sharepoint.com,5a1e0004,0004';
const LIST_ID = 'b3f0c6de-2a41-4c55-9d1e-7a0d4c1e0001';
const AVERY = '1d0a7c55-0f3e-4a8b-9a11-0000000000a1';
const BLAKE = '2e1b8d66-1a4f-4b9c-8b22-0000000000b2';
const KEY_A = 'm365k_test_avery';
const KEY_B = 'm365k_test_blake';
const INDEXED_AT = '2026-12-17T00:00:00Z';

/** One entry per side of the wall, and one both sides can open. Each name is a word nothing else uses. */
const TAGS = {
  avery: { number: 730_114_002, name: 'Project Larkspur', other: 'Larkspur', readers: [AVERY] },
  blake: { number: 418_550_917, name: 'Project Quennel', other: 'Quennel', readers: [BLAKE] },
  client: { number: 902_331_446, name: 'Tailwind Traders', other: 'Tailwind', readers: undefined },
} as const;
const NO_SUCH_TAG = 'Project Marrowby';

// ── The fake index ──

interface Entry {
  partition: { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };
  source: { kind: 'mail_folder'; folderId: string } | { kind: 'drive'; driveId: string };
  itemId: string;
  words: Set<string>;
  tags: Set<number>;
}

/**
 * Every item the sync copy would have indexed, each with the numbers it was
 * tagged under. It answers find honestly: items sharing a word with the
 * question, in the partitions sent, those carrying a filter tag first and
 * marked, the rest after them marked false.
 */
class TaggedIndex {
  readonly entries: Entry[] = [];
  readonly finds: Array<Record<string, unknown>> = [];

  add(e: Omit<Entry, 'words'> & { text: string }): void {
    this.entries.push({ ...e, words: new Set(e.text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []) });
  }

  async call(call: 'find' | 'forget', body: Record<string, unknown>, signal: AbortSignal): Promise<unknown> {
    signal.throwIfAborted();
    const sent = JSON.parse(JSON.stringify(body)) as Record<string, unknown>;
    if (call === 'forget') return { contract: INDEX_PROTOCOL_VERSION, ok: true };
    this.finds.push(sent);
    const partitions = sent.partitions as Entry['partition'][];
    const same = (a: Entry['partition'], b: Entry['partition']) => a.kind === b.kind && (a.kind === 'mailbox' ? a.owner === (b as { owner: string }).owner : a.site === (b as { site: string }).site);
    const wanted = new Set(String(sent.question).toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
    const filter = Array.isArray(sent.filterTags) ? new Set(sent.filterTags as number[]) : null;
    const hits = this.entries
      .filter((e) => partitions.some((p) => same(p, e.partition)))
      .filter((e) => [...wanted].some((w) => e.words.has(w)))
      .map((e) => ({ e, match: filter !== null && [...e.tags].some((t) => filter.has(t)) }));
    hits.sort((a, b) => Number(b.match) - Number(a.match));
    return {
      contract: INDEX_PROTOCOL_VERSION,
      ok: true,
      candidates: hits.slice(0, 50).map((h, i) => ({
        partition: h.e.partition, source: h.e.source, itemId: h.e.itemId, chunk: 0, rank: i + 1,
        ...(filter !== null ? { tagMatch: h.match } : {}),
      })),
      partitions: partitions.map((p) => ({ partition: p, searched: true, lastSuccess: INDEXED_AT, ...(p.kind === 'mailbox' ? { coverage: 100, firstPass: 'finished' } : {}) })),
    };
  }
}

// ── The world ──

function buildWorld(): typeof world {
  const tenant = new TwoPersonTenant();
  tenant.addPerson({ id: AVERY, email: 'avery@fabrikam.com', name: 'avery' });
  tenant.addPerson({ id: BLAKE, email: 'blake@fabrikam.com', name: 'blake' });
  tenant.addFolder(AVERY, 'folder-avery-inbox', 'Inbox');
  tenant.addFolder(BLAKE, 'folder-blake-inbox', 'Inbox');
  tenant.addSite(SITE_DEALS, [AVERY, BLAKE]);
  tenant.addSite(SITE_LISTS, [AVERY, BLAKE]);

  for (const [key, t] of Object.entries(TAGS)) {
    tenant.addListItem({
      site: SITE_LISTS, list: LIST_ID, id: `item-${key}`,
      readers: t.readers ? [...t.readers] : undefined,
      fields: {
        [TAG_COLUMNS.name]: t.name,
        [TAG_COLUMNS.otherNames]: t.other,
        [TAG_COLUMNS.type]: key === 'client' ? 'client' : 'deal',
        [TAG_COLUMNS.description]: key === 'client' ? 'A client.' : 'A deal.',
        [TAG_COLUMNS.number]: t.number,
      },
    });
  }

  const index = new TaggedIndex();
  // Each person's own mail about the pricing, about their deal and the client.
  const mail = (id: string, owner: string, folderId: string, tags: number[]) => {
    tenant.addMessage({ id, owner, folderId, from: 'jordan@contoso.com', receivedDateTime: '2026-12-10T09:00:00Z', subject: 'Pricing update', body: 'The pricing schedule we discussed.' });
    index.add({ partition: { kind: 'mailbox', owner }, source: { kind: 'mail_folder', folderId }, itemId: id, tags: new Set(tags), text: 'pricing update schedule' });
  };
  mail('AAMkAGI2-msg-a01', AVERY, 'folder-avery-inbox', [TAGS.avery.number, TAGS.client.number]);
  mail('AAMkAGI2-msg-a02', AVERY, 'folder-avery-inbox', []);
  mail('AAMkAGI2-msg-b01', BLAKE, 'folder-blake-inbox', [TAGS.blake.number, TAGS.client.number]);
  mail('AAMkAGI2-msg-b02', BLAKE, 'folder-blake-inbox', []);
  return {
    tenant, index, keys: new Map([[KEY_A, AVERY], [KEY_B, BLAKE]]), keyPolicies: new Map(),
    tenantAllowedSites: [{ id: SITE_DEALS, name: 'Deals' }, { id: SITE_LISTS, name: 'Lists' }],
  };
}

// ── Asking ──

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
const registration = httpMock.mock.calls.find((call) => call[0] === 'mcpEndpoint');
if (!registration) throw new Error('mcpEndpoint handler was not registered');
const handler = registration[1].handler;

let logLines: string[];
const show = (v: unknown): string => (typeof v === 'string' ? v : v instanceof Error ? `${v.name}: ${v.message}` : JSON.stringify(v));

async function rpc(key: string, method: string, params: Record<string, unknown>): Promise<unknown> {
  const body = { jsonrpc: '2.0', id: 1, method, params };
  const text = JSON.stringify(body);
  const req = {
    method: 'POST',
    url: 'https://mcp.example.com/api/mcp',
    headers: new Map<string, string>([['authorization', `Bearer ${key}`], ['content-type', 'application/json']]),
    json: () => Promise.resolve(JSON.parse(text)),
    text: () => Promise.resolve(text),
  } as unknown as HttpRequest;
  const sink = (...a: unknown[]) => logLines.push(a.map(show).join(' '));
  const context = { error: sink, warn: sink, log: sink, info: sink, debug: sink, trace: sink, invocationId: 'test' } as unknown as InvocationContext;
  return (await handler(req, context)).jsonBody;
}

interface Reply {
  text: string;
  answer: {
    results: Array<Record<string, unknown>>;
    notes: string[];
    tags?: { recognised: string[]; filteredBy: string[]; notRecognised: string[] };
    [k: string]: unknown;
  };
  find: Record<string, unknown> | undefined;
}

async function ask(person: 'a' | 'b', question: string, args: Record<string, unknown> = {}): Promise<Reply> {
  const before = world.index.finds.length;
  const body = await rpc(person === 'a' ? KEY_A : KEY_B, 'tools/call', { name: 'search_by_meaning', arguments: { question, ...args } });
  const result = (body as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
  if (result.isError) throw new Error(result.content[0].text);
  return { text: JSON.stringify(body), answer: JSON.parse(result.content[0].text), find: world.index.finds[before] };
}

const sides = [
  { me: 'a' as const, own: TAGS.avery, other: TAGS.blake, mine: 'AAMkAGI2-msg-a01' },
  { me: 'b' as const, own: TAGS.blake, other: TAGS.avery, mine: 'AAMkAGI2-msg-b01' },
];

/** Nothing anywhere names the entry on the other side of the wall: the reply, the log, the audit trail, the index. */
function expectNoTraceOf(entry: { name: string; other: string; number: number }, reply: Reply, question: string): void {
  const needles = [entry.name, entry.other, String(entry.number)].map((n) => n.toLowerCase());
  // The question itself may hold the name: the caller typed it. Nothing else may.
  const answerText = JSON.stringify(reply.answer).toLowerCase();
  for (const n of needles) expect(answerText).not.toContain(n);
  for (const n of needles) expect(reply.text.toLowerCase().split(question.toLowerCase()).join('')).not.toContain(n);
  for (const n of needles) expect(logLines.join('\n').toLowerCase()).not.toContain(n);
  for (const n of needles) expect(JSON.stringify(mockLogAccess.mock.calls).toLowerCase()).not.toContain(n);
  const sent = JSON.stringify({ boost: reply.find?.boostTags ?? [], filter: reply.find?.filterTags ?? [] });
  expect(sent).not.toContain(String(entry.number));
}

beforeEach(() => {
  memoryTables.clear();
  __resetMeaningLimitsForTests();
  __resetSiteOpenCacheForTests();
  mockLogAccess.mockReset();
  logLines = [];
  world = buildWorld();
  setIndexEnrolment({ mailboxEnrolled: async () => true, enrolledSites: async () => [] });
  process.env.SEARCH_BY_MEANING_ENABLED = 'true';
  process.env.SEARCH_BY_MEANING_TAGS_ENABLED = 'true';
  process.env.SEARCH_BY_MEANING_TAG_LIST_SITE_ID = SITE_LISTS;
  process.env.SEARCH_BY_MEANING_TAG_LIST_ID = LIST_ID;
});

afterAll(() => {
  setIndexEnrolment(null);
  for (const k of ['SEARCH_BY_MEANING_ENABLED', 'SEARCH_BY_MEANING_TAGS_ENABLED', 'SEARCH_BY_MEANING_TAG_LIST_SITE_ID', 'SEARCH_BY_MEANING_TAG_LIST_ID']) delete process.env[k];
});

describe.each(sides)('the wall, asked by $me', ({ me, own, other, mine }) => {
  it('reads the list as the person asking, with their own sign-in', async () => {
    await ask(me, 'pricing update');
    const reads = world.tenant.requests.filter((r) => r.path.includes('/lists/'));
    expect(reads).toHaveLength(1);
    expect(reads[0].person).toBe(me === 'a' ? AVERY : BLAKE);
  });

  it('recognises their own deal in a question and moves its items up', async () => {
    const reply = await ask(me, `pricing update on ${own.name}`);
    expect(reply.find?.boostTags).toEqual([own.number]);
    expect(reply.answer.tags).toEqual({ recognised: [own.name], filteredBy: [], notRecognised: [] });
  });

  it('recognises their own deal by its other name, ignoring case', async () => {
    const reply = await ask(me, `pricing update for ${own.other.toUpperCase()}?`);
    expect(reply.find?.boostTags).toEqual([own.number]);
    expect(reply.answer.tags?.recognised).toEqual([own.name]);
  });

  it('recognises nothing from the other side of the wall', async () => {
    const question = `pricing update on ${other.name}`;
    const reply = await ask(me, question);
    expect(reply.find?.boostTags).toBeUndefined();
    expect(reply.answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    expectNoTraceOf(other, reply, question);
  });

  it('filters by their own deal: tagged items first, the rest marked', async () => {
    const reply = await ask(me, 'pricing update', { tags: [own.name.toLowerCase()] });
    expect(reply.find?.filterTags).toEqual([own.number]);
    // The find carries the current protocol major and only the fields that version's find takes.
    expect(reply.find?.contract).toBe(INDEX_PROTOCOL_VERSION);
    expect(Object.keys(reply.find ?? {}).sort()).toEqual(['contract', 'filterTags', 'partitions', 'person', 'question']);
    expect(reply.answer.tags?.filteredBy).toEqual([own.name]);
    expect(reply.answer.results[0]).toEqual(expect.objectContaining({ messageId: mine, tagMatch: true }));
    expect(reply.answer.results.slice(1).every((r) => r.tagMatch === false)).toBe(true);
  });

  it('treats the other side\'s deal exactly like a name on no entry at all', async () => {
    const question = 'pricing update';
    const hidden = await ask(me, question, { tags: [other.name] });
    const missing = await ask(me, question, { tags: [NO_SUCH_TAG] });
    expect(hidden.find).toEqual(missing.find);
    expect(hidden.find?.filterTags).toBeUndefined();
    expect(hidden.answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [other.name] });
    // The same answer, word for word, once the name the caller typed is set aside.
    expect(hidden.text.split(other.name).join('<name>')).toEqual(missing.text.split(NO_SUCH_TAG).join('<name>'));
    const { tags: hiddenTags, ...hiddenRest } = hidden.answer;
    const { tags: missingTags, ...missingRest } = missing.answer;
    expect(hiddenRest).toEqual(missingRest);
    expect(hiddenTags?.notRecognised).toEqual([other.name]);
    expect(missingTags?.notRecognised).toEqual([NO_SUCH_TAG]);
    expect(hidden.answer.results.every((r) => !('tagMatch' in r))).toBe(true);
  });

  it('applies the names it can see and drops the hidden one, saying only that some names were not used', async () => {
    const question = 'pricing update';
    const reply = await ask(me, question, { tags: [other.other, own.other] });
    expect(reply.find?.filterTags).toEqual([own.number]);
    expect(reply.answer.tags).toEqual({ recognised: [], filteredBy: [own.name], notRecognised: [other.other] });
    expect(reply.answer.notes.join(' ')).toContain('match no tag you can see');
  });

  it('shares the client entry both sides can open', async () => {
    const reply = await ask(me, 'pricing update for Tailwind Traders');
    expect(reply.find?.boostTags).toEqual([TAGS.client.number]);
    expect(reply.answer.tags?.recognised).toEqual([TAGS.client.name]);
  });
});

describe('both asking at once', () => {
  it('each gets only their own names', async () => {
    world.tenant.jitterMs = 15;
    const question = `pricing update on ${TAGS.avery.name} and ${TAGS.blake.name}`;
    const [a, b] = await Promise.all([
      ask('a', question, { tags: [TAGS.avery.name, TAGS.blake.name] }),
      ask('b', question, { tags: [TAGS.avery.name, TAGS.blake.name] }),
    ]);
    expect(a.answer.tags).toEqual({ recognised: [TAGS.avery.name], filteredBy: [TAGS.avery.name], notRecognised: [TAGS.blake.name] });
    expect(b.answer.tags).toEqual({ recognised: [TAGS.blake.name], filteredBy: [TAGS.blake.name], notRecognised: [TAGS.avery.name] });
    const sentBy = (who: string) => world.index.finds.find((f) => f.person === who)!;
    expect(sentBy(AVERY)).toEqual(expect.objectContaining({ boostTags: [TAGS.avery.number], filterTags: [TAGS.avery.number] }));
    expect(sentBy(BLAKE)).toEqual(expect.objectContaining({ boostTags: [TAGS.blake.number], filterTags: [TAGS.blake.number] }));
  });
});

describe('the sync copy', () => {
  it('reads the whole list with its own identity, past every wall', async () => {
    // The sync copy is a reader the list's own permissions let see every entry.
    const SYNC = '3f2c9e77-2b5a-4cad-9c33-0000000000c3';
    world.tenant.addPerson({ id: SYNC, email: 'sync@fabrikam.com', name: 'sync' });
    world.tenant.sites.get(SITE_LISTS)!.members.add(SYNC);
    for (const item of world.tenant.listItems) item.readers?.add(SYNC);
    const read = await readTagList(world.tenant.client(world.tenant.tokenFor(SYNC)) as never, { siteId: SITE_LISTS, listId: LIST_ID }, 'whole');
    expect(read.ok && read.entries.map((e) => e.number)).toEqual([TAGS.blake.number, TAGS.avery.number, TAGS.client.number].sort((x, y) => x - y));
  });
});

describe('with tags off', () => {
  beforeEach(() => {
    delete process.env.SEARCH_BY_MEANING_TAGS_ENABLED;
  });

  it('never reads the list and sends no tag to the index', async () => {
    const reply = await ask('a', `pricing update on ${TAGS.avery.name}`);
    expect(world.tenant.requests.some((r) => r.path.includes('/lists/'))).toBe(false);
    expect(reply.find).not.toHaveProperty('boostTags');
    expect(reply.find).not.toHaveProperty('filterTags');
    expect(reply.answer).not.toHaveProperty('tags');
    expect(reply.answer.results.every((r) => !('tagMatch' in r))).toBe(true);
  });

  it('refuses a tags argument as unsupported, as it did before tags existed', async () => {
    await expect(ask('a', 'pricing update', { tags: [TAGS.avery.name] })).rejects.toThrow(/^Unsupported parameter\(s\) for search_by_meaning: tags\./);
    expect(world.tenant.requests.some((r) => r.path.includes('/lists/'))).toBe(false);
  });
});

describe('the agent key and the site allow-list', () => {
  const listReads = () => world.tenant.requests.filter((r) => r.path.includes('/lists/'));
  const unavailable = 'Tags could not be read just now, so none were used.';

  it('never reads the list for a mail-only key, though the person could open it', async () => {
    world.keyPolicies.set(KEY_A, { services: ['mail'], readOnlyServices: [], allowedSites: [] });
    const question = `pricing update on ${TAGS.avery.name}`;
    const reply = await ask('a', question, { tags: [TAGS.client.name] });
    expect(listReads()).toHaveLength(0);
    expect(reply.find).not.toHaveProperty('boostTags');
    expect(reply.find).not.toHaveProperty('filterTags');
    expect(reply.answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    expect(reply.answer.notes).toContain(unavailable);
    expectNoTraceOf(TAGS.client, reply, question);
  });

  it('never reads the list for a key whose sites leave out the list\'s site', async () => {
    world.keyPolicies.set(KEY_B, { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [{ id: SITE_DEALS, name: 'Deals' }] });
    const question = `pricing update on ${TAGS.blake.name}`;
    const reply = await ask('b', question, { tags: [TAGS.client.name] });
    expect(listReads()).toHaveLength(0);
    expect(reply.find).not.toHaveProperty('boostTags');
    expect(reply.answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    expect(reply.answer.notes).toContain(unavailable);
    expectNoTraceOf(TAGS.client, reply, question);
  });

  it('never reads the list when the tenant\'s allow-list leaves out its site', async () => {
    world.tenantAllowedSites = [{ id: SITE_DEALS, name: 'Deals' }];
    const reply = await ask('a', `pricing update on ${TAGS.avery.name}`);
    expect(listReads()).toHaveLength(0);
    expect(reply.find).not.toHaveProperty('boostTags');
    expect(reply.answer.notes).toContain(unavailable);
  });

  it('reads the list for a key whose sites include the list\'s site', async () => {
    world.keyPolicies.set(KEY_A, { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [{ id: SITE_LISTS, name: 'Lists' }] });
    const reply = await ask('a', `pricing update on ${TAGS.avery.name}`);
    expect(listReads()).toHaveLength(1);
    expect(reply.find?.boostTags).toEqual([TAGS.avery.number]);
  });
});

describe('when the list can\'t be read', () => {
  it('answers without tags and says so, naming no entry', async () => {
    world.tenant.beforeRequest = (_person, _method, path) => {
      if (path.includes('/lists/')) throw Object.assign(new Error('throttled'), { statusCode: 429 });
    };
    const reply = await ask('a', `pricing update on ${TAGS.avery.name}`, { tags: [TAGS.avery.name] });
    expect(reply.find).not.toHaveProperty('boostTags');
    expect(reply.find).not.toHaveProperty('filterTags');
    expect(reply.answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    expect(reply.answer.notes).toContain('Tags could not be read just now, so none were used.');
  });

  it('is unavailable, not an error, when the list\'s location isn\'t set', async () => {
    delete process.env.SEARCH_BY_MEANING_TAG_LIST_ID;
    const reply = await ask('b', 'pricing update', { tags: [TAGS.blake.name] });
    expect(world.tenant.requests.some((r) => r.path.includes('/lists/'))).toBe(false);
    expect(reply.answer.notes).toContain('Tags could not be read just now, so none were used.');
  });
});
