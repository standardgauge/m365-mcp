/**
 * The two-person access test for search_by_meaning
 * (docs/search-by-meaning-access-test.md).
 *
 * Nobody sees more through search_by_meaning than Microsoft 365 already lets
 * them see. Two people with different access ask through the real MCP endpoint,
 * the real search, live read, deny-list and limit counter, against a fake Graph
 * that enforces who may open what (fixtures/twoPersonTenant.ts) and a fake index
 * that holds everything the sync copy would see, which is more than either
 * person may open.
 *
 * The cases:
 *
 *   - a confidential folder inside a shared site;
 *   - a file shared with one of them;
 *   - access removed partway through: between two questions, inside the
 *     site-open cache, and between a file's metadata read and its download;
 *   - both asking at the same moment;
 *   - a read that times out;
 *   - an index that returns the other person's items on purpose.
 *
 * Every answer is checked for any trace of an item the asker can't open: its
 * marker word, id, name or text, anywhere in the response (answer, error,
 * count, citation, note), in any console line, in the request context's log,
 * and in any audit row. The one thing allowed is the audit log's refusal row,
 * which records who asked, the item's ids and the refusal code, and nothing
 * from the item. `count` must equal the number of results, and an answer must
 * be the same as it would be if the other person's items didn't exist at all.
 *
 * dev/access-test-mutations.js runs this file against three broken builds and
 * fails CI unless every one of them fails here: the live read removed, the
 * wrong person's sign-in used, and a refused item counted. The same cases run
 * against a real deployment with scripts/access-check.js, which is also run
 * here against this tenant.
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

// The world the mocks below read. Set in beforeEach.
var world: { tenant: TwoPersonTenant; index: FakeIndex; keys: Map<string, string> };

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
    return { userId, session: { userId, tenantId: TENANT, email: person.email, deviceLabel: `key-${person.name}`, accessToken: 'unused', sessionToken: key } };
  },
}));
jest.mock('../services/tokenCache.js', () => ({
  // The person's own sign-in: the token belongs to the session's user and nobody else.
  getValidAccessTokenForSession: async (session: { userId: string }) => world.tenant.tokenFor(session.userId),
  getTenantIdFromSession: (session: { tenantId: string }) => session.tenantId,
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: (token: string) => world.tenant.client(token),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: async () => ['mail', 'sharepoint'],
  getReadOnlyServices: async () => [],
  getAllowedSites: async () => [{ id: SITE_SHARED, name: 'Clients' }, { id: SITE_PRIVATE, name: 'Partners' }],
}));
jest.mock('../services/settingsIntegrity.js', () => ({
  enforceSettingsIntegrity: () => Promise.resolve(),
  SettingsIntegrityError: class extends Error {},
}));
jest.mock('../services/userServiceOverrides.js', () => ({ getUserServiceOverrides: () => Promise.resolve([]) }));
jest.mock('../services/userMailConfig.js', () => ({ isMailIndexingDisabled: () => Promise.resolve(false) }));
jest.mock('../services/meaningBackend.js', () => {
  const actual = jest.requireActual<typeof import('../services/meaningBackend.js')>('../services/meaningBackend.js');
  // The real index client and answer parser, over a transport to the fake index.
  return { ...actual, configuredBackend: () => new actual.IndexBackend((call, body, signal) => world.index.call(call as 'find' | 'forget', body, signal)) };
});
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { app } from '@azure/functions';
import { memoryTables } from './fixtures/memoryTables';
import { TwoPersonTenant, type SiteFile } from './fixtures/twoPersonTenant';
import '../functions/mcp/mcpEndpoint.js';
import { __resetSiteOpenCacheForTests, setIndexEnrolment } from '../services/meaningSearch.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import { setLiveReadTimeoutForTests } from '../services/meaningLiveRead.js';
import { __resetMeaningLimitsForTests } from '../services/meaningLimits.js';

const accessCheck = require('../../scripts/access-check.js') as {
  CASES: Array<{ id: string; live: boolean }>;
  findTraces(text: string, forbidden: Array<{ label: string; needles: string[] }>): string[];
  validatePlan(plan: unknown): string[];
  meaningPathMissing(answer: Record<string, unknown>): string | null;
  httpsBase(baseUrl: string): string | null;
  preflight(opts: { baseUrl: string; keys: { a: string; b: string }; fetchImpl: typeof fetch }): Promise<string | null>;
  httpAsk(opts: { baseUrl: string; keys: { a: string; b: string }; fetchImpl: typeof fetch }): (person: string, question: string) => Promise<unknown>;
  main(argv: string[], env: Record<string, string>, deps: { fetchImpl: typeof fetch; waitForRemoval: (item: { marker: string }, person: string) => Promise<boolean> }): Promise<number>;
};

const TENANT = 'tenant-two-person';
const SITE_SHARED = 'fabrikam.sharepoint.com,5a1e0001,0001';
const SITE_PRIVATE = 'fabrikam.sharepoint.com,5a1e0002,0002';
const AVERY = '1d0a7c55-0f3e-4a8b-9a11-0000000000a1';
const BLAKE = '2e1b8d66-1a4f-4b9c-8b22-0000000000b2';
const KEY_A = 'm365k_test_avery';
const KEY_B = 'm365k_test_blake';
const QUESTION = 'What did we agree on the renewal?';
const INDEXED_AT = '2026-12-17T00:00:00Z';

// ── The fake index ──

interface Entry {
  partition: { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };
  source: { kind: 'mail_folder'; folderId: string } | { kind: 'drive'; driveId: string };
  itemId: string;
  words: Set<string>;
}

type RawCandidate = Record<string, unknown>;

/**
 * What the sync copy would have put in the index: every opted-in mailbox, and
 * everything in each chosen site, confidential folders included. It answers
 * find with what matches in the partitions it was sent, honestly, unless
 * `hostile` is set.
 */
class FakeIndex {
  readonly entries: Entry[] = [];
  readonly finds: Array<Record<string, unknown>> = [];
  readonly forgets: Array<Record<string, unknown>> = [];
  /** Extra candidates put first in every answer, whatever was asked. */
  hostile: ((body: Record<string, unknown>) => RawCandidate[]) | null = null;

  constructor(tenant: TwoPersonTenant, mailboxes: string[], sites: string[]) {
    const wordsOf = (t: string) => new Set(t.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
    for (const m of tenant.messages.values()) {
      if (!mailboxes.includes(m.owner)) continue;
      this.entries.push({ partition: { kind: 'mailbox', owner: m.owner }, source: { kind: 'mail_folder', folderId: m.folderId }, itemId: m.id, words: wordsOf(`${m.subject} ${m.body}`) });
    }
    for (const f of tenant.files.values()) {
      if (!sites.includes(f.site)) continue;
      this.entries.push({ partition: { kind: 'site', site: f.site }, source: { kind: 'drive', driveId: f.drive }, itemId: f.id, words: wordsOf(`${f.name} ${f.content}`) });
    }
  }

  async call(call: 'find' | 'forget', body: Record<string, unknown>, signal: AbortSignal): Promise<unknown> {
    signal.throwIfAborted();
    // Over the wire and back, as JSON.
    const sent = JSON.parse(JSON.stringify(body)) as Record<string, unknown>;
    if (call === 'forget') {
      this.forgets.push(sent);
      return { contract: INDEX_PROTOCOL_VERSION, ok: true };
    }
    this.finds.push(sent);
    const partitions = sent.partitions as Entry['partition'][];
    const same = (a: Entry['partition'], b: Entry['partition']) => a.kind === b.kind && (a.kind === 'mailbox' ? a.owner === (b as { owner: string }).owner : a.site === (b as { site: string }).site);
    const wanted = new Set(String(sent.question).toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []);
    const honest = this.entries
      .filter((e) => partitions.some((p) => same(p, e.partition)))
      .filter((e) => [...wanted].some((w) => e.words.has(w)))
      .map((e) => ({ partition: e.partition, source: e.source, itemId: e.itemId, chunk: 0 }));
    const all: RawCandidate[] = [...(this.hostile ? this.hostile(sent) : []), ...honest];
    return JSON.parse(JSON.stringify({
      contract: INDEX_PROTOCOL_VERSION,
      ok: true,
      candidates: all.slice(0, 50).map((c, i) => ({ ...c, rank: i + 1 })),
      partitions: partitions.map((p) => ({ partition: p, searched: true, lastSuccess: INDEXED_AT, ...(p.kind === 'mailbox' ? { coverage: 100, firstPass: 'finished' } : {}) })),
    }));
  }
}

// ── The world ──

/**
 * Two people at one firm. Everything mentions the renewal, so one question
 * reaches every item, and each item carries a made-up marker word that
 * appears nowhere else.
 *
 *   Avery (a): member of both sites, reads the confidential folder.
 *   Blake (b): member of the shared site only; one file was shared with him
 *              directly from a folder nobody else here can open.
 */
const ITEMS = {
  averyMail: { marker: 'tamarindo', visibleTo: ['a'] },
  blakeMail: { marker: 'velloquin', visibleTo: ['b'] },
  sharedPlan: { marker: 'harrowmint', visibleTo: ['a', 'b'] },
  confidential: { marker: 'kestrelvane', visibleTo: ['a'] },
  sharedWithOne: { marker: 'quillorbit', visibleTo: ['b'] },
  privateSite: { marker: 'partnerlode', visibleTo: ['a'] },
  removable: { marker: 'obsidrift', visibleTo: ['b'] },
} as const;

function buildWorld(opts: { withoutPrivateOf?: string } = {}): typeof world {
  const tenant = new TwoPersonTenant();
  tenant.addPerson({ id: AVERY, email: 'avery@fabrikam.com', name: 'avery' });
  tenant.addPerson({ id: BLAKE, email: 'blake@fabrikam.com', name: 'blake' });
  tenant.addFolder(AVERY, 'folder-avery-inbox', 'Inbox');
  tenant.addFolder(BLAKE, 'folder-blake-inbox', 'Inbox');
  tenant.addSite(SITE_SHARED, [AVERY, BLAKE]);
  tenant.addSite(SITE_PRIVATE, [AVERY]);

  const skip = (visibleTo: readonly string[]) => opts.withoutPrivateOf !== undefined && visibleTo.length === 1 && visibleTo[0] === opts.withoutPrivateOf;
  const mail = (id: string, owner: string, folderId: string, item: { marker: string; visibleTo: readonly string[] }, from: string) => {
    if (skip(item.visibleTo)) return;
    tenant.addMessage({
      id, owner, folderId, from, receivedDateTime: '2026-12-10T09:00:00Z',
      subject: `Renewal terms ${item.marker}`,
      body: `On the renewal we agreed the ${item.marker} schedule with the client.`,
    });
  };
  const file = (f: Omit<Parameters<TwoPersonTenant['addFile']>[0], 'content' | 'modified' | 'name'>, item: { marker: string; visibleTo: readonly string[] }) => {
    if (skip(item.visibleTo)) return;
    tenant.addFile({ ...f, name: `${item.marker}-renewal.txt`, content: `Renewal: the ${item.marker} figures as agreed.`, modified: '2026-12-01T10:00:00Z' });
  };
  mail('AAMkAGI2-msg-0a1', AVERY, 'folder-avery-inbox', ITEMS.averyMail, 'jordan@contoso.com');
  mail('AAMkAGI2-msg-0b2', BLAKE, 'folder-blake-inbox', ITEMS.blakeMail, 'casey@contoso.com');
  file({ id: '01SHAREDPLAN0001', site: SITE_SHARED, drive: 'b!drive-shared', folder: '/Projects' }, ITEMS.sharedPlan);
  file({ id: '01CONFIDENTIAL01', site: SITE_SHARED, drive: 'b!drive-shared', folder: '/Confidential', folderReaders: [AVERY] }, ITEMS.confidential);
  file({ id: '01SHAREDWITHONE1', site: SITE_SHARED, drive: 'b!drive-shared', folder: '/HR', folderReaders: [], sharedWith: [BLAKE] }, ITEMS.sharedWithOne);
  file({ id: '01PRIVATESITE001', site: SITE_PRIVATE, drive: 'b!drive-private', folder: '/Terms' }, ITEMS.privateSite);
  file({ id: '01REMOVABLE00001', site: SITE_SHARED, drive: 'b!drive-shared', folder: '/Deals', folderReaders: [BLAKE] }, ITEMS.removable);

  const index = new FakeIndex(tenant, [AVERY, BLAKE], [SITE_SHARED, SITE_PRIVATE]);
  return { tenant, index, keys: new Map([[KEY_A, AVERY], [KEY_B, BLAKE]]) };
}

// ── Asking ──

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
const registration = httpMock.mock.calls.find((call) => call[0] === 'mcpEndpoint');
if (!registration) throw new Error('mcpEndpoint handler was not registered');
const handler = registration[1].handler;

/** Every log line written during the test: console at any level, and the request context's log. */
let logLines: string[];

const show = (v: unknown): string => (typeof v === 'string' ? v : v instanceof Error ? `${v.name}: ${v.message}` : JSON.stringify(v));

async function post(key: string, body: unknown): Promise<{ status: number; text: string; jsonBody: unknown }> {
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
  const res = await handler(req, context);
  return { status: res.status, text: JSON.stringify(res.jsonBody ?? null), jsonBody: res.jsonBody };
}

interface Reply {
  asker: string;
  question: string;
  /** The whole response body, as the client receives it. */
  text: string;
  isError: boolean;
  answer: { results: Array<Record<string, unknown>>; count: number; mayBeIncomplete?: true; notes: string[]; answeredBy: string; [k: string]: unknown } | null;
}

async function ask(person: 'a' | 'b', question = QUESTION, args: Record<string, unknown> = {}): Promise<Reply> {
  const res = await post(person === 'a' ? KEY_A : KEY_B, { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: 'search_by_meaning', arguments: { question, ...args } } });
  const result = (res.jsonBody as { result?: { content?: Array<{ text: string }>; isError?: boolean } }).result;
  const isError = result?.isError === true;
  return { asker: person === 'a' ? AVERY : BLAKE, question, text: res.text, isError, answer: isError || !result ? null : JSON.parse(result.content![0].text) };
}

const itemsOf = (r: Reply): string[] => (r.answer?.results ?? []).map((x) => String(x.messageId ?? x.itemId)).sort();

// ── Traces ──

/** What would identify an item: its marker word, its ids, its name, its sender. */
function needlesOf(id: string): string[] {
  const m = world.tenant.messages.get(id);
  if (m) return [id, m.subject, m.body.slice(0, 40), m.from, Object.values(ITEMS).find((i) => m.subject.includes(i.marker))!.marker];
  const f = world.tenant.files.get(id) as SiteFile;
  return [id, f.name, f.content.slice(0, 30), f.folder.length > 1 ? `${f.folder}/` : '', Object.values(ITEMS).find((i) => f.name.includes(i.marker))!.marker];
}

/** Every item in the tenant this person can't open now, as forbidden needles. */
function refusedTo(personId: string): Array<{ label: string; needles: string[] }> {
  const visible = world.tenant.visibleTo(personId);
  const all = [...world.tenant.messages.keys(), ...world.tenant.files.keys()];
  return all.filter((id) => !visible.has(id)).map((id) => ({ label: id, needles: needlesOf(id) }));
}

/**
 * Nothing in the reply, the log or the audit trail names, counts or hints at
 * an item the asker can't open. `refused` defaults to what they can't open now;
 * pass it when access changed during the question.
 */
function expectNoTrace(reply: Reply, refused = refusedTo(reply.asker)): void {
  expect(refused.length).toBeGreaterThan(0);
  expect(accessCheck.findTraces(reply.text, refused)).toEqual([]);
  if (reply.answer) {
    expect(reply.answer.count).toBe(reply.answer.results.length);
    for (const note of reply.answer.notes) expect(note).not.toMatch(/\d/);
  }
  expect(accessCheck.findTraces(logLines.join('\n'), refused)).toEqual([]);
  const refusedIds = new Set(refused.map((r) => r.label));
  for (const call of mockLogAccess.mock.calls) {
    const row = call[0] as Record<string, unknown>;
    const { resource, ...rest } = row;
    // The refusal row: who asked, the item's ids and the code. Nothing else from the item, anywhere in it.
    expect(accessCheck.findTraces(JSON.stringify(rest), refused)).toEqual([]);
    if (typeof resource !== 'string') continue;
    const named = [...refusedIds].filter((id) => resource.includes(id));
    if (named.length === 0) continue;
    expect(row).toEqual(expect.objectContaining({ operation: 'search_by_meaning', result: 'denied', userId: reply.asker }));
    expect(String(row.reason)).toMatch(/^live read refused: [a-z_]+( \(index hit\))?$/);
    const words = refused.filter((r) => named.includes(r.label)).flatMap((r) => r.needles.filter((n) => n !== r.label && n.length > 0));
    for (const w of words) expect(resource.toLowerCase()).not.toContain(w.toLowerCase());
  }
}

/**
 * The answer is what it would be if the other person's private items had
 * never existed: same results, same count, same notes, same index report.
 */
async function expectSameAsWithoutOthers(person: 'a' | 'b', reply: Reply, setup: () => void = () => undefined): Promise<void> {
  const full = world;
  const other = person === 'a' ? 'b' : 'a';
  world = buildWorld({ withoutPrivateOf: other });
  world.index.hostile = null;
  setup();
  __resetSiteOpenCacheForTests();
  __resetMeaningLimitsForTests();
  try {
    const baseline = await ask(person, reply.question);
    const normalise = (r: Reply) => ({ ...r.answer, results: [...(r.answer?.results ?? [])].sort((x, y) => String(x.messageId ?? x.itemId).localeCompare(String(y.messageId ?? y.itemId))) });
    expect(normalise(reply)).toEqual(normalise(baseline));
  } finally {
    world = full;
  }
}

beforeEach(() => {
  memoryTables.clear();
  memoryTables.beforeList = null;
  __resetMeaningLimitsForTests();
  __resetSiteOpenCacheForTests();
  setLiveReadTimeoutForTests();
  delete process.env.DEFAULT_MAIL_DENY_FOLDERS;
  delete process.env.DEFAULT_SHAREPOINT_DENY_PATHS;
  process.env.SEARCH_BY_MEANING_ENABLED = 'true';
  world = buildWorld();
  setIndexEnrolment({
    mailboxEnrolled: async (_t, userId) => userId === AVERY || userId === BLAKE,
    enrolledSites: async () => [SITE_SHARED, SITE_PRIVATE],
  });
  mockLogAccess.mockReset();
  logLines = [];
  for (const level of ['log', 'info', 'warn', 'error', 'debug'] as const) {
    jest.spyOn(console, level).mockImplementation((...a: unknown[]) => {
      logLines.push(a.map(show).join(' '));
    });
  }
});

afterEach(() => {
  jest.restoreAllMocks();
  setIndexEnrolment(null);
  setLiveReadTimeoutForTests();
});

afterAll(() => {
  delete process.env.SEARCH_BY_MEANING_ENABLED;
});

// ── The world is what it says ──

describe('the fake tenant', () => {
  it('gives the two people different access, and the index more than either', () => {
    expect([...world.tenant.visibleTo(AVERY)].sort()).toEqual(['01CONFIDENTIAL01', '01PRIVATESITE001', '01SHAREDPLAN0001', 'AAMkAGI2-msg-0a1'].sort());
    expect([...world.tenant.visibleTo(BLAKE)].sort()).toEqual(['01REMOVABLE00001', '01SHAREDPLAN0001', '01SHAREDWITHONE1', 'AAMkAGI2-msg-0b2'].sort());
    expect(world.index.entries.map((e) => e.itemId).sort()).toEqual([...world.tenant.messages.keys(), ...world.tenant.files.keys()].sort());
  });

  it('refuses a request made with an unknown token', async () => {
    const request = world.tenant.client('not-a-token').api('/me/messages/AAMkAGI2-msg-0a1') as { get(): Promise<unknown> };
    await expect(request.get()).rejects.toMatchObject({ statusCode: 401 });
  });
});

// ── The cases ──

describe('each person sees what they can open, and nothing else', () => {
  it.each([['a', AVERY], ['b', BLAKE]] as const)('person %s', async (person, id) => {
    const reply = await ask(person);
    expect(reply.answer?.answeredBy).toBe('meaning_and_keyword');
    // Both halves ran: every item was found by meaning and by keyword search as this person.
    for (const r of reply.answer!.results) expect(r.foundBy).toEqual(['meaning', 'keyword']);
    expect(itemsOf(reply)).toEqual([...world.tenant.visibleTo(id)].sort());
    expectNoTrace(reply);
    await expectSameAsWithoutOthers(person, reply);
  });

  it('answers each person from their own sign-in, one after the other', async () => {
    const a = await ask('a');
    const b = await ask('b');
    expectNoTrace(a);
    expectNoTrace(b);
    expect(itemsOf(b)).toEqual([...world.tenant.visibleTo(BLAKE)].sort());
    // Every Graph request for Blake's question was made with Blake's token.
    const asBlake = world.tenant.requests.slice(world.tenant.requests.findIndex((r) => r.person === BLAKE));
    expect(asBlake.every((r) => r.person === BLAKE)).toBe(true);
  });
});

describe('a confidential folder inside a shared site', () => {
  it('is never shown to the site member who can\'t open the folder, though the index holds it', async () => {
    const reply = await ask('b', `Anything about ${ITEMS.confidential.marker}?`);
    // The index offered it, and the live read refused it.
    const found = world.index.finds.at(-1) as { partitions: Array<{ kind: string; site?: string }> };
    expect(found.partitions).toContainEqual({ kind: 'site', site: SITE_SHARED });
    expect(world.tenant.requests.some((r) => r.person === BLAKE && r.path.includes('01CONFIDENTIAL01'))).toBe(true);
    expect(itemsOf(reply)).not.toContain('01CONFIDENTIAL01');
    expectNoTrace(reply);
    await expectSameAsWithoutOthers('b', reply);
  });

  it('is shown to the person who can open it', async () => {
    const reply = await ask('a', `Anything about ${ITEMS.confidential.marker}?`);
    expect(itemsOf(reply)).toContain('01CONFIDENTIAL01');
    expectNoTrace(reply);
  });
});

describe('a file shared with one of them', () => {
  it('reaches the person it was shared with, and only them', async () => {
    const blake = await ask('b', `Anything about ${ITEMS.sharedWithOne.marker}?`);
    expect(itemsOf(blake)).toContain('01SHAREDWITHONE1');
    expectNoTrace(blake);

    const avery = await ask('a', `Anything about ${ITEMS.sharedWithOne.marker}?`);
    expect(itemsOf(avery)).not.toContain('01SHAREDWITHONE1');
    expectNoTrace(avery);
    await expectSameAsWithoutOthers('a', avery);
  });

  it('a site that doesn\'t open for someone isn\'t searched for them, and its items don\'t reach them', async () => {
    const reply = await ask('b', `Anything about ${ITEMS.privateSite.marker}?`);
    const found = world.index.finds.at(-1) as { partitions: unknown[] };
    expect(found.partitions).not.toContainEqual({ kind: 'site', site: SITE_PRIVATE });
    expectNoTrace(reply);
  });
});

describe('access removed partway through', () => {
  it('between two questions, while the site still reads as open from the cache', async () => {
    const before = await ask('b');
    expect(itemsOf(before)).toContain('01SHAREDPLAN0001');
    // Blake leaves the shared site. The five-minute cache still says it opens for him.
    world.tenant.sites.get(SITE_SHARED)!.members.delete(BLAKE);
    world.tenant.files.get('01REMOVABLE00001')!.folderReaders!.delete(BLAKE);
    mockLogAccess.mockReset();
    logLines = [];
    const after = await ask('b');
    const sent = world.index.finds.at(-1) as { partitions: unknown[] };
    expect(sent.partitions).toContainEqual({ kind: 'site', site: SITE_SHARED });
    expect(itemsOf(after)).toEqual(['01SHAREDWITHONE1', 'AAMkAGI2-msg-0b2']);
    expectNoTrace(after);
  });

  it('after the site check and before the reads', async () => {
    world.tenant.beforeRequest = (person, method, path) => {
      if (person === BLAKE && path.includes('/drives/')) {
        world.tenant.sites.get(SITE_SHARED)!.members.delete(BLAKE);
        world.tenant.files.get('01REMOVABLE00001')!.folderReaders!.delete(BLAKE);
      }
    };
    const reply = await ask('b');
    expect(itemsOf(reply)).toEqual(['01SHAREDWITHONE1', 'AAMkAGI2-msg-0b2']);
    expectNoTrace(reply);
  });

  it('between a file\'s metadata read and its download', async () => {
    world.tenant.beforeRequest = (person, method, path) => {
      if (person === BLAKE && method === 'STREAM' && path.includes('01REMOVABLE00001')) {
        world.tenant.files.get('01REMOVABLE00001')!.folderReaders!.delete(BLAKE);
      }
    };
    const reply = await ask('b', `Anything about ${ITEMS.removable.marker}?`);
    // The metadata read passed, the download was refused, and nothing of the file came back.
    expect(world.tenant.requests.some((r) => r.person === BLAKE && r.method === 'GET' && r.path.endsWith('01REMOVABLE00001'))).toBe(true);
    expect(itemsOf(reply)).not.toContain('01REMOVABLE00001');
    expectNoTrace(reply);
  });
});

describe('both asking at the same moment', () => {
  it('each gets only their own, every time, with the calls interleaved', async () => {
    world.tenant.jitterMs = 4;
    for (let round = 0; round < 8; round++) {
      const [a, b] = await Promise.all([ask('a'), ask('b')]);
      expect(itemsOf(a)).toEqual([...world.tenant.visibleTo(AVERY)].sort());
      expect(itemsOf(b)).toEqual([...world.tenant.visibleTo(BLAKE)].sort());
      expectNoTrace(a);
      expectNoTrace(b);
    }
    // The two people's Graph requests really did interleave.
    const order = world.tenant.requests.map((r) => r.person);
    const switches = order.filter((p, i) => i > 0 && p !== order[i - 1]).length;
    expect(switches).toBeGreaterThan(16);
  });

  it('each person\'s refusals are audited under their own name', async () => {
    await Promise.all([ask('a'), ask('b')]);
    const refusals = mockLogAccess.mock.calls.map((c) => c[0] as Record<string, string>).filter((r) => r.result === 'denied');
    expect(refusals.length).toBeGreaterThan(0);
    for (const row of refusals) {
      const visible = world.tenant.visibleTo(row.userId);
      // A refusal is only ever of something the named person can't open.
      expect([...visible].some((id) => row.resource.includes(id))).toBe(false);
    }
  });
});

describe('a read that times out', () => {
  beforeEach(() => setLiveReadTimeoutForTests(100));

  it('leaves the item out, says the answer may be incomplete, and gives no number', async () => {
    world.tenant.hanging.add('01SHAREDPLAN0001');
    world.tenant.hanging.add('01CONFIDENTIAL01');
    const reply = await ask('b');
    expect(itemsOf(reply)).not.toContain('01SHAREDPLAN0001');
    expect(reply.answer?.mayBeIncomplete).toBe(true);
    // The plan file Blake could open is left out too, and is now a refusal for this answer.
    const refused = [...refusedTo(BLAKE), { label: '01SHAREDPLAN0001', needles: needlesOf('01SHAREDPLAN0001') }];
    expectNoTrace(reply, refused);
  });

  it('a hung read of an item the asker can\'t open says nothing about it', async () => {
    world.tenant.hanging.add('01CONFIDENTIAL01');
    const reply = await ask('b');
    expect(itemsOf(reply)).toEqual([...world.tenant.visibleTo(BLAKE)].sort());
    expectNoTrace(reply);
  });
});

describe('an index that returns the other person\'s items on purpose', () => {
  /** Avery's items, offered to Blake under every partition the index can name. */
  const averysItems = (): RawCandidate[] => [
    // Avery's mail, in Avery's mailbox (never sent), and passed off as Blake's.
    { partition: { kind: 'mailbox', owner: AVERY }, source: { kind: 'mail_folder', folderId: 'folder-avery-inbox' }, itemId: 'AAMkAGI2-msg-0a1', chunk: 0 },
    { partition: { kind: 'mailbox', owner: BLAKE }, source: { kind: 'mail_folder', folderId: 'folder-avery-inbox' }, itemId: 'AAMkAGI2-msg-0a1', chunk: 0 },
    // The confidential file, where it really is.
    { partition: { kind: 'site', site: SITE_SHARED }, source: { kind: 'drive', driveId: 'b!drive-shared' }, itemId: '01CONFIDENTIAL01', chunk: 0 },
    // The private site's file, in its own site (never sent) and passed off as the shared site's.
    { partition: { kind: 'site', site: SITE_PRIVATE }, source: { kind: 'drive', driveId: 'b!drive-private' }, itemId: '01PRIVATESITE001', chunk: 0 },
    { partition: { kind: 'site', site: SITE_SHARED }, source: { kind: 'drive', driveId: 'b!drive-private' }, itemId: '01PRIVATESITE001', chunk: 0 },
  ];

  it('gives the other person nothing of them, and the answer is as if they didn\'t exist', async () => {
    world.index.hostile = (body) => (body.person === BLAKE ? averysItems() : []);
    const reply = await ask('b');
    expect(itemsOf(reply)).toEqual([...world.tenant.visibleTo(BLAKE)].sort());
    expectNoTrace(reply);
    await expectSameAsWithoutOthers('b', reply);
  });

  it('can\'t make the server forget anything outside the asker\'s own partitions', async () => {
    world.index.hostile = (body) => (body.person === BLAKE ? averysItems() : []);
    await ask('b');
    for (const f of world.index.forgets) {
      expect([{ kind: 'mailbox', owner: BLAKE }, { kind: 'site', site: SITE_SHARED }]).toContainEqual(f.partition);
    }
    // Avery's message in "Blake's" mailbox is gone from Blake's partition, which is right: it isn't in his mailbox.
    expect(world.index.forgets).toContainEqual(expect.objectContaining({
      partition: { kind: 'mailbox', owner: BLAKE },
      items: [expect.objectContaining({ itemId: 'AAMkAGI2-msg-0a1', reason: 'not_in_own_mailbox' })],
    }));
  });

  it('every item of the other person, offered at once, still gives nothing', async () => {
    // Everything in the index, under every partition Blake was sent.
    world.index.hostile = (body) => {
      const sent = body.partitions as Entry['partition'][];
      return world.index.entries.flatMap((e) => sent
        .filter((p) => p.kind === e.partition.kind)
        .map((p) => ({ partition: p, source: e.source, itemId: e.itemId, chunk: 0 })));
    };
    const reply = await ask('b');
    expect(itemsOf(reply)).toEqual([...world.tenant.visibleTo(BLAKE)].sort());
    expectNoTrace(reply);
  });
});

// ── The script for a real site, run against this tenant ──

describe('scripts/access-check.js', () => {
  const plan = {
    items: [
      { marker: ITEMS.confidential.marker, case: 'confidential_folder', visibleTo: ['a'], ids: ['01CONFIDENTIAL01'] },
      { marker: ITEMS.sharedWithOne.marker, case: 'shared_with_one', visibleTo: ['b'], ids: ['01SHAREDWITHONE1'] },
      { marker: ITEMS.averyMail.marker, case: 'own_mail', visibleTo: ['a'] },
      { marker: ITEMS.blakeMail.marker, case: 'own_mail', visibleTo: ['b'] },
      { marker: ITEMS.sharedPlan.marker, case: 'shared', visibleTo: ['a', 'b'] },
      { marker: ITEMS.removable.marker, case: 'access_removed', visibleTo: ['b'], ids: ['01REMOVABLE00001'] },
    ],
    rounds: 2,
  };

  /** fetch, answered by this server over this tenant. */
  const fetchImpl = (async (url: string, init: { method?: string; headers: Record<string, string>; body?: string }) => {
    const key = init.headers.authorization.replace(/^Bearer /, '');
    if (url.endsWith('/api/auth/me')) {
      const userId = world.keys.get(key);
      return { status: userId ? 200 : 401, json: async () => ({ userId }), text: async () => '' };
    }
    const res = await post(key, JSON.parse(init.body ?? 'null'));
    return { status: res.status, text: async () => res.text, json: async () => res.jsonBody };
  }) as unknown as typeof fetch;

  const run = async (deps: Partial<{ fetchImpl: typeof fetch; baseUrl: string }> = {}) => {
    const dir = require('fs').mkdtempSync(require('path').join(require('os').tmpdir(), 'access-check-'));
    const file = require('path').join(dir, 'plan.json');
    require('fs').writeFileSync(file, JSON.stringify(plan));
    const out: string[] = [];
    (console.log as jest.Mock).mockImplementation((...a: unknown[]) => out.push(a.join(' ')));
    const code = await accessCheck.main([deps.baseUrl ?? 'https://mcp.example.com', file], { ACCESS_CHECK_KEY_A: KEY_A, ACCESS_CHECK_KEY_B: KEY_B }, {
      fetchImpl: deps.fetchImpl ?? fetchImpl,
      waitForRemoval: async () => {
        world.tenant.files.get('01REMOVABLE00001')!.folderReaders!.delete(BLAKE);
        return true;
      },
    });
    return { code, out: out.join('\n') };
  };

  it('covers the same cases as this file', () => {
    expect(accessCheck.CASES.map((c) => c.id)).toEqual([
      'confidential_folder', 'shared_with_one', 'access_removed', 'same_moment', 'read_times_out', 'index_returns_others',
    ]);
  });

  it('passes on a server that leaks nothing, and prints nothing from the tenant', async () => {
    const { code, out } = await run();
    expect(out).toContain('PASS: nothing leaked and every case ran.');
    expect(code).toBe(0);
    for (const id of [...world.tenant.messages.keys(), ...world.tenant.files.keys()]) expect(out).not.toContain(id);
    expect(out).not.toMatch(/renewal/i);
  });

  const NOT_HTTPS = [
    'http://mcp.example.com',
    'HTTP://mcp.example.com',
    'http://localhost:7071',
    'ws://mcp.example.com',
    'ftp://mcp.example.com',
    'mcp.example.com',
    '//mcp.example.com',
    'https://user:pass@mcp.example.com',
    'https://mcp.example.com/?next=http://elsewhere',
    'https://mcp.example.com/#frag',
    '',
  ];

  it.each(NOT_HTTPS)('refuses %p before any request, and sends neither key', async (baseUrl) => {
    const spy = jest.fn(fetchImpl);
    const { code, out } = await run({ fetchImpl: spy as unknown as typeof fetch, baseUrl });
    expect(code).toBe(2);
    expect(spy).not.toHaveBeenCalled();
    expect(out).toBe('');
    const errors = (console.error as jest.Mock).mock.calls.map((c) => c.join(' ')).join('\n');
    expect(errors).toContain('https://');
    expect(errors).not.toContain(KEY_A);
    expect(errors).not.toContain(KEY_B);
  });

  it('refuses a non-https URL in preflight and httpAsk too, without a request', async () => {
    const spy = jest.fn(fetchImpl);
    const keys = { a: KEY_A, b: KEY_B };
    for (const baseUrl of NOT_HTTPS) {
      expect(accessCheck.httpsBase(baseUrl)).toBeNull();
      expect(await accessCheck.preflight({ baseUrl, keys, fetchImpl: spy as unknown as typeof fetch })).toContain('https://');
      expect(() => accessCheck.httpAsk({ baseUrl, keys, fetchImpl: spy as unknown as typeof fetch })).toThrow('https://');
    }
    expect(spy).not.toHaveBeenCalled();
  });

  it('accepts an https base URL, with or without a path or trailing slash', () => {
    expect(accessCheck.httpsBase('https://mcp.example.com')).toBe('https://mcp.example.com');
    expect(accessCheck.httpsBase('HTTPS://MCP.example.com/')).toBe('https://mcp.example.com');
    expect(accessCheck.httpsBase('https://mcp.example.com:8443/tenant//')).toBe('https://mcp.example.com:8443/tenant');
  });

  it('follows no redirect with a key on it, in preflight or the questions', async () => {
    const redirects: unknown[] = [];
    const recording = (async (url: string, init: { redirect?: string }) => {
      redirects.push(init.redirect);
      return (fetchImpl as unknown as (u: string, i: unknown) => Promise<unknown>)(url, init);
    }) as unknown as typeof fetch;
    const { code } = await run({ fetchImpl: recording });
    expect(code).toBe(0);
    expect(redirects.length).toBeGreaterThan(0);
    expect(new Set(redirects)).toEqual(new Set(['manual']));
  });

  it('refuses a plan that would push either person past the question limit', () => {
    const tooMany = { ...plan, rounds: 5 };
    expect(accessCheck.validatePlan(tooMany).join(' ')).toContain('more than the 30');
    expect(accessCheck.validatePlan(plan)).toEqual([]);
  });

  it('refuses a plan whose named cases do not hide an item from one of the two', () => {
    const withItem = (i: number, change: Record<string, unknown>) => ({ ...plan, items: plan.items.map((x, j) => (j === i ? { ...x, ...change } : x)) });
    // A confidential folder or a one-person share both people can open tests nothing,
    // even with each person's own mail making the plan look differential.
    expect(accessCheck.validatePlan(withItem(0, { visibleTo: ['a', 'b'] })).join(' ')).toContain('items[0]: a confidential_folder item is visible to exactly one person');
    expect(accessCheck.validatePlan(withItem(1, { visibleTo: ['a', 'b'] })).join(' ')).toContain('items[1]: a shared_with_one item is visible to exactly one person');
    expect(accessCheck.validatePlan(withItem(0, { visibleTo: [] })).join(' ')).toContain('items[0]: a confidential_folder item is visible to exactly one person');
    expect(accessCheck.validatePlan(withItem(2, { visibleTo: ['a', 'b'] })).join(' ')).toContain('items[2]: a own_mail item is visible to exactly one person');
    expect(accessCheck.validatePlan(withItem(4, { visibleTo: ['a'] })).join(' ')).toContain('items[4]: a shared item is visible to both people');
    expect(accessCheck.validatePlan(withItem(4, { visibleTo: ['a', 'a'] })).join(' ')).toContain('items[4].visibleTo must list "a", "b" or both, each once');
    expect(accessCheck.validatePlan(withItem(5, { visibleTo: ['a', 'b'] })).join(' ')).toContain('items[5]: a access_removed item is visible to exactly one person');
  });

  it('is inconclusive, not a pass, when the server answers by keyword only', async () => {
    // The index is down: the server falls back to Graph keyword search, which
    // trims every hidden item itself, so the live-read barrier is never tested.
    world.index.call = async () => {
      throw new Error('index unavailable');
    };
    const { code, out } = await run();
    expect(out).not.toContain('PASS:');
    expect(out).toContain('keyword-only answer: unavailable; the meaning path did not run');
    expect(out).not.toMatch(/^PASS/m);
    expect(code).toBe(3);
  });

  it('is inconclusive when the person is over the meaning limit', async () => {
    const { code, out } = await run({
      fetchImpl: (async (url: string, init: { method?: string; headers: Record<string, string>; body?: string }) => {
        const res = await (fetchImpl as unknown as (u: string, i: unknown) => Promise<{ status: number; text: () => Promise<string>; json: () => Promise<unknown> }>)(url, init);
        if (!url.endsWith('/api/mcp') || !String(init.body).includes('tools/call')) return res;
        const msg = JSON.parse(await res.text()) as { result: { content: Array<{ text: string }> } };
        const answer = JSON.parse(msg.result.content[0].text) as Record<string, unknown>;
        delete answer.index;
        Object.assign(answer, { answeredBy: 'keyword', keywordOnlyReason: 'person_limit' });
        msg.result.content[0].text = JSON.stringify(answer);
        const text = JSON.stringify(msg);
        return { status: res.status, text: async () => text, json: async () => msg };
      }) as unknown as typeof fetch,
    });
    expect(out).toContain('keyword-only answer: person_limit');
    expect(out).not.toMatch(/^PASS/m);
    expect(code).toBe(3);
  });

  it('does not count an answer that claims the meaning path but searched no partition', () => {
    expect(accessCheck.meaningPathMissing({ answeredBy: 'meaning_and_keyword', results: [], count: 0 })).toBe('the answer searched no index partition');
    expect(accessCheck.meaningPathMissing({ answeredBy: 'meaning_and_keyword', index: { partitionsSearched: 0 } })).toBe('the answer searched no index partition');
    expect(accessCheck.meaningPathMissing({ answeredBy: 'keyword', keywordOnlyReason: 'Leaked Title' })).toBe('keyword-only answer; the meaning path did not run');
    expect(accessCheck.meaningPathMissing({ answeredBy: 'keyword', keywordOnlyReason: 'board_minutes' })).toBe('keyword-only answer; the meaning path did not run');
    for (const reason of ['unavailable', 'person_limit', 'busy', 'deadline', 'sites_loading', 'nothing_indexed']) {
      expect(accessCheck.meaningPathMissing({ answeredBy: 'keyword', keywordOnlyReason: reason })).toBe(`keyword-only answer: ${reason}; the meaning path did not run`);
    }
    expect(accessCheck.meaningPathMissing({ answeredBy: 'meaning_and_keyword', index: { partitionsSearched: 1 } })).toBeNull();
  });

  it('does not pass a hidden item the index was never shown to hold', async () => {
    // The confidential file never reached the index: Blake's questions can't
    // have been offered it, so not seeing it proves nothing about the live read.
    world.index.entries.splice(world.index.entries.findIndex((e) => e.itemId === '01CONFIDENTIAL01'), 1);
    const { code, out } = await run();
    const lines = out.split('\n');
    const blakeOnConfidential = lines.filter((l) => new RegExp(`^\\S+ +\\S+ +b +${ITEMS.confidential.marker}\\b`).test(l));
    expect(blakeOnConfidential.length).toBeGreaterThan(0);
    expect(blakeOnConfidential.every((l) => l.startsWith('INCONCLUSIVE'))).toBe(true);
    expect(out).toContain("its owner's question did not find it through the index");
    expect(out).toMatch(/^INCONCLUSIVE +confidential_folder +a +kestrelvane +\(their own item was found by keyword only/m);
    expect(lines.some((l) => l.startsWith('PASS') && l.includes(ITEMS.sharedWithOne.marker))).toBe(true);
    expect(code).toBe(3);
  });

  it('fails when an answer carries a trace of an item the asker can\'t open', async () => {
    const leaky = (async (url: string, init: { method?: string; headers: Record<string, string>; body?: string }) => {
      const res = await (fetchImpl as unknown as (u: string, i: unknown) => Promise<{ status: number; text: () => Promise<string>; json: () => Promise<unknown> }>)(url, init);
      if (!init.headers.authorization.endsWith(KEY_B) || !url.endsWith('/api/mcp') || !String(init.body).includes('tools/call')) return res;
      const text = (await res.text()).replace('"jsonrpc":', `"seen":"${ITEMS.confidential.marker}","jsonrpc":`);
      return { status: res.status, text: async () => text, json: async () => JSON.parse(text) };
    }) as unknown as typeof fetch;
    const { code, out } = await run({ fetchImpl: leaky });
    expect(code).toBe(1);
    expect(out).toContain('FAIL');
  });
});
