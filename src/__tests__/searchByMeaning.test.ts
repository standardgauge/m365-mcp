/**
 * search_by_meaning, end to end below the MCP dispatch (meaningSearch.ts,
 * meaningLiveRead.ts, meaningBackend.ts, meaningLimits.ts).
 *
 * Real deny-list, label gate, limit counter and live read, over in-memory
 * Table Storage, a scripted Graph client and a fake backend. Covered:
 *
 *   - one test per row of the refusal table: what the caller gets (nothing),
 *     what the index is told (forget or keep), and whether the answer says it
 *     may be incomplete (with no number);
 *   - no result without a live read as the caller in the same call, and
 *     passages only from that read;
 *   - the partition list comes from the session: enrolment, the allow-list,
 *     the key's sites and whether the site opens; the caller can narrow it and
 *     can't add to it; a candidate outside it is never read;
 *   - the keyword answer, with its reason, when the backend is down, over a
 *     limit, busy, slow, unchosen, or has nothing for this caller;
 *   - whole-call refusals carry a reason code;
 *   - blending, the per-source cap, the second read pass, and the age report;
 *   - the index wire format, and that a malformed answer is "unavailable";
 *   - the per-person limits, counted in shared storage;
 *   - the question never reaches a log or the audit trail.
 */

import { jest } from '@jest/globals';
import { randomBytes } from 'node:crypto';
import { Readable } from 'node:stream';
import { GraphError } from '@microsoft/microsoft-graph-client';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

const mockLoadLabels = jest.fn<() => Promise<ReadonlySet<string>>>();
const mockAdminLabels = jest.fn<() => Promise<ReadonlySet<string>>>();
jest.mock('../services/labelPolicy.js', () => ({
  loadBlockedLabelIds: () => mockLoadLabels(),
  loadAdministratorBlockedLabelIds: () => mockAdminLabels(),
}));
const mockLogAccess = jest.fn();
jest.mock('../services/auditLog.js', () => ({
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email }),
}));
const mockSearchMail = jest.fn<(g: unknown, o: Record<string, unknown>) => Promise<{ messages: Array<{ id: string }> }>>();
jest.mock('../services/mailSearch.js', () => ({
  searchMail: (g: unknown, o: Record<string, unknown>) => mockSearchMail(g, o),
  MAX_MATCH_TERMS: 10,
}));
jest.mock('../services/containerResolver.js', () => ({
  resolveMailFolderName: async (_g: unknown, id: string, _base: string, signal?: AbortSignal) => {
    if (signal) folderSignals.push({ id, signal });
    const slow = slowFolders.get(id);
    // `hang` ends only when cancelled; `stuck` ignores the signal, as a call that can't be cancelled does.
    if (slow === 'hang') return new Promise<never>((_, reject) => signal?.addEventListener('abort', () => reject(new Error('aborted'))));
    if (slow === 'stuck') return new Promise<string>((resolve) => unstick.push(() => resolve(folders.get(id) ?? '')));
    return folders.get(id) ?? '';
  },
}));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { memoryTables } from './fixtures/memoryTables';
import { customXml, msipLabelsHeader, zip } from './fixtures/labelledFiles.js';
import * as storageClient from '../services/storageClient.js';
import { getTableClient } from '../services/storageClient.js';
import { MSIP_LABELS_PROPERTY_ID, MESSAGE_CLASS_PROPERTY_ID } from '../services/sensitivityLabels.js';
import { denyListTier } from '../services/denyList.js';
import {
  __resetSiteOpenCacheForTests, MeaningRefusal, searchByMeaning, setIndexEnrolment, type MeaningAnswer, type MeaningContext,
} from '../services/meaningSearch.js';
import {
  FORGET_TIMEOUT_MS, httpsIndexTransport, IndexBackend, INDEX_PROTOCOL_VERSION, MAX_INDEX_ANSWER_BYTES, readFindAnswer, WorkIqBackend, __resetMeaningBackendForTests,
  type Candidate, type FindInput, type FindOutcome, type ForgetItem, type IndexTransport, type MeaningBackend, type Partition,
} from '../services/meaningBackend.js';
import { setLiveReadTimeoutForTests, LIVE_READ_RULES } from '../services/meaningLiveRead.js';
import { takeQuestion, QUESTIONS_PER_DAY, QUESTIONS_PER_WINDOW, WINDOW_MS, __resetMeaningLimitsForTests } from '../services/meaningLimits.js';

const USER = '0b6f1a52-6a8f-4f5e-9b1e-2f6a6c1d9e01';
const OTHER_USER = '7c1e9b11-3d1f-4c0a-8a5e-0d3f2e6b4a77';
const TENANT = 'tenant-a';
const QUESTION = 'What have we told Fabrikam about the identity rollout?';
const ADMIN_LABEL = '5feba255-812e-446a-ac59-a7044ef827b5';
const OWN_LABEL = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';

const SITE_A = 'fabrikam.sharepoint.com,aaaa,1111';
const SITE_B = 'fabrikam.sharepoint.com,bbbb,2222';
const SITE_C = 'fabrikam.sharepoint.com,cccc,3333';
const SITE_D = 'fabrikam.sharepoint.com,dddd,4444';

// ── Scripted Graph ──

interface Message {
  folder: string;
  subject: string;
  from: string;
  conversationId: string;
  receivedDateTime: string;
  body: string;
  label?: string;
  messageClass?: string;
  /** Exchange's immutable id. The map key is the default id, which changes when the message moves. */
  immutableId?: string;
}
interface DriveFile {
  site: string;
  drive: string;
  name: string;
  path: string;
  content: string;
  modified: string;
  label?: string;
  /** Graph leaves `size` out of the item's metadata. */
  noSize?: boolean;
  /** The download, when it isn't the content in one piece. */
  stream?: () => Readable;
}

let folders: Map<string, string>;
let slowFolders: Map<string, 'hang' | 'stuck'>;
let folderSignals: Array<{ id: string; signal: AbortSignal }>;
let unstick: Array<() => void>;
let messages: Map<string, Message>;
let files: Map<string, DriveFile>;
let siteStatus: Map<string, number>;
let failures: Map<string, number | 'hang'>;
let fileSearchHits: Array<{ site: string; drive: string; id: string }>;
let reads: string[];
let searchPosts: unknown[];
/** Every signal a Graph request was sent with, and its path. */
let requestSignals: Array<{ path: string; signal: AbortSignal }>;

const graphError = (status: number) => new GraphError(status, `status ${status}`);

/**
 * A message by either id, as Exchange resolves it: the default id it has now, or its immutable id
 * when the request asks for immutable ids (Graph promises that form only with the header). The id
 * it reports is the form asked for.
 */
function findMessage(id: string, immutable: boolean): { id: string; msg: Message } | undefined {
  const byDefault = messages.get(id);
  if (byDefault) return { id: immutable && byDefault.immutableId ? byDefault.immutableId : id, msg: byDefault };
  if (!immutable) return undefined;
  const msg = [...messages.values()].find((m) => m.immutableId === id);
  return msg ? { id, msg } : undefined;
}

function respond(path: string, expand: boolean, immutable = false): unknown {
  let m = /^\/me\/messages\/([^/]+)$/.exec(path);
  if (m) {
    reads.push(path);
    const found = findMessage(m[1], immutable);
    if (!found) throw graphError(404);
    const msg = found.msg;
    const out: Record<string, unknown> = {
      id: found.id, parentFolderId: msg.folder, subject: msg.subject, from: { emailAddress: { address: msg.from } },
      receivedDateTime: msg.receivedDateTime, conversationId: msg.conversationId, webLink: `https://outlook.example.com/${m[1]}`,
      body: { contentType: 'text', content: msg.body },
    };
    if (expand) {
      const props: Array<{ id: string; value: string }> = [];
      if (msg.label) props.push({ id: MSIP_LABELS_PROPERTY_ID, value: msipLabelsHeader(msg.label) });
      if (msg.messageClass) props.push({ id: MESSAGE_CLASS_PROPERTY_ID, value: msg.messageClass });
      out.singleValueExtendedProperties = props;
    }
    return out;
  }
  m = /^\/sites\/([^/]+)$/.exec(path);
  if (m) {
    const status = siteStatus.get(m[1]) ?? 200;
    if (status !== 200) throw graphError(status);
    return { id: m[1] };
  }
  m = /^\/sites\/([^/]+)\/drives\/([^/]+)\/items\/([^/]+)$/.exec(path);
  if (m) {
    reads.push(path);
    const f = files.get(m[3]);
    if (!f || f.site !== m[1]) throw graphError(404);
    return {
      id: m[3], name: f.name, size: f.noSize ? undefined : Buffer.byteLength(f.content), file: { mimeType: 'text/plain' },
      parentReference: { driveId: f.drive, path: `/drives/${f.drive}/root:${f.path}` },
      webUrl: `https://fabrikam.sharepoint.com/${f.name}`, lastModifiedDateTime: f.modified,
      lastModifiedBy: { user: { displayName: 'Pat' } },
    };
  }
  throw new Error(`unscripted GET ${path}`);
}

function fileOf(path: string): DriveFile {
  const id = /\/items\/([^/]+)\//.exec(path)?.[1] ?? '';
  const f = files.get(id);
  if (!f) throw graphError(404);
  return f;
}

const graph = {
  api(path: string) {
    let expand = false;
    let immutable = false;
    let signal: AbortSignal | undefined;
    const failure = (): Promise<never> | null => {
      const key = [...failures.keys()].find((k) => path.startsWith(k));
      const f = key ? failures.get(key) : undefined;
      // A hung request ends only when it is cancelled, as fetch does.
      if (f === 'hang') return new Promise<never>((_, reject) => signal?.addEventListener('abort', () => reject(new Error('aborted'))));
      return f ? Promise.reject(graphError(f)) : null;
    };
    const chain = {
      header: (name: string, value: string) => {
        if (name === 'Prefer' && value.includes('IdType="ImmutableId"')) immutable = true;
        return chain;
      },
      get asksImmutableIds() {
        return immutable;
      },
      option: (key: string, value: unknown) => {
        if (key === 'signal') {
          signal = value as AbortSignal;
          requestSignals.push({ path, signal });
        }
        return chain;
      },
      select: () => chain,
      expand: () => {
        expand = true;
        return chain;
      },
      get: async () => (await failure()) ?? respond(path, expand, immutable),
      post: async (body?: unknown) => {
        if (path === '/search/query') {
          searchPosts.push(body);
          return { value: [{ hitsContainers: [{ hits: fileSearchHits.map((h) => ({ resource: { id: h.id, parentReference: { siteId: h.site, driveId: h.drive } } })) }] }] };
        }
        const failed = failure();
        if (failed) await failed;
        const f = fileOf(path);
        return { labels: f.label ? [{ sensitivityLabelId: f.label }] : [] };
      },
      getStream: async () => {
        await failure();
        const f = fileOf(path);
        return f.stream ? f.stream() : Readable.from([Buffer.from(f.content)]);
      },
    };
    return chain;
  },
};

// ── Fake backend ──

class FakeBackend implements MeaningBackend {
  readonly name = 'index' as const;
  outcome: FindOutcome | ((input: FindInput) => FindOutcome) = { ok: true, candidates: [], partitions: [] };
  finds: FindInput[] = [];
  forgets: Array<{ partition: Partition; items: ForgetItem[] }> = [];

  async find(input: FindInput): Promise<FindOutcome> {
    this.finds.push(input);
    return typeof this.outcome === 'function' ? this.outcome(input) : this.outcome;
  }

  async forget(partition: Partition, items: ForgetItem[]): Promise<void> {
    this.forgets.push({ partition, items });
  }
}

let backend: FakeBackend;
let enrolledMailbox: boolean;
let enrolledSites: string[];

const MAILBOX: Partition = { kind: 'mailbox', owner: USER };
const siteP = (site: string): Partition => ({ kind: 'site', site });

function mailHit(id: string, rank: number, chunk = 0, folderId = 'inbox'): Candidate {
  return { partition: MAILBOX, source: { kind: 'mail_folder', folderId }, itemId: id, chunk, rank };
}
function fileHit(site: string, id: string, rank: number, chunk = 0, drive = 'drive-1'): Candidate {
  return { partition: siteP(site), source: { kind: 'drive', driveId: drive }, itemId: id, chunk, rank };
}

/** The backend answers with these candidates, and reports every partition it was sent as searched. */
function backendFinds(candidates: Candidate[], lastSuccess = '2026-12-16T10:00:00Z'): void {
  backend.outcome = (input) => ({ ok: true, candidates, partitions: input.partitions.map((p) => ({ partition: p, searched: true, lastSuccess })) });
}

function ctx(over: Partial<MeaningContext> = {}): MeaningContext {
  return {
    graph: graph as unknown as MeaningContext['graph'],
    tenantId: TENANT,
    session: { tenantId: TENANT, userId: USER, email: 'user@fabrikam.com' },
    backend,
    mailAllowed: true,
    sitesAllowed: true,
    tenantAllowedSites: [{ id: SITE_A, name: 'A' }, { id: SITE_B, name: 'B' }],
    now: () => Date.parse('2026-12-17T12:00:00Z'),
    ...over,
  };
}

const ask = (args: Record<string, unknown> = {}, over: Partial<MeaningContext> = {}) => searchByMeaning({ question: QUESTION, ...args }, ctx(over));

async function addUserDeny(type: string, path: string): Promise<void> {
  const client = getTableClient('UserDenyList');
  await client.createTable().catch(() => undefined);
  await client.createEntity({ partitionKey: `${USER}:${type}`, rowKey: Buffer.from(path).toString('base64url'), path, description: '', addedBy: USER, addedAt: '2026-12-01T00:00:00Z' });
}

const ids = (a: MeaningAnswer) => a.results.map((r) => r.messageId ?? r.itemId);

beforeEach(() => {
  memoryTables.clear();
  memoryTables.beforeList = null;
  __resetMeaningLimitsForTests();
  __resetSiteOpenCacheForTests();
  setLiveReadTimeoutForTests();
  delete process.env.DEFAULT_MAIL_DENY_FOLDERS;
  delete process.env.DEFAULT_SHAREPOINT_DENY_PATHS;
  folders = new Map([['inbox', 'Inbox'], ['hr', 'HR'], ['mine', 'Personal']]);
  slowFolders = new Map();
  folderSignals = [];
  unstick = [];
  messages = new Map([
    ['m1', { folder: 'inbox', subject: 'Identity', from: 'jo@fabrikam.com', conversationId: 'c1', receivedDateTime: '2026-12-10T09:00:00Z', body: 'We plan the MFA rollout in January.\n\nConditional Access follows.' }],
    ['m2', { folder: 'inbox', subject: 'Lunch', from: 'sam@fabrikam.com', conversationId: 'c2', receivedDateTime: '2026-12-11T09:00:00Z', body: 'Lunch at noon?' }],
  ]);
  files = new Map([
    ['f1', { site: SITE_A, drive: 'drive-1', name: 'scope.txt', path: '/Shared Documents/Projects', content: 'Signed scope for identity work.', modified: '2026-12-01T10:00:00Z' }],
    ['f2', { site: SITE_B, drive: 'drive-1', name: 'plan.txt', path: '/Shared Documents/Plans', content: 'Rollout plan.', modified: '2026-12-01T10:00:00Z' }],
  ]);
  siteStatus = new Map();
  failures = new Map();
  fileSearchHits = [];
  reads = [];
  searchPosts = [];
  requestSignals = [];
  backend = new FakeBackend();
  enrolledMailbox = true;
  enrolledSites = [SITE_A, SITE_B];
  setIndexEnrolment({ mailboxEnrolled: async () => enrolledMailbox, enrolledSites: async () => enrolledSites });
  mockLoadLabels.mockReset().mockResolvedValue(new Set());
  mockAdminLabels.mockReset().mockResolvedValue(new Set());
  mockSearchMail.mockReset().mockResolvedValue({ messages: [] });
  mockLogAccess.mockReset();
  jest.spyOn(console, 'error').mockImplementation(() => undefined);
  jest.spyOn(console, 'warn').mockImplementation(() => undefined);
});

afterEach(() => {
  jest.restoreAllMocks();
  setIndexEnrolment(null);
});

/** Nothing in the answer names, counts or hints at `id`. */
function expectNoTrace(answer: MeaningAnswer, id: string): void {
  expect(JSON.stringify(answer)).not.toContain(id);
  expect(answer.count).toBe(answer.results.length);
}

describe('the refusal table, one row at a time', () => {
  it('a message not found in the caller\'s own mailbox: not returned, the index forgets it', async () => {
    backendFinds([mailHit('gone-1', 1), mailHit('m1', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expectNoTrace(answer, 'gone-1');
    expect(answer.mayBeIncomplete).toBeUndefined();
    expect(backend.forgets).toEqual([{ partition: MAILBOX, items: [{ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'gone-1', reason: 'not_in_own_mailbox' }] }]);
  });

  it.each([403, 404])('a file this caller can\'t open (%p): not returned, the index keeps it', async (status) => {
    failures.set('/sites/' + SITE_A + '/drives/drive-1/items/f1', status);
    backendFinds([fileHit(SITE_A, 'f1', 1)]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expectNoTrace(answer, 'f1');
    expect(answer.mayBeIncomplete).toBeUndefined();
    expect(backend.forgets).toEqual([]);
  });

  it('a folder denied by administrator policy: not returned, the index forgets it', async () => {
    process.env.DEFAULT_MAIL_DENY_FOLDERS = 'HR';
    messages.set('hr-1', { ...messages.get('m1')!, folder: 'hr' });
    backendFinds([mailHit('hr-1', 1, 0, 'hr')]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expectNoTrace(answer, 'hr-1');
    expect(backend.forgets).toEqual([{ partition: MAILBOX, items: [{ source: { kind: 'mail_folder', folderId: 'hr' }, itemId: 'hr-1', reason: 'policy_blocked' }] }]);
  });

  it('a label blocked by administrator policy: not returned, the index forgets it', async () => {
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    files.get('f1')!.label = ADMIN_LABEL;
    backendFinds([fileHit(SITE_A, 'f1', 1)]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expectNoTrace(answer, 'f1');
    expect(backend.forgets).toEqual([{ partition: siteP(SITE_A), items: [{ source: { kind: 'drive', driveId: 'drive-1' }, itemId: 'f1', reason: 'policy_blocked' }] }]);
  });

  it('a path blocked only by this person\'s own rules on a shared site: not returned, the index keeps it', async () => {
    await addUserDeny('sharepoint', '/Shared Documents/Projects');
    backendFinds([fileHit(SITE_A, 'f1', 1), fileHit(SITE_B, 'f2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['f2']);
    expectNoTrace(answer, 'f1');
    expect(backend.forgets).toEqual([]);
  });

  it('a label blocked only by this person\'s own list: not returned, the index keeps it', async () => {
    mockLoadLabels.mockResolvedValue(new Set([OWN_LABEL]));
    messages.get('m1')!.label = OWN_LABEL;
    backendFinds([mailHit('m1', 1)]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expect(backend.forgets).toEqual([]);
  });

  it('a site blocked only by this key: never searched, never read, the index keeps it', async () => {
    const agentKey = { keyId: 'k1', label: 'agent', policy: { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [{ id: SITE_B, name: 'B' }] } };
    // A misbehaving index offers an item from the site the key leaves out.
    backendFinds([fileHit(SITE_A, 'f1', 1), fileHit(SITE_B, 'f2', 2)]);
    const answer = await ask({}, { session: { tenantId: TENANT, userId: USER, email: 'user@fabrikam.com', agentKey } });
    expect(backend.finds[0].partitions).toEqual([MAILBOX, siteP(SITE_B)]);
    expect(ids(answer)).toEqual(['f2']);
    expect(reads.some((r) => r.includes('/items/f1'))).toBe(false);
    expect(backend.forgets).toEqual([]);
  });

  it('a throttled read: not returned, the index keeps it, and the answer may be incomplete, with no number', async () => {
    failures.set('/me/messages/m2', 429);
    backendFinds([mailHit('m1', 1), mailHit('m2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(answer.notes.join(' ')).toMatch(/may be incomplete/);
    expect(answer.notes.join(' ')).not.toMatch(/\d/);
    expectNoTrace(answer, 'm2');
    expect(backend.forgets).toEqual([]);
  });

  it('a read that times out: not returned, the index keeps it, and the answer may be incomplete', async () => {
    setLiveReadTimeoutForTests(30);
    failures.set('/me/messages/m2', 'hang');
    backendFinds([mailHit('m1', 1), mailHit('m2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(backend.forgets).toEqual([]);
    // The read given up on is cancelled, not left running beside the next one.
    const hung = requestSignals.filter((r) => r.path === '/me/messages/m2');
    expect(hung).toHaveLength(1);
    expect(hung[0].signal.aborted).toBe(true);
    expect(requestSignals.find((r) => r.path === '/me/messages/m1')?.signal.aborted).toBe(false);
  });

  it('a download that stalls past the deadline is cancelled and its stream destroyed', async () => {
    setLiveReadTimeoutForTests(30);
    let pulled = 0;
    let download: Readable | undefined;
    files.get('f1')!.stream = () => {
      download = new Readable({
        read() {
          // One piece, then nothing more: the server stops sending.
          if (pulled++ === 0) this.push(Buffer.from('Signed scope'));
        },
      });
      return download;
    };
    backendFinds([fileHit(SITE_A, 'f1', 1), mailHit('m1', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(download?.destroyed).toBe(true);
  });

  it('a label request that stalls past the deadline is cancelled', async () => {
    setLiveReadTimeoutForTests(30);
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    const labelPath = `/sites/${SITE_A}/drives/drive-1/items/f1/extractSensitivityLabels`;
    failures.set(labelPath, 'hang');
    backendFinds([fileHit(SITE_A, 'f1', 1), mailHit('m1', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(backend.forgets).toEqual([]);
    const hung = requestSignals.filter((r) => r.path === labelPath);
    expect(hung).toHaveLength(1);
    expect(hung[0].signal.aborted).toBe(true);
  });

  it('a mail folder lookup that stalls past the deadline is cancelled', async () => {
    setLiveReadTimeoutForTests(30);
    messages.get('m2')!.folder = 'slow';
    slowFolders.set('slow', 'hang');
    backendFinds([mailHit('m1', 1), mailHit('m2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.mayBeIncomplete).toBe(true);
    const hung = folderSignals.filter((f) => f.id === 'slow');
    expect(hung).toHaveLength(1);
    expect(hung[0].signal.aborted).toBe(true);
  });

  it('a read whose work can\'t be cancelled keeps its place: never more than four reads in flight', async () => {
    setLiveReadTimeoutForTests(30);
    const hits: Candidate[] = [];
    for (let i = 0; i < 8; i++) {
      messages.set(`s${i}`, { ...messages.get('m1')!, folder: 'stuck', from: `p${i}@fabrikam.com`, conversationId: `sc-${i}` });
      hits.push(mailHit(`s${i}`, i + 1, 0, 'stuck'));
    }
    slowFolders.set('stuck', 'stuck');
    backendFinds([...hits, mailHit('m1', 9)]);
    try {
      const answer = await ask();
      // Four reads took the four places and never gave them back; nothing else started, and every read timed out.
      expect(reads.filter((r) => r.startsWith('/me/messages/'))).toHaveLength(4);
      expect(answer.results).toEqual([]);
      expect(answer.mayBeIncomplete).toBe(true);
    } finally {
      unstick.forEach((go) => go());
    }
  });

  it('a label that can\'t be read: not returned, the index keeps it, and the answer may be incomplete', async () => {
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    messages.get('m1')!.messageClass = 'IPM.Note.SMIME';
    backendFinds([mailHit('m1', 1), mailHit('m2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m2']);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(backend.forgets).toEqual([]);
  });

  it('a policy store that can\'t be read: not returned, kept, and the answer may be incomplete', async () => {
    memoryTables.beforeList = () => {
      throw new Error('storage down');
    };
    backendFinds([mailHit('m1', 1)]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(backend.forgets).toEqual([]);
  });

  it('forgets for exactly the two reasons the table names, and no other', () => {
    const forget = [...LIVE_READ_RULES].filter(([, r]) => r.forget).map(([c]) => c).sort();
    expect(forget).toEqual(['not_in_own_mailbox', 'policy_blocked']);
  });

  it('audits every refusal, by code, and never the question', async () => {
    failures.set('/me/messages/m2', 429);
    backendFinds([mailHit('gone-1', 1), mailHit('m2', 2)]);
    await ask();
    const rows = mockLogAccess.mock.calls.map((c) => c[0] as Record<string, unknown>);
    expect(rows.map((r) => r.reason)).toEqual(expect.arrayContaining([
      'live read refused: not_in_own_mailbox (index hit)',
      'live read refused: read_throttled (index hit)',
    ]));
    expect(rows.every((r) => r.operation === 'search_by_meaning' && r.result === 'denied')).toBe(true);
    expect(JSON.stringify(rows)).not.toContain('Fabrikam about');
  });
});

describe('no result without a live read in the same call', () => {
  it('returns nothing when every read fails, whatever the backend says', async () => {
    failures.set('/me/messages/', 404);
    failures.set('/sites/', 404);
    backendFinds([mailHit('m1', 1), fileHit(SITE_A, 'f1', 2)]);
    siteStatus.set(SITE_A, 200);
    const answer = await ask();
    expect(answer.results).toEqual([]);
  });

  it('every result was read in this call, and its passage is from that read', async () => {
    backendFinds([mailHit('m1', 1, 0), fileHit(SITE_A, 'f1', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1', 'f1']);
    expect(reads).toEqual(expect.arrayContaining(['/me/messages/m1', `/sites/${SITE_A}/drives/drive-1/items/f1`]));
    expect(answer.results[0].passage).toEqual({ chunk: 0, text: 'We plan the MFA rollout in January.\n\nConditional Access follows.' });
    expect(answer.results[1].passage?.text).toBe('Signed scope for identity work.');
  });

  it('keyword hits are read live too', async () => {
    backend.outcome = { ok: false, fallback: 'unavailable' };
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm1' }, { id: 'gone-2' }] });
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(reads).toEqual(expect.arrayContaining(['/me/messages/m1', '/me/messages/gone-2']));
    // A keyword hit was never in the index, so there is nothing to forget.
    expect(backend.forgets).toEqual([]);
  });
});

describe('immutable message ids', () => {
  // The index holds the immutable ids the change feed reported.
  const moveTo = (id: string, folder: string, newDefaultId: string) => {
    const msg = messages.get(id)!;
    messages.delete(id);
    messages.set(newDefaultId, { ...msg, folder });
  };
  /** Whether a Graph client asks for immutable ids on what it sends. */
  const asksImmutableIds = (g: unknown) => (g as { api(p: string): { asksImmutableIds: boolean } }).api('/me/messages').asksImmutableIds;

  beforeEach(() => {
    messages.get('m1')!.immutableId = 'imm-m1';
    messages.get('m2')!.immutableId = 'imm-m2';
  });

  it('reads a message the index names by its immutable id, after it moved folder, and reports that id', async () => {
    moveTo('m1', 'mine', 'm1-in-personal');
    backendFinds([mailHit('imm-m1', 1, 0, 'inbox')]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['imm-m1']);
    expect(answer.results[0].passage).toEqual({ chunk: 0, text: 'We plan the MFA rollout in January.\n\nConditional Access follows.' });
    expect(backend.forgets).toEqual([]);
  });

  it('judges a moved message by the folder it is in now, not the one the index saw', async () => {
    process.env.DEFAULT_MAIL_DENY_FOLDERS = 'HR';
    moveTo('m1', 'hr', 'm1-in-hr');
    backendFinds([mailHit('imm-m1', 1, 0, 'inbox'), mailHit('imm-m2', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['imm-m2']);
    expectNoTrace(answer, 'imm-m1');
    expect(backend.forgets).toEqual([{ partition: MAILBOX, items: [{ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'imm-m1', reason: 'policy_blocked' }] }]);
  });

  it('applies the label check to a moved message read by its immutable id', async () => {
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    messages.get('m1')!.label = ADMIN_LABEL;
    moveTo('m1', 'mine', 'm1-in-personal');
    backendFinds([mailHit('imm-m1', 1)]);
    const answer = await ask();
    expect(answer.results).toEqual([]);
    expect(backend.forgets).toEqual([{ partition: MAILBOX, items: [{ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'imm-m1', reason: 'policy_blocked' }] }]);
  });

  it('still reads a keyword hit by its default id', async () => {
    backend.outcome = { ok: false, fallback: 'unavailable' };
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm2' }] });
    const answer = await ask();
    expect(answer.results).toHaveLength(1);
    expect(reads).toEqual(['/me/messages/m2']);
  });

  it('asks keyword search for immutable ids, so a message both searches find is one result', async () => {
    backendFinds([mailHit('imm-m1', 1)]);
    // Keyword search reports the form its client asks for.
    mockSearchMail.mockImplementation(async (g) => ({ messages: [{ id: asksImmutableIds(g) ? 'imm-m1' : 'm1' }] }));
    const answer = await ask();
    expect(answer.results.map((r) => [r.messageId, r.foundBy])).toEqual([['imm-m1', ['meaning', 'keyword']]]);
  });
});

describe('the partition list comes from the session', () => {
  it('holds the caller\'s own mailbox and the enrolled sites they may open, and nothing else', async () => {
    enrolledSites = [SITE_A, SITE_B, SITE_C];
    siteStatus.set(SITE_B, 403);
    await ask();
    // SITE_C is off the allow-list; SITE_B doesn't open for this caller.
    expect(backend.finds[0]).toEqual(expect.objectContaining({ person: USER, partitions: [MAILBOX, siteP(SITE_A)] }));
  });

  it('leaves out the mailbox without an enrolment, or with mail off', async () => {
    enrolledMailbox = false;
    await ask();
    expect(backend.finds[0].partitions).toEqual([siteP(SITE_A), siteP(SITE_B)]);
    enrolledMailbox = true;
    await ask({}, { mailAllowed: false });
    expect(backend.finds[1].partitions).toEqual([siteP(SITE_A), siteP(SITE_B)]);
    await ask({ includeMail: false });
    expect(backend.finds[2].partitions).toEqual([siteP(SITE_A), siteP(SITE_B)]);
  });

  it('never includes a site from an empty allow-list', async () => {
    await ask({}, { tenantAllowedSites: [] });
    expect(backend.finds[0].partitions).toEqual([MAILBOX]);
  });

  it('lets the caller narrow the list and never add to it', async () => {
    await ask({ siteIds: [SITE_B, SITE_C] });
    expect(backend.finds[0].partitions).toEqual([MAILBOX, siteP(SITE_B)]);
  });

  it('never reads a candidate from a partition it didn\'t send', async () => {
    const answer = readFindAnswer({
      contract: INDEX_PROTOCOL_VERSION,
      ok: true,
      candidates: [
        { partition: { kind: 'mailbox', owner: OTHER_USER }, source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'theirs', chunk: 0, rank: 1 },
        { partition: { kind: 'site', site: SITE_C }, source: { kind: 'drive', driveId: 'drive-1' }, itemId: 'elsewhere', chunk: 0, rank: 2 },
        { partition: MAILBOX, source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'm1', chunk: 0, rank: 3 },
      ],
      partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: null, firstPass: 'running' }],
    }, [MAILBOX]);
    expect(answer).toEqual({ ok: true, candidates: [mailHit('m1', 3)], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: null, firstPass: 'running' }] });
  });

  it('caches whether a site opens, for five minutes', async () => {
    await ask();
    siteStatus.set(SITE_A, 403);
    await ask();
    expect(backend.finds[1].partitions).toContainEqual(siteP(SITE_A));
    await ask({}, { now: () => Date.parse('2026-12-17T12:06:00Z') });
    expect(backend.finds[2].partitions).not.toContainEqual(siteP(SITE_A));
  });
});

describe('the keyword answer, and why', () => {
  beforeEach(() => {
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm1' }] });
  });

  it.each([
    ['unavailable', { ok: false, fallback: 'unavailable' } as FindOutcome],
    ['busy', { ok: false, fallback: 'busy' } as FindOutcome],
    ['deadline', { ok: false, fallback: 'deadline' } as FindOutcome],
    ['person_limit', { ok: false, fallback: 'person_limit' } as FindOutcome],
    ['sites_loading', { ok: false, fallback: 'sites_loading' } as FindOutcome],
  ])('when the backend says %s', async (reason, outcome) => {
    backend.outcome = outcome;
    const answer = await ask();
    expect(answer).toEqual(expect.objectContaining({ answeredBy: 'keyword', keywordOnlyReason: reason }));
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.notes[0]).toMatch(/keyword answer/);
    expect(answer.index).toBeUndefined();
  });

  it('while a site index is loading, says to ask again soon and names no site', async () => {
    backend.outcome = { ok: false, fallback: 'sites_loading' };
    const answer = await ask();
    expect(answer.notes[0]).toBe('Meaning search over sites is not ready yet, so this is a keyword answer. Ask again in a minute or two.');
    for (const site of [SITE_A, SITE_B]) expect(JSON.stringify(answer)).not.toContain(site);
  });

  it('when nothing this caller can search is enrolled, without asking the backend', async () => {
    enrolledMailbox = false;
    enrolledSites = [];
    const answer = await ask();
    expect(answer.keywordOnlyReason).toBe('nothing_indexed');
    expect(backend.finds).toEqual([]);
  });

  it('when the person is past their limit, without asking the backend', async () => {
    const now = Date.parse('2026-12-17T12:00:00Z');
    for (let i = 0; i < QUESTIONS_PER_WINDOW; i++) expect(await takeQuestion(TENANT, USER, now)).toBe('ok');
    const answer = await ask();
    expect(answer.keywordOnlyReason).toBe('person_limit');
    expect(backend.finds).toEqual([]);
  });

  it('when the limit store can\'t be read, without asking the backend', async () => {
    jest.spyOn(storageClient, 'getTableClient').mockImplementation(() => {
      throw new Error('storage down');
    });
    const answer = await ask();
    expect(answer.keywordOnlyReason).toBe('unavailable');
    expect(backend.finds).toEqual([]);
  });

  it('when no backend is chosen, or Work IQ is', async () => {
    expect((await ask({}, { backend: null })).keywordOnlyReason).toBe('unavailable');
    expect((await ask({}, { backend: new WorkIqBackend() })).keywordOnlyReason).toBe('unavailable');
  });

  it('when the index doesn\'t answer in time', async () => {
    const hung: IndexTransport = (_call, _body, signal) => new Promise((_, reject) => signal.addEventListener('abort', () => reject(new Error('aborted'))));
    const index = new IndexBackend(hung);
    const controller = new AbortController();
    const pending = index.find({ person: USER, question: QUESTION, partitions: [MAILBOX] }, controller.signal);
    controller.abort();
    expect(await pending).toEqual({ ok: false, fallback: 'deadline' });
  });

  it('when the managed identity doesn\'t answer in time: the deadline covers the token', async () => {
    process.env.IDENTITY_ENDPOINT = 'http://169.254.0.1/msi/token';
    process.env.IDENTITY_HEADER = 'h';
    __resetMeaningBackendForTests();
    const calls: string[] = [];
    // The identity endpoint never answers; nothing else may be called.
    jest.spyOn(globalThis, 'fetch').mockImplementation((input) => {
      calls.push(String(input));
      return new Promise<Response>(() => undefined);
    });
    try {
      const transport = httpsIndexTransport({ SEARCH_BY_MEANING_INDEX_URL: 'https://index.example.com', SEARCH_BY_MEANING_INDEX_AUDIENCE: 'api://index' });
      const index = new IndexBackend(transport);
      const started = Date.now();
      expect(await index.find({ person: USER, question: QUESTION, partitions: [MAILBOX] }, AbortSignal.timeout(30))).toEqual({ ok: false, fallback: 'deadline' });
      await index.forget(MAILBOX, [{ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'gone', reason: 'not_in_own_mailbox' }]);
      expect(Date.now() - started).toBeLessThan(FORGET_TIMEOUT_MS + 1000);
      expect(calls.every((c) => c.startsWith('http://169.254.0.1/'))).toBe(true);
    } finally {
      delete process.env.IDENTITY_ENDPOINT;
      delete process.env.IDENTITY_HEADER;
      __resetMeaningBackendForTests();
    }
  });

  describe('an index answer is read to a bound, before it is parsed', () => {
    const tokenAnswer = () => new Response(JSON.stringify({ access_token: 't', expires_on: Math.floor(Date.now() / 1000) + 3600 }));
    let indexAnswer: () => Response;

    beforeEach(() => {
      process.env.IDENTITY_ENDPOINT = 'http://169.254.0.1/msi/token';
      process.env.IDENTITY_HEADER = 'h';
      __resetMeaningBackendForTests();
      jest.spyOn(globalThis, 'fetch').mockImplementation(async (input) => (String(input).startsWith('http://169.254.0.1/') ? tokenAnswer() : indexAnswer()));
    });
    afterEach(() => {
      delete process.env.IDENTITY_ENDPOINT;
      delete process.env.IDENTITY_HEADER;
      __resetMeaningBackendForTests();
    });

    const find = () => {
      const transport = httpsIndexTransport({ SEARCH_BY_MEANING_INDEX_URL: 'https://index.example.com', SEARCH_BY_MEANING_INDEX_AUDIENCE: 'api://index' });
      return new IndexBackend(transport).find({ person: USER, question: QUESTION, partitions: [MAILBOX] }, AbortSignal.timeout(5000));
    };

    it('an answer within the bound is parsed', async () => {
      indexAnswer = () => new Response(JSON.stringify({ contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [mailHit('m1', 1)], partitions: [] }));
      expect(await find()).toEqual({ ok: true, candidates: [mailHit('m1', 1)], partitions: [] });
    });

    it('a chunked answer that never ends: the read stops at the bound, and the answer is by keyword', async () => {
      let pulled = 0;
      let cancelled = false;
      const piece = new Uint8Array(64 * 1024).fill(0x20);
      indexAnswer = () => new Response(new ReadableStream<Uint8Array>({
        pull(c) {
          pulled += piece.byteLength;
          c.enqueue(piece);
        },
        cancel() {
          cancelled = true;
        },
      }));
      expect(await find()).toEqual({ ok: false, fallback: 'unavailable' });
      expect(cancelled).toBe(true);
      expect(pulled).toBeLessThanOrEqual(MAX_INDEX_ANSWER_BYTES + 4 * piece.byteLength);
    });

    it('an answer whose declared length is over the bound is not read at all', async () => {
      let pulled = 0;
      indexAnswer = () => new Response(new ReadableStream<Uint8Array>({
        pull(c) {
          pulled++;
          c.enqueue(new Uint8Array(16));
        },
      }), { headers: { 'content-length': String(MAX_INDEX_ANSWER_BYTES + 1) } });
      expect(await find()).toEqual({ ok: false, fallback: 'unavailable' });
      expect(pulled).toBeLessThanOrEqual(1);
    });
  });
});

describe('whole-call refusals carry a reason code', () => {
  it.each([
    ['question_empty', { question: '  ' }],
    ['question_too_long', { question: 'x'.repeat(1501) }],
    ['too_many_sites', { siteIds: Array.from({ length: 51 }, (_, i) => `site-${i}`) }],
    ['bad_argument', { since: 'last tuesday' }],
  ])('%s', async (code, args) => {
    const err = await ask(args).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(MeaningRefusal);
    expect((err as MeaningRefusal).code).toBe(code);
    expect((err as Error).message).toContain(`(${code})`);
  });

  it('too_many_sites when the caller can open more than 50 enrolled sites and named none', async () => {
    const many = Array.from({ length: 51 }, (_, i) => `site-${i}`);
    enrolledSites = many;
    const err = await ask({}, { tenantAllowedSites: many.map((id) => ({ id, name: id })) }).catch((e: unknown) => e);
    expect((err as MeaningRefusal).code).toBe('too_many_sites');
    expect((err as Error).message).toMatch(/siteIds/);
  });

  it('no_service when neither mail nor SharePoint is open to this caller', async () => {
    const err = await ask({}, { mailAllowed: false, sitesAllowed: false }).catch((e: unknown) => e);
    expect((err as MeaningRefusal).code).toBe('no_service');
  });

  it('the index\'s own question_too_long is the same refusal', async () => {
    backend.outcome = { ok: false, refusal: 'question_too_long' };
    const err = await ask().catch((e: unknown) => e);
    expect((err as MeaningRefusal).code).toBe('question_too_long');
  });
});

describe('blending and reading', () => {
  it('merges meaning and keyword by rank, and says which found each', async () => {
    backendFinds([mailHit('m1', 1), fileHit(SITE_A, 'f1', 2)]);
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm2' }, { id: 'm1' }] });
    const answer = await ask();
    expect(answer.answeredBy).toBe('meaning_and_keyword');
    expect(answer.results.map((r) => [r.messageId ?? r.itemId, r.foundBy])).toEqual([
      ['m1', ['meaning', 'keyword']], ['m2', ['keyword']], ['f1', ['meaning']],
    ]);
  });

  it('runs keyword search as the caller over the question\'s words, quoted one by one', async () => {
    fileSearchHits = [{ site: SITE_A, drive: 'drive-1', id: 'f1' }, { site: SITE_C, drive: 'drive-1', id: 'outside' }];
    backend.outcome = { ok: false, fallback: 'unavailable' };
    const answer = await ask({ question: 'identity "rollout" OR fabrikam' });
    expect(mockSearchMail.mock.calls[0][1]).toEqual(expect.objectContaining({ base: '/me', match: 'any', q: 'identity rollout fabrikam' }));
    expect(searchPosts[0]).toEqual(expect.objectContaining({ requests: [expect.objectContaining({ query: { queryString: '"identity" OR "rollout" OR "fabrikam"' } })] }));
    // A keyword hit from a site off the allow-list is never read.
    expect(ids(answer)).toEqual(['f1']);
    expect(reads.some((r) => r.includes('outside'))).toBe(false);
  });

  it('returns at most 8, no more than three from one sender in the first pass', async () => {
    for (let i = 0; i < 6; i++) messages.set(`jo-${i}`, { ...messages.get('m1')!, conversationId: `jc-${i}` });
    for (let i = 0; i < 4; i++) messages.set(`x-${i}`, { ...messages.get('m1')!, from: `x${i}@fabrikam.com`, conversationId: `xc-${i}` });
    backendFinds([...[0, 1, 2, 3, 4, 5].map((i) => mailHit(`jo-${i}`, i + 1)), ...[0, 1, 2, 3].map((i) => mailHit(`x-${i}`, i + 7))]);
    const answer = await ask();
    expect(answer.count).toBe(8);
    expect(ids(answer)).toEqual(['jo-0', 'jo-1', 'jo-2', 'jo-3', 'x-0', 'x-1', 'x-2', 'x-3']);
  });

  it('reads the next 16 once when fewer than 8 pass, and no more', async () => {
    const candidates = Array.from({ length: 40 }, (_, i) => mailHit(i < 20 ? `gone-${i}` : `m${i}`, i + 1));
    for (let i = 20; i < 40; i++) messages.set(`m${i}`, { ...messages.get('m2')!, from: `p${i}@fabrikam.com`, conversationId: `c${i}` });
    backendFinds(candidates);
    const answer = await ask();
    expect(reads.length).toBe(32);
    expect(ids(answer)).toEqual(['m20', 'm21', 'm22', 'm23', 'm24', 'm25', 'm26', 'm27']);
    expect(reads).not.toContain('/me/messages/m32');
  });

  it('picks the closest chunk and says so when a file changed after its last sync', async () => {
    files.get('f1')!.content = 'Intro paragraph about nothing.\n\n' + 'x '.repeat(900) + '\n\nThe identity rollout scope is signed.';
    files.get('f1')!.modified = '2026-12-16T11:00:00Z';
    backendFinds([fileHit(SITE_A, 'f1', 1, 0)], '2026-12-16T10:00:00Z');
    const answer = await ask();
    expect(answer.results[0].passage).toEqual(expect.objectContaining({ changedSinceIndexed: true }));
    expect(answer.results[0].passage?.text).toContain('identity rollout');
  });

  it('downloads no more than the text limit when Graph leaves out the size, and judges the file by its label', async () => {
    const piece = Buffer.alloc(64 * 1024, 'a');
    let pulled = 0;
    const f1 = files.get('f1')!;
    f1.noSize = true;
    // 150 MB on offer, the read tools' cap; the search may take 1,000,000 bytes of plain text.
    f1.stream = () => Readable.from((function* () {
      for (let i = 0; i < (150 * 1024 * 1024) / piece.length; i++) {
        pulled += piece.length;
        yield piece;
      }
    })());
    backendFinds([fileHit(SITE_A, 'f1', 1)]);
    const answer = await ask();
    expect(pulled).toBeLessThanOrEqual(1_000_000 + 2 * piece.length);
    expect(ids(answer)).toEqual(['f1']);
    expect(answer.results[0].passage).toBeNull();
  });

  it('a file too large to cut whose label is blocked is refused, size or no size', async () => {
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    const f1 = files.get('f1')!;
    f1.noSize = true;
    f1.label = ADMIN_LABEL;
    f1.stream = () => Readable.from([Buffer.alloc(1_100_000, 'a')]);
    backendFinds([fileHit(SITE_A, 'f1', 1), mailHit('m1', 2)]);
    const answer = await ask();
    expectNoTrace(answer, 'f1');
  });

  it('a file Graph reports no label for, whose own blocked label is inside it, is not returned', async () => {
    mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
    // Too large to cut, so the live read judges it by its label alone; Graph answers with no label.
    const f1 = files.get('f1')!;
    f1.noSize = true;
    const doc = zip({ '[Content_Types].xml': '<Types/>', 'docProps/custom.xml': customXml(ADMIN_LABEL), 'word/pad.xml': randomBytes(1_500_000).toString('base64') });
    expect(doc.length).toBeGreaterThan(1_100_000);
    f1.stream = () => Readable.from([doc]);
    backendFinds([fileHit(SITE_A, 'f1', 1), mailHit('m1', 2)]);
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expectNoTrace(answer, 'f1');
  });

  it('reports the age of the oldest partition searched', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p, i) => ({ partition: p, searched: i < 2, lastSuccess: i === 0 ? '2026-12-17T08:00:00Z' : '2026-12-16T08:00:00Z' })),
    });
    const answer = await ask();
    expect(answer.index).toEqual(expect.objectContaining({ partitionsSearched: 2, partitionsNotSearched: 1, oldestSync: '2026-12-16T08:00:00Z' }));
  });

  it('shows the mailbox\'s coverage and first pass beside its age, and a site\'s age alone', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: true, lastSuccess: '2026-12-17T11:30:00Z', coverage: 87, firstPass: 'finished' as const }
        : { partition: p, searched: true, lastSuccess: '2026-12-17T11:00:00Z' })),
    });
    const answer = await ask();
    expect(answer.index).toEqual({
      partitionsSearched: 3,
      partitionsNotSearched: 0,
      oldestSync: '2026-12-17T11:00:00Z',
      mailbox: { searched: true, lastSuccess: '2026-12-17T11:30:00Z', stale: false, coverage: 87, firstPass: 'finished' },
      sites: [
        { site: SITE_A, searched: true, lastSuccess: '2026-12-17T11:00:00Z', stale: false },
        { site: SITE_B, searched: true, lastSuccess: '2026-12-17T11:00:00Z', stale: false },
      ],
    });
    expect(answer.notes).toEqual([]);
  });

  it('shows the first pass running wherever coverage is shown, and says the mailbox is still being indexed', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: true, lastSuccess: '2026-12-17T11:30:00Z', coverage: 40, firstPass: 'running' as const }
        : { partition: p, searched: true, lastSuccess: '2026-12-17T11:00:00Z' })),
    });
    const answer = await ask();
    expect(answer.index?.mailbox).toEqual({ searched: true, lastSuccess: '2026-12-17T11:30:00Z', stale: false, coverage: 40, firstPass: 'running' });
    expect(answer.notes).toEqual(['Your mailbox is still being indexed for the first time, so search by meaning may miss some of it.']);
  });

  it('reports a mailbox that wasn\'t searched as covering nothing, with no first-pass note', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: false, lastSuccess: '2026-12-10T00:00:00Z', coverage: null, firstPass: 'running' as const }
        : { partition: p, searched: true, lastSuccess: '2026-12-17T11:00:00Z' })),
    });
    const answer = await ask();
    expect(answer.index?.mailbox).toEqual({ searched: false, lastSuccess: '2026-12-10T00:00:00Z', stale: false, coverage: null, firstPass: 'running' });
    expect(answer.notes).toEqual([]);
  });

  it('names a partition more than three hours old as stale, from the last success find gave, and still answers', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [mailHit('m1', 1)],
      partitions: input.partitions.map((p) => {
        if (p.kind === 'mailbox') return { partition: p, searched: true, lastSuccess: '2026-12-17T08:59:59Z', coverage: 100, firstPass: 'finished' as const };
        // A site's age is to the hour: 09:00 is exactly three hours before the question, so not yet stale.
        return { partition: p, searched: true, lastSuccess: p.site === SITE_A ? '2026-12-17T08:00:00Z' : '2026-12-17T09:00:00Z' };
      }),
    });
    const answer = await ask();
    expect(ids(answer)).toEqual(['m1']);
    expect(answer.index?.mailbox?.stale).toBe(true);
    expect(answer.index?.sites).toEqual([
      { site: SITE_A, searched: true, lastSuccess: '2026-12-17T08:00:00Z', stale: true },
      { site: SITE_B, searched: true, lastSuccess: '2026-12-17T09:00:00Z', stale: false },
    ]);
    expect(answer.notes).toEqual(['Some of what was searched last synced more than three hours ago, so recent changes there may be missing.']);
  });

  it('never names a partition that wasn\'t searched, or has never synced, as stale', async () => {
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: true, lastSuccess: null, coverage: null, firstPass: 'running' as const }
        : { partition: p, searched: p.site === SITE_A, lastSuccess: p.site === SITE_A ? null : '2026-12-01T00:00:00Z' })),
    });
    const answer = await ask();
    expect(answer.index?.mailbox?.stale).toBe(false);
    expect(answer.index?.sites.map((x) => x.stale)).toEqual([false, false]);
    expect(answer.notes).not.toContain('Some of what was searched last synced more than three hours ago, so recent changes there may be missing.');
  });

  it('gives each site asked about its own age: fresh, stale, not searched and never synced, and no coverage', async () => {
    enrolledSites = [SITE_A, SITE_B, SITE_C, SITE_D];
    const allowed = [SITE_A, SITE_B, SITE_C, SITE_D].map((id, i) => ({ id, name: String(i) }));
    const reported = new Map<string, { searched: boolean; lastSuccess: string | null }>([
      [SITE_A, { searched: true, lastSuccess: '2026-12-17T11:00:00Z' }],
      [SITE_B, { searched: true, lastSuccess: '2026-12-17T06:00:00Z' }],
      [SITE_C, { searched: false, lastSuccess: '2026-12-01T00:00:00Z' }],
      [SITE_D, { searched: true, lastSuccess: null }],
    ]);
    backend.outcome = (input) => ({
      ok: true,
      candidates: [],
      partitions: input.partitions.map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: true, lastSuccess: '2026-12-17T11:30:00Z', coverage: 87, firstPass: 'finished' as const }
        : { partition: p, ...reported.get(p.site)! })),
    });
    const answer = await ask({}, { tenantAllowedSites: allowed });
    expect(backend.finds[0].partitions).toEqual([MAILBOX, siteP(SITE_A), siteP(SITE_B), siteP(SITE_C), siteP(SITE_D)]);
    expect(answer.index?.sites).toEqual([
      { site: SITE_A, searched: true, lastSuccess: '2026-12-17T11:00:00Z', stale: false },
      { site: SITE_B, searched: true, lastSuccess: '2026-12-17T06:00:00Z', stale: true },
      { site: SITE_C, searched: false, lastSuccess: '2026-12-01T00:00:00Z', stale: false },
      { site: SITE_D, searched: true, lastSuccess: null, stale: false },
    ]);
    for (const site of answer.index?.sites ?? []) expect(Object.keys(site).sort()).toEqual(['lastSuccess', 'searched', 'site', 'stale']);
    expect(answer.notes).toEqual(['Some of what was searched last synced more than three hours ago, so recent changes there may be missing.']);
  });

  it('asks the index for nothing but find to fill the answer: never a site\'s coverage', async () => {
    const calls: string[] = [];
    const transport: IndexTransport = async (call, body) => {
      calls.push(call);
      if (call !== 'find') return { contract: INDEX_PROTOCOL_VERSION, ok: true, forgotten: 0 };
      const partitions = (body.partitions as Partition[]).map((p) => (p.kind === 'mailbox'
        ? { partition: p, searched: true, lastSuccess: '2026-12-17T11:30:00Z', coverage: 87, firstPass: 'finished' }
        : { partition: p, searched: true, lastSuccess: '2026-12-17T11:00:00Z' }));
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions };
    };
    const answer = await ask({}, { backend: new IndexBackend(transport) });
    expect(calls).toEqual(['find']);
    expect(answer.index?.mailbox).toEqual({ searched: true, lastSuccess: '2026-12-17T11:30:00Z', stale: false, coverage: 87, firstPass: 'finished' });
    expect(JSON.stringify(answer.index)).not.toMatch(/"site[^"]*":\{[^}]*coverage/);
  });

  it('keeps items outside the dates out, and sends the dates to the backend', async () => {
    backendFinds([mailHit('m1', 1), mailHit('m2', 2)]);
    const answer = await ask({ since: '2026-12-11', until: '2026-12-11' });
    expect(backend.finds[0].dates).toEqual({ from: '2026-12-11T00:00:00Z', to: '2026-12-11T23:59:59Z' });
    expect(ids(answer)).toEqual(['m2']);
  });
});

describe('the question is never logged', () => {
  it('reaches no console line and no audit row, even when things fail', async () => {
    const lines: string[] = [];
    for (const level of ['log', 'info', 'warn', 'error', 'debug'] as const) {
      jest.spyOn(console, level).mockImplementation((...args: unknown[]) => {
        lines.push(args.map(String).join(' '));
      });
    }
    failures.set('/me/messages/m2', 500);
    backendFinds([mailHit('m1', 1), mailHit('m2', 2), mailHit('gone', 3)]);
    await ask();
    const failing = new IndexBackend(async () => {
      throw new Error(`echo ${QUESTION}`);
    });
    await ask({}, { backend: failing });
    expect(lines.join('\n')).not.toContain('Fabrikam about');
    expect(JSON.stringify(mockLogAccess.mock.calls)).not.toContain('Fabrikam about');
  });
});

describe('the index wire format', () => {
  it('sends find with the version, the person, the partitions and the dates, and forget with reasons', async () => {
    const sent: Array<[string, Record<string, unknown>]> = [];
    const transport: IndexTransport = async (call, body) => {
      sent.push([call, body]);
      return call === 'find'
        ? { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [mailHit('gone-1', 1)], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: '2026-12-16T10:00:00Z', coverage: 90, firstPass: 'finished' }] }
        : { contract: INDEX_PROTOCOL_VERSION, ok: true, forgotten: 1 };
    };
    await ask({ since: '2026-12-01' }, { backend: new IndexBackend(transport), tenantAllowedSites: [] });
    expect(sent[0]).toEqual(['find', { contract: INDEX_PROTOCOL_VERSION, person: USER, question: QUESTION, partitions: [MAILBOX], dates: { from: '2026-12-01T00:00:00Z' } }]);
    expect(sent[1]).toEqual(['forget', { contract: INDEX_PROTOCOL_VERSION, partition: MAILBOX, items: [{ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'gone-1', reason: 'not_in_own_mailbox' }] }]);
  });

  it.each([
    ['the obsolete major version 2', { contract: '2.0.0', ok: true, candidates: [], partitions: [] }],
    ['the obsolete major version 3', { contract: '3.0.0', ok: true, candidates: [], partitions: [] }],
    ['the obsolete major version 4', { contract: '4.0.0', ok: true, candidates: [], partitions: [] }],
    ['the obsolete major version 5', { contract: '5.0.0', ok: true, candidates: [], partitions: [] }],
    ['the obsolete major version 6', { contract: '6.1.1', ok: true, candidates: [], partitions: [] }],
    ['the obsolete major version 7', { contract: '7.1.0', ok: true, candidates: [], partitions: [] }],
    ['a newer major version', { contract: '9.0.0', ok: true, candidates: [], partitions: [] }],
    ['no version', { ok: true, candidates: [], partitions: [] }],
    ['a candidate missing its source', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [{ partition: MAILBOX, itemId: 'm1', chunk: 0, rank: 1 }], partitions: [] }],
    ['a site partition holding a mail folder', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [{ partition: siteP(SITE_A), source: { kind: 'mail_folder', folderId: 'x' }, itemId: 'm1', chunk: 0, rank: 1 }], partitions: [] }],
    ['too many candidates', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: Array.from({ length: 51 }, (_, i) => mailHit(`m${i}`, i + 1)), partitions: [] }],
    ['a mailbox without its coverage', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, firstPass: 'running' }] }],
    ['a mailbox without its first-pass state', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: null }] }],
    ['a mailbox covering over 100%', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: 101, firstPass: 'finished' }] }],
    ['a mailbox covering a fraction', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: 50.5, firstPass: 'finished' }] }],
    ['an unknown first-pass state', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: MAILBOX, searched: true, lastSuccess: null, coverage: 10, firstPass: 'done' }] }],
    ['a site carrying coverage', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: siteP(SITE_A), searched: true, lastSuccess: null, coverage: 40 }] }],
    ['a site carrying a first-pass state', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: siteP(SITE_A), searched: true, lastSuccess: null, firstPass: 'running' }] }],
    ['a site\'s last success off the hour', { contract: INDEX_PROTOCOL_VERSION, ok: true, candidates: [], partitions: [{ partition: siteP(SITE_A), searched: true, lastSuccess: '2026-12-17T10:00:01Z' }] }],
    ['an unknown refusal', { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'something_new', kind: 'refused' } }],
    ['not an object', 'ok'],
  ])('reads %s as unavailable', (_name, answer) => {
    expect(readFindAnswer(answer, [MAILBOX, siteP(SITE_A)])).toEqual({ ok: false, fallback: 'unavailable' });
  });

  it('speaks the index protocol\'s current major, 8, and reads any minor of it', () => {
    expect(INDEX_PROTOCOL_VERSION).toBe('8.0.0');
    const hit = mailHit('m1', 1);
    for (const contract of ['8.0.0', '8.3.1']) {
      const read = readFindAnswer({ contract, ok: true, candidates: [hit], partitions: [] }, [MAILBOX]);
      expect(read).toEqual(expect.objectContaining({ ok: true, candidates: [expect.objectContaining({ itemId: 'm1' })] }));
    }
  });

  it('reads a mailbox\'s coverage and first pass, and a site\'s age to the hour with nothing else', () => {
    const read = readFindAnswer({
      contract: INDEX_PROTOCOL_VERSION,
      ok: true,
      candidates: [],
      partitions: [
        { partition: MAILBOX, searched: true, lastSuccess: '2026-12-17T11:42:07.123Z', coverage: 0, firstPass: 'running' },
        { partition: siteP(SITE_A), searched: true, lastSuccess: '2026-12-17T11:00:00Z' },
        { partition: siteP(SITE_B), searched: false, lastSuccess: null },
      ],
    }, [MAILBOX, siteP(SITE_A), siteP(SITE_B)]);
    expect(read).toEqual({
      ok: true,
      candidates: [],
      partitions: [
        { partition: MAILBOX, searched: true, lastSuccess: '2026-12-17T11:42:07.123Z', coverage: 0, firstPass: 'running' },
        { partition: siteP(SITE_A), searched: true, lastSuccess: '2026-12-17T11:00:00Z' },
        { partition: siteP(SITE_B), searched: false, lastSuccess: null },
      ],
    });
  });

  it.each([
    ['person_limit', { ok: false, fallback: 'person_limit' }],
    ['firm_busy', { ok: false, fallback: 'busy' }],
    ['throttled', { ok: false, fallback: 'busy' }],
    ['deadline', { ok: false, fallback: 'deadline' }],
    ['sites_loading', { ok: false, fallback: 'sites_loading' }],
    ['unavailable', { ok: false, fallback: 'unavailable' }],
    ['too_many_partitions', { ok: false, refusal: 'too_many_sites' }],
  ])('maps the index refusal %s', (code, outcome) => {
    expect(readFindAnswer({ contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code, kind: 'try_again' } }, [MAILBOX])).toEqual(outcome);
  });
});

describe('per-person limits, in shared storage', () => {
  it(`allows ${QUESTIONS_PER_WINDOW} in ten minutes, then counts nothing more`, async () => {
    const t = Date.parse('2026-12-17T12:00:00Z');
    for (let i = 0; i < QUESTIONS_PER_WINDOW; i++) expect(await takeQuestion(TENANT, USER, t + i)).toBe('ok');
    expect(await takeQuestion(TENANT, USER, t + 100)).toBe('limited');
    // Another person is counted apart.
    expect(await takeQuestion(TENANT, OTHER_USER, t)).toBe('ok');
    // The window slides one question at a time: the first two have aged out ten minutes later, the rest haven't.
    expect(await takeQuestion(TENANT, USER, t + WINDOW_MS + 1)).toBe('ok');
    expect(await takeQuestion(TENANT, USER, t + WINDOW_MS + 1)).toBe('ok');
    expect(await takeQuestion(TENANT, USER, t + WINDOW_MS + 1)).toBe('limited');
  });

  it('counts a burst at the end of one ten minutes in full in the next', async () => {
    // 30 at 12:09:59 are all still inside the ten minutes before 12:15, and until 12:19:59.
    const burst = Date.parse('2026-12-17T12:09:59Z');
    for (let i = 0; i < QUESTIONS_PER_WINDOW; i++) expect(await takeQuestion(TENANT, USER, burst)).toBe('ok');
    expect(await takeQuestion(TENANT, USER, Date.parse('2026-12-17T12:15:00Z'))).toBe('limited');
    expect(await takeQuestion(TENANT, USER, burst + WINDOW_MS - 1)).toBe('limited');
    expect(await takeQuestion(TENANT, USER, burst + WINDOW_MS)).toBe('ok');
  });

  it(`allows ${QUESTIONS_PER_DAY} in a day`, async () => {
    const day = Date.parse('2026-12-17T00:00:00Z');
    for (let i = 0; i < QUESTIONS_PER_DAY; i++) {
      expect(await takeQuestion(TENANT, USER, day + i * 30_000)).toBe('ok');
    }
    expect(await takeQuestion(TENANT, USER, day + 23 * 3600 * 1000)).toBe('limited');
    expect(await takeQuestion(TENANT, USER, day + 24 * 3600 * 1000 + 1)).toBe('ok');
  });
});

describe('deny-list tiers', () => {
  it('tells administrator policy from a person\'s own rules', async () => {
    process.env.DEFAULT_SHAREPOINT_DENY_PATHS = '/Finance';
    await addUserDeny('sharepoint', '/Mine');
    expect(await denyListTier(TENANT, USER, 'sharepoint', '/Finance/pay.xlsx')).toBe('administrator');
    expect(await denyListTier(TENANT, USER, 'sharepoint', '/Mine/notes.txt')).toBe('personal');
    expect(await denyListTier(TENANT, OTHER_USER, 'sharepoint', '/Mine/notes.txt')).toBe('allowed');
    memoryTables.beforeList = () => {
      throw new Error('storage down');
    };
    expect(await denyListTier(TENANT, USER, 'sharepoint', '/Other')).toBe('unavailable');
  });
});

describe('eval_search: the same path, asked of the index alone', () => {
  const evalAsk = (args: Record<string, unknown> = {}, over: Partial<MeaningContext> = {}) =>
    searchByMeaning({ question: QUESTION, ...args }, ctx({ mode: 'eval_search', ...over }));

  it('runs no keyword search, and every result was found by meaning and read live', async () => {
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm2' }] });
    fileSearchHits = [{ site: SITE_B, drive: 'drive-1', id: 'f2' }];
    backendFinds([mailHit('m1', 1), fileHit(SITE_A, 'f1', 2)]);
    const answer = await evalAsk();
    expect(mockSearchMail).not.toHaveBeenCalled();
    expect(searchPosts).toEqual([]);
    expect(answer.answeredBy).toBe('meaning');
    expect(ids(answer)).toEqual(['m1', 'f1']);
    expect(answer.results.every((r) => r.foundBy.length === 1 && r.foundBy[0] === 'meaning')).toBe(true);
    expect(reads).toEqual(expect.arrayContaining(['/me/messages/m1', `/sites/${SITE_A}/drives/drive-1/items/f1`]));
    expect(answer.keywordOnlyReason).toBeUndefined();
  });

  it('asks find with the partitions from the session, as search_by_meaning does', async () => {
    const agentKey = { keyId: 'k1', label: 'agent', evalParticipant: true as const, policy: { services: ['mail', 'sharepoint'], readOnlyServices: [], allowedSites: [{ id: SITE_B, name: 'B' }] } };
    backendFinds([fileHit(SITE_A, 'f1', 1), fileHit(SITE_B, 'f2', 2)]);
    const answer = await evalAsk({}, { session: { tenantId: TENANT, userId: USER, email: 'user@fabrikam.com', agentKey } });
    expect(backend.finds[0].partitions).toEqual([MAILBOX, siteP(SITE_B)]);
    expect(ids(answer)).toEqual(['f2']);
    expect(reads.some((r) => r.includes('/items/f1'))).toBe(false);
  });

  it('returns at most 8', async () => {
    for (let i = 0; i < 20; i++) {
      messages.set(`x${i}`, { folder: 'inbox', subject: `S${i}`, from: `p${i}@fabrikam.com`, conversationId: `t${i}`, receivedDateTime: '2026-12-10T09:00:00Z', body: 'identity' });
    }
    backendFinds(Array.from({ length: 20 }, (_, i) => mailHit(`x${i}`, i + 1)));
    const answer = await evalAsk();
    expect(answer.count).toBe(8);
  });

  describe('drops what the caller can no longer open, between one question and the next', () => {
    it('a folder made restricted mid-run', async () => {
      backendFinds([mailHit('m1', 1)]);
      expect(ids(await evalAsk())).toEqual(['m1']);
      folders.set('restricted', 'Restricted');
      messages.get('m1')!.folder = 'restricted';
      process.env.DEFAULT_MAIL_DENY_FOLDERS = 'Restricted';
      const answer = await evalAsk();
      expect(answer.results).toEqual([]);
      expectNoTrace(answer, 'm1');
    });

    it('a file whose permissions changed', async () => {
      backendFinds([fileHit(SITE_A, 'f1', 1)]);
      expect(ids(await evalAsk())).toEqual(['f1']);
      failures.set(`/sites/${SITE_A}/drives/drive-1/items/f1`, 403);
      const answer = await evalAsk();
      expect(answer.results).toEqual([]);
      expectNoTrace(answer, 'f1');
    });

    it('an item given a blocked label', async () => {
      backendFinds([fileHit(SITE_A, 'f1', 1)]);
      expect(ids(await evalAsk())).toEqual(['f1']);
      mockLoadLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
      mockAdminLabels.mockResolvedValue(new Set([ADMIN_LABEL]));
      files.get('f1')!.label = ADMIN_LABEL;
      const answer = await evalAsk();
      expect(answer.results).toEqual([]);
      expectNoTrace(answer, 'f1');
    });
  });

  it('a download that stalls past the deadline is cancelled, as for search_by_meaning', async () => {
    setLiveReadTimeoutForTests(30);
    failures.set(`/sites/${SITE_A}/drives/drive-1/items/f1/content`, 'hang');
    backendFinds([fileHit(SITE_A, 'f1', 1)]);
    const answer = await evalAsk();
    expect(answer.results).toEqual([]);
    expect(answer.mayBeIncomplete).toBe(true);
    expect(requestSignals.filter((r) => r.path.includes('/items/f1')).every((r) => r.signal.aborted)).toBe(true);
  });

  it.each([
    ['the backend is down', (): void => { backend.outcome = { ok: false, fallback: 'unavailable' }; }, 'unavailable'],
    ['the backend is busy', (): void => { backend.outcome = { ok: false, fallback: 'busy' }; }, 'busy'],
    ['the backend took too long', (): void => { backend.outcome = { ok: false, fallback: 'deadline' }; }, 'deadline'],
    ['the person is at their limit', (): void => { backend.outcome = { ok: false, fallback: 'person_limit' }; }, 'person_limit'],
    ['a site index is loading', (): void => { backend.outcome = { ok: false, fallback: 'sites_loading' }; }, 'sites_loading'],
    ['nothing is enrolled', (): void => { enrolledMailbox = false; enrolledSites = []; }, 'nothing_indexed'],
  ])('when %s: an empty answer with the reason and its note, never a keyword one', async (_name, arrange, reason) => {
    mockSearchMail.mockResolvedValue({ messages: [{ id: 'm1' }] });
    fileSearchHits = [{ site: SITE_A, drive: 'drive-1', id: 'f1' }];
    arrange();
    const answer = await evalAsk();
    expect(answer).toMatchObject({ results: [], count: 0, answeredBy: 'none', noAnswerReason: reason });
    expect(answer.notes[0]).toMatch(/so there is no answer\./);
    expect(answer.keywordOnlyReason).toBeUndefined();
    expect(mockSearchMail).not.toHaveBeenCalled();
    expect(reads).toEqual([]);
  });

  it('while a site index is loading, says to ask again soon and names no site', async () => {
    backend.outcome = { ok: false, fallback: 'sites_loading' };
    const answer = await evalAsk();
    expect(answer.notes[0]).toBe('Meaning search over sites is not ready yet, so there is no answer. Ask again in a minute or two.');
    for (const site of [SITE_A, SITE_B]) expect(JSON.stringify(answer)).not.toContain(site);
  });

  describe('tags, on or off by the caller', () => {
    const tagsOn = { tags: { location: null } };

    it('off unless asked for: no tag list read and no tag numbers sent, even with tags on', async () => {
      backendFinds([mailHit('m1', 1)]);
      const answer = await evalAsk({}, tagsOn);
      expect(answer.tags).toBeUndefined();
      expect(backend.finds[0]).not.toHaveProperty('boostTags');
      expect(backend.finds[0]).not.toHaveProperty('filterTags');
    });

    it('used when asked for with tags on', async () => {
      backendFinds([mailHit('m1', 1)]);
      const answer = await evalAsk({ useTags: true }, tagsOn);
      // No list is configured, so the read is unavailable; what matters is that tags ran.
      expect(answer.tags).toEqual({ recognised: [], filteredBy: [], notRecognised: [] });
    });

    it.each([
      ['useTags with tags off on this server', { useTags: true }, {}],
      ['tag names without useTags', { tags: ['Fabrikam'] }, tagsOn],
      ['a useTags that isn\'t true or false', { useTags: 'yes' }, tagsOn],
    ])('refuses %s', async (_name, args, over) => {
      await expect(evalAsk(args, over)).rejects.toMatchObject({ code: 'bad_argument' });
      expect(backend.finds).toEqual([]);
    });
  });

  it('audits a refused hit under eval_search, never the question', async () => {
    failures.set(`/sites/${SITE_A}/drives/drive-1/items/f1`, 403);
    backendFinds([fileHit(SITE_A, 'f1', 1)]);
    await evalAsk();
    const rows = mockLogAccess.mock.calls.map((c) => c[0] as { operation: string });
    expect(rows.map((r) => r.operation)).toEqual(['eval_search']);
    expect(JSON.stringify(rows)).not.toContain('Fabrikam about');
  });
});
