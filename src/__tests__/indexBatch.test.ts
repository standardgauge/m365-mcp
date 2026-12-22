/**
 * Batch read and batch check for an outside index (indexBatch.ts).
 *
 * Real deny-list and label-gate code, over in-memory Table Storage and a
 * scripted Graph client. Covered:
 *
 *   - off by default: with INDEX_SYNC_ENABLED unset both calls refuse before
 *     any Graph call or policy read;
 *   - reading the same item twice gives the same chunks and content version;
 *     mail comes back without its quoted reply or signature;
 *   - the check returns an id and an outcome and nothing else, and reads no
 *     body;
 *   - an empty label answer from Graph is not taken alone: a file whose own
 *     bytes carry a blocked label is removed by check and by read, and a check
 *     trusts the empty answer only with the token from a read of the same
 *     version under the same policy; with no label blocked nothing extra is
 *     called;
 *   - controls first: a denied folder, a site off the allow-list (an empty
 *     list included), a service switched off, mail switched off for the owner,
 *     a denied file path and a blocked label are `removed`, and no body is
 *     read for any of them;
 *   - a label that can't be read, or a label policy or deny-list store that
 *     can't be read, is `try_again`, never `allowed` and never `removed`;
 *   - an item not in the source named (another folder, another drive) or gone
 *     is `removed`;
 *   - Graph throttling is `try_again`, and the items not yet started in that
 *     batch wait without a Graph call;
 *   - more than 20 ids is refused;
 *   - output is bounded: an oversized message or text file is `changed` with
 *     no chunks and `tooLarge`, and a batch holds no more than
 *     INDEX_BATCH_MAX_CHARS of chunk text, the rest `try_again` (`batch_full`).
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import { GraphError } from '@microsoft/microsoft-graph-client';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

const mockLoadLabels = jest.fn<() => Promise<ReadonlySet<string>>>();
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: () => mockLoadLabels() }));
const mockLogAccess = jest.fn();
jest.mock('../services/auditLog.js', () => ({
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email }),
}));
const mockEnabled = jest.fn<() => Promise<string[]>>();
const mockAllowedSites = jest.fn<() => Promise<Array<{ id: string; name: string }>>>();
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => mockEnabled(),
  getAllowedSites: () => mockAllowedSites(),
}));
const mockUserOverrides = jest.fn<() => Promise<string[]>>();
jest.mock('../services/userServiceOverrides.js', () => ({ getUserServiceOverrides: () => mockUserOverrides() }));
const mockMailConfig = jest.fn<() => Promise<{ disable_mail_indexing: boolean }>>();
jest.mock('../services/userMailConfig.js', () => ({ getMailConfig: () => mockMailConfig() }));

process.env.AZURE_STORAGE_CONNECTION_STRING =
  'DefaultEndpointsProtocol=https;AccountName=test;AccountKey=dGVzdA==;EndpointSuffix=core.windows.net';

import { memoryTables } from './fixtures/memoryTables';
import { labelledDocx, msipLabelsHeader, unlabelledDocx } from './fixtures/labelledFiles.js';
import { MSIP_LABELS_PROPERTY_ID, MESSAGE_CLASS_PROPERTY_ID } from '../services/sensitivityLabels.js';
import {
  batchCheck, batchRead, indexTagColumns, IndexSyncDisabledError, TagColumnsError, INDEX_BATCH_MAX_CHARS, INDEX_BATCH_MAX_ITEMS, INDEX_ITEM_MAX_CHARS,
  INDEX_ITEM_MAX_INPUT_CHARS, type IndexBatchContext, type IndexSource, type ReadOutcome,
} from '../services/indexBatch.js';

const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const OTHER_LABEL = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';

// ── A scripted Graph client ──

interface Message {
  parentFolderId: string;
  subject: string;
  receivedDateTime: string;
  body: { contentType: string; content: string };
  label?: string;
  messageClass?: string;
  /** Exchange's immutable id. The map key is the default id, which changes when the message moves. */
  immutableId?: string;
}
interface DriveFile {
  driveId: string;
  name: string;
  path: string;
  mimeType: string;
  content: string | Buffer;
  label?: string;
  modified?: string;
  /** The file's list item fields, by internal column name. */
  fields?: Record<string, unknown>;
}

let folders: Map<string, { id: string; displayName: string }>;
let messages: Map<string, Message>;
let drives: Set<string>;
let files: Map<string, DriveFile>;
/** Graph status to fail a path with, for every call to it. */
let failures: Map<string, number>;
let calls: Array<{ path: string; select: string; expand: boolean; immutable: boolean; verb: string }>;
/** What each list item read asked Graph to expand. */
let listItemExpands: string[];

function graphError(status: number): GraphError {
  return new GraphError(status, `status ${status}`);
}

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

function respond(path: string, select: string, expand: boolean, immutable = false): unknown {
  const fail = failures.get(path);
  if (fail) throw graphError(fail);
  let m = /^\/me\/mailFolders\/([^/]+)$/.exec(path);
  if (m) {
    const f = folders.get(m[1]);
    if (!f) throw graphError(404);
    return { ...f };
  }
  m = /^\/me\/messages\/([^/]+)$/.exec(path);
  if (m) {
    const found = findMessage(m[1], immutable);
    if (!found) throw graphError(404);
    const msg = found.msg;
    const out: Record<string, unknown> = { id: found.id, parentFolderId: msg.parentFolderId };
    if (select.includes('body')) Object.assign(out, { subject: msg.subject, receivedDateTime: msg.receivedDateTime, body: msg.body });
    if (expand) {
      const props: Array<{ id: string; value: string }> = [];
      if (msg.label) props.push({ id: MSIP_LABELS_PROPERTY_ID, value: msipLabelsHeader(msg.label) });
      if (msg.messageClass) props.push({ id: MESSAGE_CLASS_PROPERTY_ID, value: msg.messageClass });
      out.singleValueExtendedProperties = props;
    }
    return out;
  }
  m = /^\/sites\/([^/]+)\/drives\/([^/]+)$/.exec(path);
  if (m) {
    if (!drives.has(m[2])) throw graphError(404);
    return { id: m[2] };
  }
  m = /^\/sites\/[^/]+\/drives\/([^/]+)\/items\/([^/]+)\/listItem$/.exec(path);
  if (m) {
    const f = files.get(m[2]);
    if (!f) throw graphError(404);
    return { id: `li-${m[2]}`, fields: { ...(f.fields ?? {}) } };
  }
  m = /^\/sites\/[^/]+\/drives\/([^/]+)\/items\/([^/]+)$/.exec(path);
  if (m) {
    const f = files.get(m[2]);
    if (!f) throw graphError(404);
    return {
      id: m[2], name: f.name, size: Buffer.byteLength(f.content), file: { mimeType: f.mimeType },
      parentReference: { driveId: f.driveId, path: `/drives/${f.driveId}/root:${f.path}` },
      lastModifiedDateTime: f.modified ?? '2026-11-02T10:00:00Z',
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
    const state = { select: '', expand: false, immutable: false };
    const chain = {
      header(name: string, value: string) {
        if (name === 'Prefer' && value.includes('IdType="ImmutableId"')) state.immutable = true;
        return chain;
      },
      select(s: string) {
        state.select = s;
        return chain;
      },
      expand(e?: string) {
        state.expand = true;
        if (path.endsWith('/listItem')) listItemExpands.push(e ?? '');
        return chain;
      },
      async get() {
        calls.push({ path, ...state, verb: 'get' });
        return respond(path, state.select, state.expand, state.immutable);
      },
      async post() {
        calls.push({ path, ...state, verb: 'post' });
        const f = fileOf(path);
        return { labels: f.label ? [{ sensitivityLabelId: f.label }] : [] };
      },
      async getStream() {
        calls.push({ path, ...state, verb: 'stream' });
        return Readable.from([Buffer.from(fileOf(path).content)]);
      },
    };
    return chain;
  },
};

const ctx: IndexBatchContext = {
  graph: graph as unknown as IndexBatchContext['graph'],
  tenantId: 'tenant-a',
  owner: { userId: 'owner-1', email: 'owner@fabrikam.com' },
};
const INBOX: IndexSource = { kind: 'mail_folder', folderId: 'inbox-id' };
const DRIVE: IndexSource = { kind: 'drive', siteId: 'site-1', driveId: 'drive-1' };

const REPLY = {
  contentType: 'html',
  content: '<div>We accept the revised terms.</div><div id="Signature"><div>Pat, Director</div></div>'
    + '<div id="appendonsend"></div><div id="divRplyFwdMsg">From: someone</div><div>Old proposal text.</div>',
};

const bodyReads = () => calls.filter((c) => c.select.includes('body') || c.verb === 'stream');

beforeEach(() => {
  process.env.INDEX_SYNC_ENABLED = 'true';
  delete process.env.DEFAULT_MAIL_DENY_FOLDERS;
  delete process.env.DEFAULT_SHAREPOINT_DENY_PATHS;
  memoryTables.clear();
  memoryTables.beforeList = null;
  folders = new Map([['inbox-id', { id: 'inbox-id', displayName: 'Inbox' }], ['hr-id', { id: 'hr-id', displayName: 'HR' }]]);
  messages = new Map([
    ['m1', { parentFolderId: 'inbox-id', subject: 'Terms', receivedDateTime: '2026-11-01T09:00:00Z', body: REPLY }],
    ['m2', { parentFolderId: 'inbox-id', subject: 'Plain', receivedDateTime: '2026-11-01T10:00:00Z', body: { contentType: 'text', content: 'Lunch at noon?\n\nSent from my iPhone' } }],
    ['elsewhere', { parentFolderId: 'hr-id', subject: 'x', receivedDateTime: '2026-11-01T10:00:00Z', body: { contentType: 'text', content: 'secret' } }],
  ]);
  drives = new Set(['drive-1', 'drive-2']);
  files = new Map([
    ['f1', { driveId: 'drive-1', name: 'notes.txt', path: '/Projects', mimeType: 'text/plain', content: 'Plan for the launch.\n\nSecond part.' }],
    ['f2', { driveId: 'drive-1', name: 'pay.txt', path: '/Finance', mimeType: 'text/plain', content: 'salaries' }],
    ['other-drive', { driveId: 'drive-2', name: 'a.txt', path: '/Projects', mimeType: 'text/plain', content: 'x' }],
  ]);
  failures = new Map();
  calls = [];
  listItemExpands = [];
  delete process.env.INDEX_SYNC_TAG_COLUMNS;
  mockLoadLabels.mockReset().mockResolvedValue(new Set());
  mockEnabled.mockReset().mockResolvedValue(['mail', 'sharepoint']);
  mockAllowedSites.mockReset().mockResolvedValue([{ id: 'site-1', name: 'Projects' }]);
  mockUserOverrides.mockReset().mockResolvedValue([]);
  mockMailConfig.mockReset().mockResolvedValue({ disable_mail_indexing: false });
  mockLogAccess.mockReset();
  jest.spyOn(console, 'error').mockImplementation(() => undefined);
  jest.spyOn(console, 'warn').mockImplementation(() => undefined);
});

afterEach(() => {
  jest.restoreAllMocks();
  delete process.env.INDEX_SYNC_ENABLED;
});

describe('off by default', () => {
  it.each([undefined, '', 'false', '1'])('refuses both calls when INDEX_SYNC_ENABLED is %p, before any read', async (value) => {
    if (value === undefined) delete process.env.INDEX_SYNC_ENABLED;
    else process.env.INDEX_SYNC_ENABLED = value;
    await expect(batchRead(ctx, INBOX, ['m1'])).rejects.toBeInstanceOf(IndexSyncDisabledError);
    await expect(batchCheck(ctx, INBOX, ['m1'])).rejects.toBeInstanceOf(IndexSyncDisabledError);
    expect(calls).toEqual([]);
    expect(mockEnabled).not.toHaveBeenCalled();
  });
});

describe('batch read', () => {
  it('cuts the same item the same way twice', async () => {
    const first = await batchRead(ctx, INBOX, ['m1', 'm2']);
    const second = await batchRead(ctx, INBOX, ['m1', 'm2']);
    expect(second).toEqual(first);
    expect(first).toEqual([
      expect.objectContaining({ itemId: 'm1', outcome: 'changed', itemDate: '2026-11-01T09:00:00Z', names: { subject: 'Terms' }, chunks: [{ number: 0, text: 'We accept the revised terms.' }] }),
      expect.objectContaining({ itemId: 'm2', outcome: 'changed', chunks: [{ number: 0, text: 'Lunch at noon?' }] }),
    ]);
    const versions = first.map((o) => (o.outcome === 'changed' ? o.contentVersion : ''));
    expect(versions[0]).not.toBe(versions[1]);
  });

  it('reads a site file as chunks, with its name and path for tag matching', async () => {
    const [out] = await batchRead(ctx, DRIVE, ['f1']);
    expect(out).toEqual(expect.objectContaining({
      itemId: 'f1', outcome: 'changed', itemDate: '2026-11-02T10:00:00Z',
      names: { title: 'notes.txt', path: '/Projects/notes.txt' },
      chunks: [{ number: 0, text: 'Plan for the launch.\n\nSecond part.' }],
    }));
    expect(await batchRead(ctx, DRIVE, ['f1'])).toEqual([out]);
  });

  it('answers in the order given, one outcome per id', async () => {
    const out = await batchRead(ctx, INBOX, ['m2', 'gone', 'm1']);
    expect(out.map((o) => [o.itemId, o.outcome])).toEqual([['m2', 'changed'], ['gone', 'removed'], ['m1', 'changed']]);
  });
});

describe('batch check', () => {
  it('returns an id and an outcome, nothing else, and reads no body', async () => {
    const out = await batchCheck(ctx, INBOX, ['m1', 'elsewhere', 'gone']);
    expect(out).toEqual([
      { itemId: 'm1', outcome: 'allowed' },
      { itemId: 'elsewhere', outcome: 'removed' },
      { itemId: 'gone', outcome: 'removed' },
    ]);
    expect(bodyReads()).toEqual([]);
    expect(await batchCheck(ctx, DRIVE, ['f1', 'other-drive'])).toEqual([
      { itemId: 'f1', outcome: 'allowed' },
      { itemId: 'other-drive', outcome: 'removed' },
    ]);
    expect(bodyReads()).toEqual([]);
  });
});

describe('immutable message ids', () => {
  // The change feed reports immutable ids, so those are what the sync loop hands back here.
  const moveTo = (id: string, folderId: string, newDefaultId: string) => {
    const msg = messages.get(id)!;
    messages.delete(id);
    messages.set(newDefaultId, { ...msg, parentFolderId: folderId });
  };

  beforeEach(() => {
    messages.get('m1')!.immutableId = 'imm-m1';
    messages.get('m2')!.immutableId = 'imm-m2';
  });

  it('reads and checks a message by its immutable id, asking Graph for immutable ids on every message read', async () => {
    const [read] = await batchRead(ctx, INBOX, ['imm-m1']);
    expect(read).toEqual(expect.objectContaining({ itemId: 'imm-m1', outcome: 'changed', chunks: [{ number: 0, text: 'We accept the revised terms.' }] }));
    expect(await batchCheck(ctx, INBOX, ['imm-m1'])).toEqual([{ itemId: 'imm-m1', outcome: 'allowed' }]);
    const messageReads = calls.filter((c) => c.path.startsWith('/me/messages/'));
    expect(messageReads.length).toBeGreaterThan(0);
    expect(messageReads.every((c) => c.immutable)).toBe(true);
  });

  it('still takes a default id', async () => {
    expect((await batchRead(ctx, INBOX, ['m2'])).map((o) => [o.itemId, o.outcome])).toEqual([['m2', 'changed']]);
  });

  it('finds a message moved into the folder by the immutable id it had before the move', async () => {
    moveTo('m1', 'hr-id', 'm1-in-hr');
    moveTo('m1-in-hr', 'inbox-id', 'm1-back');
    expect((await batchRead(ctx, INBOX, ['imm-m1'])).map((o) => [o.itemId, o.outcome])).toEqual([['imm-m1', 'changed']]);
  });

  it('removes a message that moved out of the folder, and reads no body from where it went', async () => {
    moveTo('m1', 'hr-id', 'm1-in-hr');
    expect(await batchRead(ctx, INBOX, ['imm-m1'])).toEqual([{ itemId: 'imm-m1', outcome: 'removed' }]);
    expect(await batchCheck(ctx, INBOX, ['imm-m1'])).toEqual([{ itemId: 'imm-m1', outcome: 'removed' }]);
    expect(bodyReads()).toEqual([]);
  });

  it('judges a moved message by the folder it is in now: a denied folder removes it, with no message read', async () => {
    process.env.DEFAULT_MAIL_DENY_FOLDERS = 'HR';
    moveTo('m1', 'hr-id', 'm1-in-hr');
    expect(await batchRead(ctx, { kind: 'mail_folder', folderId: 'hr-id' }, ['imm-m1'])).toEqual([{ itemId: 'imm-m1', outcome: 'removed' }]);
    expect(calls.filter((c) => c.path.startsWith('/me/messages'))).toEqual([]);
  });

  it('applies the label check to a message read by its immutable id', async () => {
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    messages.get('m1')!.label = BLOCKED;
    moveTo('m1', 'inbox-id', 'm1-again');
    expect(await batchRead(ctx, INBOX, ['imm-m1'])).toEqual([{ itemId: 'imm-m1', outcome: 'removed' }]);
    expect(bodyReads()).toEqual([]);
  });
});

describe('controls apply first', () => {
  it.each(['read', 'check'] as const)('%s: a denied mail folder is removed, item by item, with no message read', async (mode) => {
    process.env.DEFAULT_MAIL_DENY_FOLDERS = 'HR';
    const fn = mode === 'read' ? batchRead : batchCheck;
    expect(await fn(ctx, { kind: 'mail_folder', folderId: 'hr-id' }, ['elsewhere', 'x'])).toEqual([
      { itemId: 'elsewhere', outcome: 'removed' },
      { itemId: 'x', outcome: 'removed' },
    ]);
    expect(calls.filter((c) => c.path.startsWith('/me/messages'))).toEqual([]);
  });

  it.each([
    ['a site off the allow-list', () => mockAllowedSites.mockResolvedValue([{ id: 'site-9', name: 'Other' }])],
    ['an empty allow-list', () => mockAllowedSites.mockResolvedValue([])],
    ['sharepoint switched off for the tenant', () => mockEnabled.mockResolvedValue(['mail'])],
    ['sharepoint switched off for the owner', () => mockUserOverrides.mockResolvedValue(['sharepoint'])],
  ])('%s removes every file, with nothing read', async (_name, arrange) => {
    arrange();
    for (const fn of [batchRead, batchCheck]) {
      expect(await fn(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
    }
    expect(calls).toEqual([]);
  });

  it.each([
    ['mail switched off for the tenant', () => mockEnabled.mockResolvedValue(['sharepoint'])],
    ['mail switched off for the owner', () => mockMailConfig.mockResolvedValue({ disable_mail_indexing: true })],
  ])('%s removes every message, with nothing read', async (_name, arrange) => {
    arrange();
    expect(await batchRead(ctx, INBOX, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'removed' }]);
    expect(calls).toEqual([]);
  });

  it('removes a file under a denied path without downloading it', async () => {
    process.env.DEFAULT_SHAREPOINT_DENY_PATHS = '/Finance';
    expect(await batchRead(ctx, DRIVE, ['f1', 'f2'])).toEqual([
      expect.objectContaining({ itemId: 'f1', outcome: 'changed' }),
      { itemId: 'f2', outcome: 'removed' },
    ]);
    expect(calls.filter((c) => c.verb === 'stream').map((c) => c.path)).toEqual(['/sites/site-1/drives/drive-1/items/f1/content']);
  });

  it('removes a message with a blocked label without reading its body, and audits it', async () => {
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    messages.get('m1')!.label = BLOCKED;
    messages.get('m2')!.label = OTHER_LABEL;
    expect((await batchRead(ctx, INBOX, ['m1', 'm2'])).map((o) => [o.itemId, o.outcome])).toEqual([['m1', 'removed'], ['m2', 'changed']]);
    expect(bodyReads().map((c) => c.path)).toEqual(['/me/messages/m2']);
    expect(await batchCheck(ctx, INBOX, ['m1', 'm2'])).toEqual([{ itemId: 'm1', outcome: 'removed' }, { itemId: 'm2', outcome: 'allowed' }]);
    const audit = mockLogAccess.mock.calls.map((c) => c[0] as Record<string, unknown>);
    expect(audit[0]).toEqual(expect.objectContaining({ operation: 'index.batch_read', resource: '/me/messages/m1', result: 'denied', source: 'sync' }));
    expect(JSON.stringify(audit)).not.toContain('revised terms');
  });

  it('removes a file with a blocked label, by check and by read', async () => {
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    files.get('f1')!.label = BLOCKED;
    expect(await batchCheck(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
    expect(await batchRead(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
    expect(calls.filter((c) => c.verb === 'stream')).toEqual([]);
  });
});

describe('no verdict is try_again, never allowed and never removed', () => {
  it('a label that cannot be read', async () => {
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    messages.get('m1')!.messageClass = 'IPM.Note.SMIME';
    for (const fn of [batchRead, batchCheck]) {
      expect(await fn(ctx, INBOX, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'try_again', reason: 'label_unreadable' }]);
    }
    expect(bodyReads()).toEqual([]);
  });

  it('a label policy that cannot be read', async () => {
    mockLoadLabels.mockRejectedValue(new Error('storage down'));
    expect(await batchCheck(ctx, INBOX, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'try_again', reason: 'label_unreadable' }]);
    expect(await batchRead(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'try_again', reason: 'label_unreadable' }]);
    expect(bodyReads()).toEqual([]);
  });

  it('a deny-list store that cannot be read', async () => {
    memoryTables.beforeList = () => {
      throw new Error('storage down');
    };
    expect(await batchCheck(ctx, INBOX, ['m1', 'm2'])).toEqual([
      { itemId: 'm1', outcome: 'try_again', reason: 'policy_unavailable' },
      { itemId: 'm2', outcome: 'try_again', reason: 'policy_unavailable' },
    ]);
    expect(await batchRead(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'try_again', reason: 'policy_unavailable' }]);
    expect(bodyReads()).toEqual([]);
  });

  it('service settings that cannot be read', async () => {
    mockEnabled.mockRejectedValue(new Error('storage down'));
    expect(await batchCheck(ctx, DRIVE, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'try_again', reason: 'policy_unavailable' }]);
    mockEnabled.mockResolvedValue(['mail']);
    mockMailConfig.mockRejectedValue(new Error('storage down'));
    expect(await batchCheck(ctx, INBOX, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'try_again', reason: 'policy_unavailable' }]);
  });

  it('Graph throttling, and the rest of the batch waits without a call', async () => {
    failures.set('/me/messages/m1', 429);
    const out = await batchRead(ctx, INBOX, ['m1', 'm2', 'gone', 'x', 'y']);
    expect(out[0]).toEqual({ itemId: 'm1', outcome: 'try_again', reason: 'throttled' });
    // The second worker may have started m2 before m1's 429 came back; nothing after that starts.
    const started = new Set(calls.filter((c) => c.path.startsWith('/me/messages/')).map((c) => c.path));
    expect(started.has('/me/messages/x')).toBe(false);
    expect(started.has('/me/messages/y')).toBe(false);
    expect(out.slice(2).every((o) => o.outcome === 'try_again')).toBe(true);
  });

  it('any other Graph failure', async () => {
    failures.set('/me/messages/m1', 500);
    expect(await batchCheck(ctx, INBOX, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'try_again', reason: 'graph_error' }]);
  });
});

describe('the source', () => {
  it('removes everything when the folder or drive is gone', async () => {
    expect(await batchCheck(ctx, { kind: 'mail_folder', folderId: 'deleted' }, ['m1'])).toEqual([{ itemId: 'm1', outcome: 'removed' }]);
    expect(await batchCheck(ctx, { kind: 'drive', siteId: 'site-1', driveId: 'nope' }, ['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
  });

  it('removes an id that cannot name an item', async () => {
    expect(await batchCheck(ctx, INBOX, ['../me'])).toEqual([{ itemId: '../me', outcome: 'removed' }]);
  });

  it('refuses more than the batch limit, and a malformed source', async () => {
    const ids = Array.from({ length: INDEX_BATCH_MAX_ITEMS + 1 }, (_v, i) => `m${i}`);
    await expect(batchRead(ctx, INBOX, ids)).rejects.toThrow(/At most 20/);
    await expect(batchCheck(ctx, { kind: 'mail_folder', folderId: 'a/b' }, ['m1'])).rejects.toThrow(/folderId/);
    expect(calls).toEqual([]);
  });
});

describe('output is bounded', () => {
  /** Plain text of about `chars` characters, in paragraphs, so it cuts into many chunks. */
  const prose = (chars: number): string => Array.from({ length: Math.ceil(chars / 1000) }, (_v, i) => `Paragraph ${i}. ${'word '.repeat(196)}`).join('\n\n');
  const held = (out: ReadOutcome[]): number => out.reduce((n, o) => n + (o.outcome === 'changed' ? o.chunks.reduce((m, c) => m + c.text.length, 0) : 0), 0);

  it('a message whose raw body is over the input limit is too large, and is never cut', async () => {
    messages.set('huge', { parentFolderId: 'inbox-id', subject: 'Big', receivedDateTime: '2026-11-01T09:00:00Z', body: { contentType: 'html', content: `<div>${'a'.repeat(INDEX_ITEM_MAX_INPUT_CHARS)}</div>` } });
    const [out] = await batchRead(ctx, INBOX, ['huge']);
    expect(out).toEqual(expect.objectContaining({ itemId: 'huge', outcome: 'changed', chunks: [], tooLarge: true, names: { subject: 'Big' } }));
    expect(await batchRead(ctx, INBOX, ['huge'])).toEqual([out]);
  });

  it('a message whose clean text is over the item limit is too large', async () => {
    messages.set('long', { parentFolderId: 'inbox-id', subject: 'Long', receivedDateTime: '2026-11-01T09:00:00Z', body: { contentType: 'text', content: prose(INDEX_ITEM_MAX_CHARS + 50_000) } });
    const [out] = await batchRead(ctx, INBOX, ['long']);
    expect(out).toEqual(expect.objectContaining({ outcome: 'changed', chunks: [], tooLarge: true }));
  });

  it('a message under the limits is read whole, with no tooLarge', async () => {
    messages.set('fits', { parentFolderId: 'inbox-id', subject: 'Fits', receivedDateTime: '2026-11-01T09:00:00Z', body: { contentType: 'text', content: prose(INDEX_ITEM_MAX_CHARS - 10_000) } });
    const [out] = await batchRead(ctx, INBOX, ['fits']);
    expect(out.outcome).toBe('changed');
    expect(out).not.toHaveProperty('tooLarge');
    expect(held([out])).toBeGreaterThan(INDEX_ITEM_MAX_CHARS - 20_000);
  });

  it('a text file over the input limit is too large, and is not downloaded', async () => {
    files.set('big', { driveId: 'drive-1', name: 'dump.txt', path: '/Projects', mimeType: 'text/plain', content: 'b'.repeat(INDEX_ITEM_MAX_INPUT_CHARS + 1) });
    const [out] = await batchRead(ctx, DRIVE, ['big']);
    expect(out).toEqual(expect.objectContaining({ itemId: 'big', outcome: 'changed', chunks: [], tooLarge: true, names: { title: 'dump.txt', path: '/Projects/dump.txt' } }));
    expect(bodyReads()).toEqual([]);
  });

  it('a text file whose chunks are over the item limit is too large', async () => {
    files.set('long', { driveId: 'drive-1', name: 'long.txt', path: '/Projects', mimeType: 'text/plain', content: prose(INDEX_ITEM_MAX_CHARS + 50_000) });
    const [out] = await batchRead(ctx, DRIVE, ['long']);
    expect(out).toEqual(expect.objectContaining({ outcome: 'changed', chunks: [], tooLarge: true }));
  });

  it('a batch holds no more than its budget; the rest wait without a body read', async () => {
    const each = INDEX_ITEM_MAX_CHARS - 10_000;
    const ids = Array.from({ length: INDEX_BATCH_MAX_ITEMS }, (_v, i) => `big${i}`);
    for (const id of ids) messages.set(id, { parentFolderId: 'inbox-id', subject: id, receivedDateTime: '2026-11-01T09:00:00Z', body: { contentType: 'text', content: prose(each) } });
    const out = await batchRead(ctx, INBOX, ids);
    expect(held(out)).toBeLessThanOrEqual(INDEX_BATCH_MAX_CHARS);
    const read = out.filter((o) => o.outcome === 'changed');
    const waiting = out.filter((o) => o.outcome === 'try_again');
    expect(read.length).toBeGreaterThan(0);
    expect(read.length + waiting.length).toBe(ids.length);
    expect(waiting.length).toBeGreaterThan(0);
    expect(waiting.every((o) => o.outcome === 'try_again' && o.reason === 'batch_full')).toBe(true);
    // At most one item per worker is read after the budget fills.
    expect(bodyReads().length).toBeLessThanOrEqual(read.length + 2);
  });

  it('a check is not held to the budget', async () => {
    const ids = Array.from({ length: INDEX_BATCH_MAX_ITEMS }, (_v, i) => `big${i}`);
    for (const id of ids) messages.set(id, { parentFolderId: 'inbox-id', subject: id, receivedDateTime: '2026-11-01T09:00:00Z', body: { contentType: 'text', content: prose(INDEX_ITEM_MAX_CHARS) } });
    expect((await batchCheck(ctx, INBOX, ids)).every((o) => o.outcome === 'allowed')).toBe(true);
  });
});

describe('an empty label answer from Graph', () => {
  const streams = () => calls.filter((c) => c.verb === 'stream').map((c) => c.path);
  const tokenOf = (o: ReadOutcome): string | undefined => (o.outcome === 'changed' ? o.labelCheck : undefined);

  beforeEach(() => {
    process.env.MCP_SESSION_HMAC_KEY = 'cd'.repeat(32);
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    // A diagram: label-capable, no text the server takes, so a read judges it by its label alone.
    files.set('v1', { driveId: 'drive-1', name: 'deal.vsdx', path: '/Projects', mimeType: 'application/vnd.ms-visio.drawing', content: unlabelledDocx() });
  });
  afterEach(() => {
    delete process.env.MCP_SESSION_HMAC_KEY;
  });

  it('removes a file whose own bytes carry a blocked label, by check and by read', async () => {
    files.get('v1')!.content = labelledDocx(BLOCKED);
    expect(await batchCheck(ctx, DRIVE, ['v1'])).toEqual([{ itemId: 'v1', outcome: 'removed' }]);
    expect(await batchRead(ctx, DRIVE, ['v1'])).toEqual([{ itemId: 'v1', outcome: 'removed' }]);
    // A text file read in full carries a token; with its label blocked inside it, it is removed.
    files.set('t1', { driveId: 'drive-1', name: 'notes.txt', path: '/Projects', mimeType: 'text/plain', content: labelledDocx(BLOCKED) });
    expect(await batchRead(ctx, DRIVE, ['t1'])).toEqual([{ itemId: 't1', outcome: 'removed' }]);
    expect(streams()).toEqual([
      '/sites/site-1/drives/drive-1/items/v1/content',
      '/sites/site-1/drives/drive-1/items/v1/content',
      '/sites/site-1/drives/drive-1/items/t1/content',
    ]);
    expect(mockLogAccess.mock.calls.map((c) => (c[0] as { reason: string }).reason)).toEqual([
      `sensitivity label ${BLOCKED} blocked`, `sensitivity label ${BLOCKED} blocked`, `sensitivity label ${BLOCKED} blocked`,
    ]);
  });

  it('confirms a file on an empty answer only while the file and the policy are those a read judged', async () => {
    const [read] = await batchRead(ctx, DRIVE, ['v1']);
    const token = tokenOf(read);
    expect(token).toMatch(/^[0-9a-f]{64}$/);
    // A text file read in full is judged by its bytes too, and carries its own token.
    const [text] = await batchRead(ctx, DRIVE, ['f1']);
    expect(tokenOf(text)).toMatch(/^[0-9a-f]{64}$/);
    expect(tokenOf(text)).not.toBe(token);
    calls = [];

    // Unchanged: Graph's empty answer stands, and nothing is downloaded.
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', token!]]))).toEqual([{ itemId: 'v1', outcome: 'allowed' }]);
    expect(streams()).toEqual([]);

    // No token, or one that isn't this file's: the bytes are judged again.
    expect(await batchCheck(ctx, DRIVE, ['v1'])).toEqual([{ itemId: 'v1', outcome: 'allowed' }]);
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', tokenOf(text)!]]))).toEqual([{ itemId: 'v1', outcome: 'allowed' }]);
    expect(streams()).toHaveLength(2);
    calls = [];

    // The file changed since the read and now carries the label inside it, which Graph hasn't registered.
    files.get('v1')!.content = labelledDocx(BLOCKED);
    files.get('v1')!.modified = '2026-12-17T09:00:00Z';
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', token!]]))).toEqual([{ itemId: 'v1', outcome: 'removed' }]);
    expect(streams()).toEqual(['/sites/site-1/drives/drive-1/items/v1/content']);
    calls = [];

    // The blocked-label list changed since the read: the bytes are judged under the new list.
    files.get('v1')!.content = labelledDocx(OTHER_LABEL);
    delete files.get('v1')!.modified;
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED, OTHER_LABEL]));
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', token!]]))).toEqual([{ itemId: 'v1', outcome: 'removed' }]);
    expect(streams()).toEqual(['/sites/site-1/drives/drive-1/items/v1/content']);
  });

  it('gives no token for a file whose bytes were not judged', async () => {
    // Graph reports an allowed label: the read takes its word, so it can't vouch for the bytes later.
    files.get('v1')!.label = OTHER_LABEL;
    const [read] = await batchRead(ctx, DRIVE, ['v1']);
    expect(read).toEqual(expect.objectContaining({ itemId: 'v1', outcome: 'changed' }));
    expect(tokenOf(read)).toBeUndefined();
    expect(streams()).toEqual([]);
  });

  it('a file too large to check is try_again, never allowed', async () => {
    process.env.MAX_READ_FILE_BYTES = '64';
    try {
      files.get('v1')!.content = Buffer.concat([unlabelledDocx(), Buffer.alloc(64)]);
      expect(await batchCheck(ctx, DRIVE, ['v1'])).toEqual([{ itemId: 'v1', outcome: 'try_again', reason: 'label_unreadable' }]);
    } finally {
      delete process.env.MAX_READ_FILE_BYTES;
    }
  });

  it('makes no extra call when no label is blocked', async () => {
    mockLoadLabels.mockResolvedValue(new Set());
    files.get('v1')!.content = labelledDocx(BLOCKED);
    const [read] = await batchRead(ctx, DRIVE, ['v1']);
    expect(tokenOf(read)).toMatch(/^[0-9a-f]{64}$/);
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', tokenOf(read)!]]))).toEqual([{ itemId: 'v1', outcome: 'allowed' }]);
    expect(await batchCheck(ctx, DRIVE, ['v1'])).toEqual([{ itemId: 'v1', outcome: 'allowed' }]);
    expect(calls.filter((c) => c.verb !== 'get')).toEqual([]);
    // Blocking a label afterwards invalidates the token: the bytes are judged.
    mockLoadLabels.mockResolvedValue(new Set([BLOCKED]));
    expect(await batchCheck(ctx, DRIVE, ['v1'], new Map([['v1', tokenOf(read)!]]))).toEqual([{ itemId: 'v1', outcome: 'removed' }]);
  });
});

describe('the library columns named for tags', () => {
  const read = async (ids: string[]) => batchRead(ctx, DRIVE, ids);
  const columnsOf = (outcomes: ReadOutcome[], id: string) => {
    const o = outcomes.find((x) => x.itemId === id);
    return o?.outcome === 'changed' ? o.columns : 'not changed';
  };

  beforeEach(() => {
    files.get('f1')!.fields = { Client: '  Contoso   migration ', Deal: ['Northwind', { Label: 'Larkspur' }], Notes: 'not named' };
    files.get('f2')!.fields = { Client: '', Deal: [] };
  });

  it('reads none when no column is named', async () => {
    const out = await read(['f1']);
    expect(columnsOf(out, 'f1')).toBeUndefined();
    expect(calls.filter((c) => c.path.endsWith('/listItem'))).toEqual([]);
  });

  it('sends the text of the named columns as read, in the order named, and none where the file holds none', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client, Deal';
    const out = await read(['f1', 'f2']);
    expect(columnsOf(out, 'f1')).toEqual(['  Contoso   migration ', 'Northwind', 'Larkspur']);
    expect(columnsOf(out, 'f2')).toBeUndefined();
    expect(listItemExpands).toEqual(['fields($select=Client,Deal)', 'fields($select=Client,Deal)']);
  });

  it('reads no column for mail, a check, or a file sent without text', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client';
    files.set('bin', { driveId: 'drive-1', name: 'photo.bin', path: '/Projects', mimeType: 'application/octet-stream', content: 'x', fields: { Client: 'Contoso' } });
    await batchRead(ctx, INBOX, ['m1']);
    await batchCheck(ctx, DRIVE, ['f1']);
    expect(columnsOf(await read(['bin']), 'bin')).toBeUndefined();
    expect(calls.filter((c) => c.path.endsWith('/listItem'))).toEqual([]);
  });

  it('reads no column for a file policy refuses', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client';
    process.env.DEFAULT_SHAREPOINT_DENY_PATHS = '/Projects';
    expect(await read(['f1'])).toEqual([{ itemId: 'f1', outcome: 'removed' }]);
    expect(calls.filter((c) => c.path.endsWith('/listItem'))).toEqual([]);
  });

  it('holds a file back when Graph throttles the column read, and sends it without columns when Graph refuses it', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client';
    failures.set('/sites/site-1/drives/drive-1/items/f1/listItem', 429);
    expect(await read(['f1'])).toEqual([{ itemId: 'f1', outcome: 'try_again', reason: 'throttled' }]);
    failures.set('/sites/site-1/drives/drive-1/items/f1/listItem', 400);
    const out = await read(['f1']);
    expect(out[0]).toMatchObject({ itemId: 'f1', outcome: 'changed' });
    expect(columnsOf(out, 'f1')).toBeUndefined();
  });

  it('leaves out a value too long to be a name, and sends at most 20', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client,Deal';
    files.get('f1')!.fields = { Client: 'x'.repeat(1025), Deal: Array.from({ length: 30 }, (_, i) => `Deal ${i}`) };
    const columns = columnsOf(await read(['f1']), 'f1');
    expect(columns).toHaveLength(20);
    expect(columns).toEqual(Array.from({ length: 20 }, (_, i) => `Deal ${i}`));
  });

  it('refuses a setting that names something other than a column, or too many', () => {
    expect(indexTagColumns({})).toEqual([]);
    expect(indexTagColumns({ INDEX_SYNC_TAG_COLUMNS: ' Client ,Deal,Client,' })).toEqual(['Client', 'Deal']);
    for (const bad of ['Client)', 'Deal;$expand=*', '1Client', 'a b', 'fields($select=x)']) {
      expect(() => indexTagColumns({ INDEX_SYNC_TAG_COLUMNS: bad })).toThrow(TagColumnsError);
    }
    expect(() => indexTagColumns({ INDEX_SYNC_TAG_COLUMNS: Array.from({ length: 21 }, (_, i) => `C${i}`).join(',') })).toThrow(TagColumnsError);
  });

  it('reads nothing of a file while the setting is bad', async () => {
    process.env.INDEX_SYNC_TAG_COLUMNS = 'Client)';
    expect(await read(['f1'])).toEqual([{ itemId: 'f1', outcome: 'try_again', reason: 'policy_unavailable' }]);
    expect(bodyReads()).toEqual([]);
  });
});
