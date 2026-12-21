/**
 * The sync loop's parts that touch storage, Graph and the index's answers
 * (services/indexSync, changeFeed/mailSources.ts, indexGrants).
 *
 *  - The firm-wide switch: no row is running, `stopped` and anything
 *    unreadable stop the loop. It is in a table of its own that the sync copy
 *    can only read, so the workload it stops can't delete or rewrite it.
 *  - The full-resync cap: once an hour, three in 24 hours, then held until an
 *    operator deletes the row. A storage failure never starts an uncounted walk.
 *  - The folder list: every whole-source rule applied, nothing read inside an
 *    excluded or denied folder, the limit, and a rule that can't be read
 *    refusing the whole list.
 *  - The grant's Graph client lets the folder list through and nothing more.
 *  - Ended grants, as `due` is told of them.
 *  - Every answer from the index is checked before anything acts on it.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);
jest.mock('../services/telemetry.js', () => ({}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';
process.env.AZURE_TENANT_ID = 'tenant-a';

import { memoryTables } from './fixtures/memoryTables';
import { ChangeFeedRefused } from '../services/changeFeed/config.js';
import { listMailSources } from '../services/changeFeed/mailSources.js';
import { recentMail } from '../services/changeFeed/recentMail.js';
import { addGlobalDenyEntry } from '../services/denyList.js';
import { setMailConfig } from '../services/userMailConfig.js';
import { endedGrantOwners } from '../services/indexGrants/grantStore.js';
import { restrictToOwnMail } from '../services/indexGrants/grantUse.js';
import { writeStop } from '../services/indexGrants/stopRecord.js';
import { claimFullWalk, readSwitch, resetControlForTests, RESYNC_CAP_TABLE, RESYNC_HELD_MARKER, SWITCH_TABLE, writeSwitch } from '../services/indexSync/control.js';
import { getTableClient } from '../services/storageClient.js';
import { SYNC_READ_TABLES, SYNC_READ_WRITE_TABLES, SyncTableReadOnly } from '../services/syncTables.js';
import { isTryLater, parseWork, RETRY_AFTER_MAX_MS, retryAfterMs, WriterClient } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION, majorOf } from '../services/meaningBackend.js';

const TENANT = 'tenant-a';
const OWNER = '11111111-1111-1111-1111-111111111111';
const HOUR = 60 * 60 * 1000;
const T0 = Date.parse('2026-12-21T09:00:00Z');

beforeEach(() => {
  memoryTables.clear();
  memoryTables.beforeGet = null;
  memoryTables.beforeList = null;
  memoryTables.beforeWrite = null;
  resetControlForTests();
  delete process.env.MCP_RUN_MODE;
});

describe('the firm-wide switch', () => {
  it('runs with no row, stops when set, runs again when set back', async () => {
    expect(await readSwitch()).toBe('running');
    await writeSwitch('stopped', 'operator@contoso.com');
    expect(await readSwitch()).toBe('stopped');
    await writeSwitch('running', 'operator@contoso.com');
    expect(await readSwitch()).toBe('running');
  });

  it('is stopped when the row can\'t be read or says anything else', async () => {
    await writeSwitch('running', 'op');
    memoryTables.beforeGet = (t) => {
      if (t === SWITCH_TABLE) throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    expect(await readSwitch()).toBe('stopped');
    memoryTables.beforeGet = null;
    for (const row of memoryTables.table(SWITCH_TABLE).values()) row.state = 'paused';
    expect(await readSwitch()).toBe('stopped');
  });

  it('is stopped when its table is missing, as in a sync copy whose template predates it', async () => {
    process.env.MCP_RUN_MODE = 'sync';
    expect(await readSwitch()).toBe('stopped');
    memoryTables.createTables([SWITCH_TABLE]);
    expect(await readSwitch()).toBe('running');
  });

  it('is read-only to the sync copy, which can\'t delete or overwrite its own stop', async () => {
    // Its own table, on the read list: the storage identity gets Reader on it, not Contributor.
    expect(SWITCH_TABLE).not.toBe(RESYNC_CAP_TABLE);
    expect(SYNC_READ_TABLES as readonly string[]).toContain(SWITCH_TABLE);
    expect(SYNC_READ_WRITE_TABLES as readonly string[]).not.toContain(SWITCH_TABLE);

    await writeSwitch('stopped', 'operator@contoso.com');
    process.env.MCP_RUN_MODE = 'sync';
    await expect(writeSwitch('running', 'sync')).rejects.toThrow(/may not set its own switch/);
    const client = getTableClient(SWITCH_TABLE);
    const row = { partitionKey: 'switch', rowKey: 'firm', state: 'running' };
    await expect(client.deleteEntity('switch', 'firm')).rejects.toThrow(SyncTableReadOnly);
    await expect(client.upsertEntity(row, 'Replace')).rejects.toThrow(SyncTableReadOnly);
    await expect(client.updateEntity(row, 'Merge')).rejects.toThrow(SyncTableReadOnly);
    await expect(client.createEntity({ ...row, rowKey: 'other' })).rejects.toThrow(SyncTableReadOnly);
    await expect(client.submitTransaction([['delete', row]])).rejects.toThrow(SyncTableReadOnly);
    await expect(client.deleteTable()).rejects.toThrow(SyncTableReadOnly);
    // Still stopped, and still readable.
    expect(await readSwitch()).toBe('stopped');
  });

  it('is never written by the sync copy counting its walks', async () => {
    const written = new Set<string>();
    memoryTables.createTables([SWITCH_TABLE, RESYNC_CAP_TABLE]);
    memoryTables.beforeWrite = (t) => void written.add(t);
    process.env.MCP_RUN_MODE = 'sync';
    const scope = { partition: `mailbox:${OWNER}`, source: 'mail_folder:inbox' };
    expect(await readSwitch()).toBe('running');
    for (const h of [0, 1, 2]) expect(await claimFullWalk(scope, T0 + h * HOUR)).toBe('allowed');
    jest.spyOn(console, 'error').mockImplementationOnce(() => undefined);
    expect(await claimFullWalk(scope, T0 + 3 * HOUR)).toBe('held');
    expect([...written]).toEqual([RESYNC_CAP_TABLE]);
  });
});

describe('the full-resync cap', () => {
  const scope = { partition: `mailbox:${OWNER}`, source: 'mail_folder:AAMk/inbox+id==' };

  it('allows one an hour and three in a day, then holds the folder until its row is deleted', async () => {
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    expect(await claimFullWalk(scope, T0)).toBe('allowed');
    expect(await claimFullWalk(scope, T0 + 10 * 60_000)).toBe('wait');
    expect(await claimFullWalk(scope, T0 + HOUR)).toBe('allowed');
    expect(await claimFullWalk(scope, T0 + 2 * HOUR)).toBe('allowed');
    expect(await claimFullWalk(scope, T0 + 3 * HOUR)).toBe('held');
    expect(errors.mock.calls.flat().join(' ')).toContain(RESYNC_HELD_MARKER);
    // Held stays held, even after the day has passed.
    expect(await claimFullWalk(scope, T0 + 30 * HOUR)).toBe('held');
    // Another folder isn't affected.
    expect(await claimFullWalk({ ...scope, source: 'mail_folder:other' }, T0 + 3 * HOUR)).toBe('allowed');
    // The operator releases it by deleting its row.
    const held = memoryTables.rows(RESYNC_CAP_TABLE).find((r) => r.held === true)!;
    memoryTables.table(RESYNC_CAP_TABLE).delete(`${held.partitionKey}\u0000${held.rowKey}`);
    expect(await claimFullWalk(scope, T0 + 30 * HOUR)).toBe('allowed');
    errors.mockRestore();
  });

  it('counts the day as a rolling 24 hours', async () => {
    for (const h of [0, 1, 2]) expect(await claimFullWalk(scope, T0 + h * HOUR)).toBe('allowed');
    expect(await claimFullWalk(scope, T0 + 24 * HOUR + 1)).toBe('allowed');
  });

  it('never starts a walk it couldn\'t count', async () => {
    memoryTables.beforeWrite = (t) => {
      if (t === RESYNC_CAP_TABLE) throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    expect(await claimFullWalk(scope, T0)).toBe('wait');
    memoryTables.beforeWrite = null;
    memoryTables.beforeGet = (t) => {
      if (t === RESYNC_CAP_TABLE) throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    expect(await claimFullWalk(scope, T0)).toBe('wait');
  });
});

describe('the folder list', () => {
  type Folder = { id: string; displayName: string; childFolderCount?: number };
  function graphOf(tree: Record<string, Folder[]>, pageSize = 100): { graph: { api(path: string): unknown }; paths: string[] } {
    const paths: string[] = [];
    const graph = {
      api(path: string) {
        paths.push(path);
        const chain: Record<string, unknown> = {};
        chain.select = () => chain;
        chain.top = () => chain;
        chain.get = async () => {
          const [base, skip] = path.split('?$skip=');
          const key = base.replace('https://graph.microsoft.com/v1.0', '');
          const all = tree[key];
          if (!all) throw Object.assign(new Error('not found'), { statusCode: 404 });
          const start = Number(skip ?? 0);
          // Graph returns every selected field; a folder with no children says 0.
          const page: Record<string, unknown> = { value: all.slice(start, start + pageSize).map((f) => ({ childFolderCount: 0, ...f })) };
          if (start + pageSize < all.length) page['@odata.nextLink'] = `https://graph.microsoft.com/v1.0${key}?$skip=${start + pageSize}`;
          return page;
        };
        return chain;
      },
    };
    return { graph, paths };
  }
  const bounds = { excludedFolderIds: new Set(['junk-id']), receivedOnOrAfter: '2026-01-01T00:00:00Z' };
  const tree: Record<string, Folder[]> = {
    '/me/mailFolders': [
      { id: 'inbox', displayName: 'Inbox', childFolderCount: 1 },
      { id: 'junk-id', displayName: 'Junk Email', childFolderCount: 1 },
      { id: 'legal', displayName: 'Legal', childFolderCount: 1 },
      { id: 'archive', displayName: 'Archive', childFolderCount: 0 },
    ],
    '/me/mailFolders/inbox/childFolders': [{ id: 'inbox-clients', displayName: 'Clients', childFolderCount: 0 }],
    '/me/mailFolders/junk-id/childFolders': [{ id: 'junk-child', displayName: 'Spam', childFolderCount: 0 }],
    '/me/mailFolders/legal/childFolders': [{ id: 'legal-child', displayName: 'Matters', childFolderCount: 0 }],
  };

  it('lists every folder that passes policy, and reads nothing inside an excluded or denied one', async () => {
    await addGlobalDenyEntry(TENANT, 'mail', 'Legal', 'admin');
    const { graph, paths } = graphOf(tree);
    const list = await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 });
    expect(list).toEqual({ overLimit: false, folderIds: ['inbox', 'archive', 'inbox-clients'] });
    expect(paths.some((p) => p.includes('junk-id') || p.includes('legal'))).toBe(false);
  });

  it('follows Graph\'s pages', async () => {
    const many: Record<string, Folder[]> = { '/me/mailFolders': Array.from({ length: 7 }, (_, i) => ({ id: `f${i}`, displayName: `F${i}`, childFolderCount: 0 })) };
    const { graph } = graphOf(many, 3);
    const list = await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 });
    expect(list).toEqual({ overLimit: false, folderIds: ['f0', 'f1', 'f2', 'f3', 'f4', 'f5', 'f6'] });
  });

  it('says only that the list is over the limit', async () => {
    const { graph } = graphOf(tree);
    expect(await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 2 })).toEqual({ overLimit: true });
  });

  // A malformed answer must refuse the list, never shorten it: the index reads a
  // folder left off the list as gone and removes what it holds for it.
  function pageGraph(pageFor: (path: string) => unknown): { api(path: string): unknown } {
    return {
      api(path: string) {
        const chain: Record<string, unknown> = {};
        chain.select = () => chain;
        chain.top = () => chain;
        chain.get = async () => pageFor(path);
        return chain;
      },
    };
  }
  const listWith = (graph: unknown) => listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 });

  it.each([
    ['no page at all', null],
    ['a page that is a list', []],
    ['a page with no value', {}],
    ['a value that is not a list', { value: { id: 'inbox' } }],
    ['a next link that is not a link', { value: [], '@odata.nextLink': 7 }],
    ['an empty next link', { value: [], '@odata.nextLink': '' }],
    ['a null next link', { value: [], '@odata.nextLink': null }],
    ['folders and a null next link', { value: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 0 }], '@odata.nextLink': null }],
  ])('is refused when Graph answers %s', async (_, page) => {
    await expect(listWith(pageGraph(() => page))).rejects.toMatchObject({ reason: 'graph-malformed' });
  });

  it('is refused when a later page or a child folder listing is malformed', async () => {
    const later = pageGraph((path) => (path === '/me/mailFolders'
      ? { value: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 0 }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1' }
      : { value: [{ id: 'archive', displayName: 'Archive' }] }));
    await expect(listWith(later)).rejects.toMatchObject({ reason: 'graph-malformed' });
    const laterNull = pageGraph((path) => (path === '/me/mailFolders'
      ? { value: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 0 }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1' }
      : { value: [{ id: 'archive', displayName: 'Archive', childFolderCount: 0 }], '@odata.nextLink': null }));
    await expect(listWith(laterNull)).rejects.toMatchObject({ reason: 'graph-malformed' });
    const child = graphOf({
      '/me/mailFolders': [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 1 }],
      '/me/mailFolders/inbox/childFolders': [{ id: 'inbox-clients' } as Folder],
    });
    await expect(listWith(child.graph)).rejects.toMatchObject({ reason: 'graph-malformed' });
  });

  it('is refused when a later page links back to the listing\'s first page', async () => {
    const first = 'https://graph.microsoft.com/v1.0/me/mailFolders';
    const paths: string[] = [];
    const graph = pageGraph((path) => {
      paths.push(path);
      if (paths.length > 10) throw new Error('still reading');
      return path === '/me/mailFolders'
        ? { value: [{ id: 'f0', displayName: 'F0', childFolderCount: 0 }], '@odata.nextLink': `${first}?$skip=1` }
        : { value: [{ id: 'f1', displayName: 'F1', childFolderCount: 0 }], '@odata.nextLink': first };
    });
    await expect(listWith(graph)).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders', `${first}?$skip=1`]);
  });

  it('still skips a child folder deleted while the list was read', async () => {
    const { graph } = graphOf({ '/me/mailFolders': [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 1 }] });
    expect(await listWith(graph)).toEqual({ overLimit: false, folderIds: ['inbox'] });
  });

  it('is refused whole when mail is off for the person, and when a rule can\'t be read', async () => {
    await setMailConfig(TENANT, OWNER, { disable_mail_indexing: true }, 'admin');
    const { graph } = graphOf(tree);
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 10 })).rejects.toMatchObject({ reason: 'source-refused' });
    memoryTables.clear();
    memoryTables.beforeList = (t) => {
      if (t === 'GlobalDenyList') throw Object.assign(new Error('ServerBusy'), { statusCode: 503 });
    };
    const err = await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 10 }).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(ChangeFeedRefused);
    expect((err as ChangeFeedRefused).reason).toBe('policy-unavailable');
  });
});

describe('a folder page Graph answered with but this server can\'t read whole', () => {
  // The list is authoritative: one short by a folder tells the index that folder is gone.
  const bounds = { excludedFolderIds: new Set<string>(), receivedOnOrAfter: '2026-01-01T00:00:00Z' };
  function graphAnswering(pagesByPath: Record<string, unknown>): { api(path: string): unknown } {
    return {
      api(path: string) {
        const chain: Record<string, unknown> = {};
        chain.select = () => chain;
        chain.top = () => chain;
        chain.get = async () => pagesByPath[path];
        return chain;
      },
    };
  }
  const good = { id: 'inbox', displayName: 'Inbox', childFolderCount: 0 };
  const shapes: Array<[string, unknown]> = [
    ['no value list', {}],
    ['a value that is not a list', { value: { id: 'inbox' } }],
    ['an empty body', null],
    ['a row that is not an object', { value: [good, 'archive'] }],
    ['a folder with no id', { value: [good, { displayName: 'Archive', childFolderCount: 0 }] }],
    ['a folder with an empty id', { value: [good, { id: '', displayName: 'Archive', childFolderCount: 0 }] }],
    ['a folder with no name', { value: [good, { id: 'archive', childFolderCount: 0 }] }],
    ['a folder whose name is not text', { value: [good, { id: 'archive', displayName: 7, childFolderCount: 0 }] }],
    ['a folder with no child count', { value: [good, { id: 'archive', displayName: 'Archive' }] }],
    ['a folder with a negative child count', { value: [good, { id: 'archive', displayName: 'Archive', childFolderCount: -1 }] }],
    ['a folder with a child count that is not a whole number', { value: [good, { id: 'archive', displayName: 'Archive', childFolderCount: '2' }] }],
  ];

  it.each(shapes)('refuses the whole list on %s', async (_what, page) => {
    const err = await listMailSources(graphAnswering({ '/me/mailFolders': page }) as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 }).catch((e: unknown) => e);
    expect(err).toBeInstanceOf(ChangeFeedRefused);
    expect((err as ChangeFeedRefused).reason).toBe('graph-malformed');
  });

  it('refuses it on a malformed child page too, rather than leaving that folder\'s children off', async () => {
    const graph = graphAnswering({
      '/me/mailFolders': { value: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 1 }] },
      '/me/mailFolders/inbox/childFolders': { value: 'nope' },
    });
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
  });

  /** A graph whose answers come from `answer`, recording every path it was asked for. */
  function recording(answer: (path: string, n: number) => unknown): { graph: { api(path: string): unknown }; paths: string[] } {
    const paths: string[] = [];
    const graph = {
      api(path: string) {
        const chain: Record<string, unknown> = {};
        chain.select = () => chain;
        chain.top = () => chain;
        chain.get = async () => {
          paths.push(path);
          return answer(path, paths.length);
        };
        return chain;
      },
    };
    return { graph, paths };
  }
  const NEXT = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1';

  it.each<[string, unknown]>([
    ['a number', 42],
    ['an empty string', ''],
    ['an object', { href: NEXT }],
    ['false', false],
  ])('refuses the whole list on a next link that is %s, rather than ending it short', async (_what, link) => {
    const { graph, paths } = recording(() => ({ value: [good], '@odata.nextLink': link }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('refuses a next link it was already given, rather than follow it for ever', async () => {
    const { graph, paths } = recording(() => ({ value: [good], '@odata.nextLink': NEXT }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders', NEXT]);
  });

  it('refuses links that go round in a loop', async () => {
    const second = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=2';
    const third = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=4';
    const two = { value: [good, { ...good, id: 'archive' }] };
    const { graph, paths } = recording((path) => ({ ...two, '@odata.nextLink': path === second ? third : second }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders', second, third]);
  });

  // `$skip` counts rows passed over, so a skip short of the rows read replays the overlap; the
  // replayed rows are deduplicated and the walk would end with the later folders missing.
  it('refuses a skip that overlaps folders already read, before following it', async () => {
    const overlap = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1';
    const { graph, paths } = recording((path) => (path === '/me/mailFolders'
      ? { value: [{ ...good, id: 'a' }, { ...good, id: 'b' }], '@odata.nextLink': overlap }
      : { value: [{ ...good, id: 'b' }] }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('counts rows read through skip tokens when it judges a later skip', async () => {
    const answer = (back: number) => recording((path) => {
      if (path === '/me/mailFolders') return { value: [{ ...good, id: 'a' }, { ...good, id: 'b' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken=p2' };
      if (path.endsWith('p2')) return { value: [{ ...good, id: 'c' }], '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/mailFolders?$skip=${back}` };
      return { value: [{ ...good, id: 'c' }] };
    });
    for (const back of [1, 2]) {
      const { graph, paths } = answer(back);
      await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
      expect(paths).toHaveLength(2);
    }
  });

  // A link into another listing would read that listing's folders as the rest of this one,
  // and the walk would finish with this listing's later folders missing.
  it('refuses a top-level page that links into a child folder\'s listing', async () => {
    const child = 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/childFolders';
    const { graph, paths } = recording((path) => (path === '/me/mailFolders'
      ? { value: [{ id: 'inbox', displayName: 'Inbox', childFolderCount: 1 }], '@odata.nextLink': child }
      : { value: [{ id: 'inbox-clients', displayName: 'Clients', childFolderCount: 0 }] }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('refuses a child listing that links into another child\'s listing', async () => {
    const { graph, paths } = recording((path) => {
      if (path === '/me/mailFolders') return { value: [{ id: 'a', displayName: 'A', childFolderCount: 1 }, { id: 'b', displayName: 'B', childFolderCount: 1 }] };
      if (path === '/me/mailFolders/a/childFolders') return { value: [{ id: 'a1', displayName: 'A1', childFolderCount: 0 }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders/b/childFolders?$skip=1' };
      return { value: [{ id: 'b1', displayName: 'B1', childFolderCount: 0 }] };
    });
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders', '/me/mailFolders/a/childFolders']);
  });

  it.each([
    ['another person\'s folders', 'https://graph.microsoft.com/v1.0/users/someone-else/mailFolders?$skip=1'],
    ['a folder rather than a listing', 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox?$skip=1'],
    ['a folder\'s messages', 'https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages?$skip=1'],
  ])('refuses a top-level page that links to %s', async (_what, link) => {
    const { graph, paths } = recording(() => ({ value: [good], '@odata.nextLink': link }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('follows a link to the same listing in the form Graph writes, by the owner\'s id', async () => {
    const root = `https://graph.microsoft.com/v1.0/users/${OWNER}/mailFolders?$skip=1`;
    const child = `https://graph.microsoft.com/v1.0/users/${OWNER}/mailFolders('a')/childFolders?$skip=1`;
    const { graph } = recording((path) => {
      if (path === '/me/mailFolders') return { value: [{ id: 'a', displayName: 'A', childFolderCount: 2 }], '@odata.nextLink': root };
      if (path === root) return { value: [{ id: 'b', displayName: 'B', childFolderCount: 0 }] };
      if (path === '/me/mailFolders/a/childFolders') return { value: [{ id: 'a1', displayName: 'A1', childFolderCount: 0 }], '@odata.nextLink': child };
      return { value: [{ id: 'a2', displayName: 'A2', childFolderCount: 0 }] };
    });
    expect(await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).toEqual({ overLimit: false, folderIds: ['a', 'b', 'a1', 'a2'] });
  });

  // Collection identity alone doesn't make a next page: a link to the same listing with no
  // paging position, or one that goes back or jumps ahead, would reread or skip folders.
  it.each([
    ['the same listing by the owner\'s id, with no paging position', `https://graph.microsoft.com/v1.0/users/${OWNER}/mailFolders`],
    ['the same listing with only a page size', 'https://graph.microsoft.com/v1.0/me/mailFolders?$top=100'],
    ['an empty skip token', 'https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken='],
    ['two paging positions', 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1&$skiptoken=x'],
    ['a skip that is not a whole number', 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1.5'],
    ['a skip of nothing', 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=0'],
    ['a skip past the folders read so far', 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=2'],
    ['a paging position Graph does not use', 'https://graph.microsoft.com/v1.0/me/mailFolders?skip=1'],
  ])('refuses a top-level page that links to %s', async (_what, link) => {
    const { graph, paths } = recording(() => ({ value: [good], '@odata.nextLink': link }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('refuses an alias that replays the first page and then ends, rather than send the list short', async () => {
    const alias = `https://graph.microsoft.com/v1.0/users/${OWNER}/mailFolders`;
    const { graph, paths } = recording((path) => (path === '/me/mailFolders'
      ? { value: [{ ...good, id: 'a' }], '@odata.nextLink': alias }
      : { value: [{ ...good, id: 'a' }] }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toEqual(['/me/mailFolders']);
  });

  it('refuses a skip that goes back, and a skip token it already followed', async () => {
    const back = recording((path) => {
      if (path === '/me/mailFolders') return { value: [good, { ...good, id: 'b' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=2' };
      return { value: [{ ...good, id: 'c' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skip=1' };
    });
    await expect(listMailSources(back.graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(back.paths).toHaveLength(2);
    const token = 'https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken=abc';
    const again = recording((path) => ({ value: [{ ...good, id: path }], '@odata.nextLink': path === '/me/mailFolders' ? token : `${token}&$top=100` }));
    await expect(listMailSources(again.graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(again.paths).toEqual(['/me/mailFolders', token]);
  });

  it('follows skip tokens and skips that move forward', async () => {
    const { graph } = recording((path) => {
      if (path === '/me/mailFolders') return { value: [{ ...good, id: 'a' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken=p2' };
      if (path.endsWith('p2')) return { value: [{ ...good, id: 'b' }], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/me/mailFolders?$top=100&$skip=2' };
      return { value: [{ ...good, id: 'c' }] };
    });
    expect(await listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000 })).toEqual({ overLimit: false, folderIds: ['a', 'b', 'c'] });
  });

  it('refuses a walk past its page bound, even when every link is new', async () => {
    const { graph, paths } = recording((_path, n) => ({ value: [], '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/mailFolders?$skiptoken=t${n}` }));
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 1 })).rejects.toMatchObject({ reason: 'graph-malformed' });
    expect(paths).toHaveLength(4);
  });

  it('runs the caller\'s check before every page, and requests no page after the check refuses', async () => {
    const { graph, paths } = recording((_path, n) => ({ value: [{ ...good, id: `f${n}` }], '@odata.nextLink': `https://graph.microsoft.com/v1.0/me/mailFolders?$skip=${n}` }));
    let checks = 0;
    const stop = new Error('hold over');
    const beforePage = async () => {
      checks++;
      if (checks === 3) throw stop;
    };
    await expect(listMailSources(graph as never, { tenantId: TENANT, ownerId: OWNER, bounds, limit: 50_000, beforePage })).rejects.toBe(stop);
    expect(checks).toBe(3);
    expect(paths).toHaveLength(2);
  });
});

describe('the grant\'s Graph client', () => {
  const sent: string[] = [];
  const raw = { api: (p: string) => ({ get: async () => void sent.push(p), select() { return this; }, top() { return this; } }) };
  const g = restrictToOwnMail(raw as never, OWNER, new Set(['junk-id']));

  it('lets the folder list and a folder\'s children through', () => {
    expect(() => g.api('/me/mailFolders')).not.toThrow();
    expect(() => g.api('/me/mailFolders/inbox/childFolders')).not.toThrow();
    expect(() => g.api('https://graph.microsoft.com/v1.0/me/mailFolders?$skip=100')).not.toThrow();
  });

  it('and nothing more', () => {
    for (const path of ['/me/mailFolders/inbox/childFolders/x', '/me/mailFolders/junk-id/childFolders', '/me/mailFolders/drafts/childFolders', '/users/someone-else/mailFolders', '/me/drive/root/children', '/me/mailFolders/inbox/childFolders/x/messages']) {
      expect(() => g.api(path)).toThrow();
    }
  });
});

describe('ended grants', () => {
  beforeEach(() => {
    process.env.MCP_INDEX_GRANTS_ENABLED = 'true';
    process.env.MCP_INDEX_GRANT_KEY = randomBytes(32).toString('hex');
    delete process.env.MCP_SESSION_HMAC_KEY;
    delete process.env.MCP_DATA_ENCRYPTION_KEY;
  });

  it('are the people with a stop row and no grant newer than it', async () => {
    const A = '0000000a-0000-0000-0000-000000000000';
    const B = '0000000b-0000-0000-0000-000000000000';
    const C = '0000000c-0000-0000-0000-000000000000';
    await writeStop(TENANT, A, { kind: 'stop', reason: 'opted-out', source: 'server', coversThrough: 5 });
    await writeStop(TENANT, B, { kind: 'ended', reason: 'expired', source: 'server', coversThrough: 3 });
    await writeStop('another-tenant', C, { kind: 'stop', reason: 'admin', source: 'server', coversThrough: 9 });
    // B opted in again since, with a newer number; C has a live grant and no stop.
    memoryTables.createTables(['IndexGrants']);
    const grants = memoryTables.table('IndexGrants');
    grants.set(`${TENANT}\u0000${B}`, { partitionKey: TENANT, rowKey: B, optInNumber: '4' });
    grants.set(`${TENANT}\u0000${C}`, { partitionKey: TENANT, rowKey: C, optInNumber: '2' });
    process.env.MCP_RUN_MODE = 'sync';
    expect(await endedGrantOwners()).toEqual([A]);
  });
});

describe('answers from the index', () => {
  const base = {
    partition: { kind: 'mailbox', owner: OWNER },
    epoch: 2,
    optInRecord: 7,
    cursors: [{ source: { kind: 'mail_folder', folderId: 'inbox' }, cursor: 'cf1_x' }],
    check: [],
    pinned: null,
    presenceCheck: false,
    lease: 'lease-1',
    heldUntil: '2026-12-21T09:10:00Z',
  };

  it('a well-formed work is read', () => {
    expect(parseWork(base)).toMatchObject({ epoch: 2, optInRecord: 7, lease: 'lease-1' });
  });

  it('a list to check longer than one check result is read whole, up to 1,000', () => {
    const items = (n: number) => Array.from({ length: n }, (_, i) => ({ source: { kind: 'mail_folder', folderId: i % 2 ? 'inbox' : 'archive' }, itemId: `m${i}` }));
    expect(parseWork({ ...base, check: items(21) })?.check).toHaveLength(21);
    expect(parseWork({ ...base, check: items(1000) })?.check).toHaveLength(1000);
  });

  it.each([
    ['a drive under a mailbox', { cursors: [{ source: { kind: 'drive', driveId: 'd' }, cursor: 'c' }] }],
    ['two cursors for one folder', { cursors: [base.cursors[0], base.cursors[0]] }],
    ['more than 1,000 items to check', { check: Array.from({ length: 1001 }, (_, i) => ({ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: `m${i}` })) }],
    ['an owner that isn\'t an object id', { partition: { kind: 'mailbox', owner: 'someone@contoso.com' } }],
    ['no lease', { lease: '' }],
    ['a time without a zone', { heldUntil: '2026-12-21T09:10:00' }],
    ['epoch 0', { epoch: 0 }],
    ['a malformed pinned version', { pinned: { number: 1, digest: 'short' } }],
  ])('a work with %s is refused', (_name, change) => {
    expect(parseWork({ ...base, ...change })).toBeNull();
  });

  it('another major version, an unknown refusal or a shape that doesn\'t fit is the index being unavailable', async () => {
    const answers: unknown[] = [
      { contract: '3.0.0', ok: true, work: null },
      { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'something_new', kind: 'refused' } },
      { contract: INDEX_PROTOCOL_VERSION, ok: true, work: { ...base, epoch: 'two' } },
      'not json at all',
    ];
    for (const answer of answers) {
      const client = new WriterClient(async () => answer);
      expect(await client.due(1, [])).toEqual({ ok: false, unavailable: true });
    }
    const failing = new WriterClient(async () => {
      throw new Error('ECONNREFUSED');
    });
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    expect(await failing.due(1, [])).toEqual({ ok: false, unavailable: true });
  });

  it('a wait the index names is read, and bounded', async () => {
    const refusal = (extra: Record<string, unknown>) => new WriterClient(async () => ({ contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'throttled', kind: 'try_again', ...extra } })).due(1, []);
    expect(retryAfterMs(await refusal({ retryAfterSeconds: 30 }))).toBe(30_000);
    expect(retryAfterMs(await refusal({ retryAfterSeconds: 0 }))).toBe(0);
    // A day is a legal answer; the loop waits at most the bound.
    expect(retryAfterMs(await refusal({ retryAfterSeconds: 86_400 }))).toBe(RETRY_AFTER_MAX_MS);
    // Over a day, negative or not a whole number: not a wait at all, and still busy.
    for (const bad of [86_401, -1, 1.5, '30']) {
      const got = await refusal({ retryAfterSeconds: bad });
      expect(retryAfterMs(got)).toBeNull();
      expect(isTryLater(got)).toBe(true);
    }
    expect(retryAfterMs(await refusal({}))).toBeNull();
  });

  it('busy, unavailable and no answer mean try later; a refusal that ends the work doesn\'t', async () => {
    const answer = (code: string) => new WriterClient(async () => ({ contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code, kind: code === 'lease_lost' ? 'refused' : 'try_again' } })).due(1, []);
    expect(isTryLater(await answer('throttled'))).toBe(true);
    expect(isTryLater(await answer('unavailable'))).toBe(true);
    expect(isTryLater(await answer('lease_lost'))).toBe(false);
    expect(isTryLater({ ok: false, unavailable: true })).toBe(true);
    expect(isTryLater({ ok: true, result: {} })).toBe(false);
  });

  it('a stale refusal carries the index\'s newest version', async () => {
    const client = new WriterClient(async () => ({ contract: `${majorOf(INDEX_PROTOCOL_VERSION)}.1.0`, ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', newest: { number: 3, digest: 'abcdefghijklmnop' } } }));
    const fields = { partition: { kind: 'mailbox' as const, owner: OWNER }, epoch: 1, optInRecord: 1, lease: 'l', policyRevision: 0 };
    expect(await client.write(fields, { source: { kind: 'mail_folder', folderId: 'f' }, fromCursor: null, cursor: 'c', more: false, tags: null, items: [] }))
      .toEqual({ ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', newest: { number: 3, digest: 'abcdefghijklmnop' } } });
  });

  it('a presence answer names only items asked about, in the order asked', async () => {
    const fields = { partition: { kind: 'mailbox' as const, owner: OWNER }, epoch: 1, optInRecord: 1, lease: 'l', policyRevision: 0 };
    const item = (folderId: string, itemId: string) => ({ source: { kind: 'mail_folder' as const, folderId }, itemId });
    const asked = [item('inbox', 'm1'), item('inbox', 'm2'), item('archive', 'm3')];
    const answer = (stored: unknown) => new WriterClient(async (call, body) => {
      expect(call).toBe('presence');
      expect(body).toMatchObject({ ...fields, items: asked });
      return { contract: INDEX_PROTOCOL_VERSION, ok: true, stored };
    }).presence(fields, asked);
    expect(await answer([asked[0], asked[2]])).toEqual({ ok: true, result: { stored: [asked[0], asked[2]] } });
    expect(await answer([])).toEqual({ ok: true, result: { stored: [] } });
    for (const bad of [
      [item('inbox', 'm9')],
      // The right id under another folder is another item.
      [item('archive', 'm1')],
      [asked[2], asked[0]],
      [asked[0], asked[0]],
      [{ source: { kind: 'drive', driveId: 'd' }, itemId: 'm1' }],
      'm1',
    ]) {
      expect(await answer(bad)).toEqual({ ok: false, unavailable: true });
    }
  });
});

describe('the presence check\'s listing of recent mail', () => {
  const window = { changedAfter: new Date(T0 - 30 * 24 * HOUR).toISOString(), changedBefore: new Date(T0 - HOUR).toISOString() };
  const bounds = { receivedOnOrAfter: new Date(T0 - 365 * 24 * HOUR).toISOString() };
  function graph(page: unknown) {
    const built: Record<string, unknown> = {};
    const chain: Record<string, unknown> = {};
    for (const m of ['header', 'select', 'filter', 'orderby', 'top']) {
      chain[m] = (...args: unknown[]) => {
        built[m] = args.length === 1 ? args[0] : args;
        return chain;
      };
    }
    chain.get = async () => page;
    return { built, client: { api: (path: string) => ((built.path = path), chain) } as never };
  }

  it('asks one folder for its newest changes inside the window, ids only, as immutable ids', async () => {
    const at = new Date(T0 - 2 * HOUR).toISOString();
    const { built, client } = graph({ value: [{ id: 'm1', lastModifiedDateTime: at, receivedDateTime: at }] });
    expect(await recentMail(client, 'in/box', window, 5, bounds)).toEqual(['m1']);
    expect(built).toEqual({
      path: '/me/mailFolders/in%2Fbox/messages',
      header: ['Prefer', 'IdType="ImmutableId"'],
      select: 'id,lastModifiedDateTime,receivedDateTime',
      filter: `lastModifiedDateTime ge ${window.changedAfter} and lastModifiedDateTime le ${window.changedBefore} and receivedDateTime ge ${bounds.receivedOnOrAfter}`,
      orderby: 'lastModifiedDateTime desc',
      top: 5,
    });
  });

  it('leaves out a row outside the window, with no id or no time, or repeated, and keeps to the number asked', async () => {
    const at = (h: number) => new Date(T0 - h * HOUR).toISOString();
    const row = (id: string | undefined, h: number) => ({ ...(id === undefined ? {} : { id }), lastModifiedDateTime: at(h), receivedDateTime: at(h) });
    const { client } = graph({ value: [
      row('recent', 0.5),
      row('old', 31 * 24),
      row(undefined, 2),
      { id: 'no-time', receivedDateTime: at(2) },
      row('a', 2),
      row('a', 2),
      row('b', 3),
      row('c', 4),
    ] });
    expect(await recentMail(client, 'inbox', window, 2, bounds)).toEqual(['a', 'b']);
  });

  it('never lists mail received before the grant\'s window, however recently it changed', async () => {
    const at = (h: number) => new Date(T0 - h * HOUR).toISOString();
    // A 7-day grant window: mail flagged or moved yesterday but received 10 days ago is outside it.
    const narrow = { receivedOnOrAfter: at(7 * 24) };
    const { built, client } = graph({ value: [
      { id: 'touched-old', lastModifiedDateTime: at(2), receivedDateTime: at(10 * 24) },
      { id: 'no-received', lastModifiedDateTime: at(2) },
      { id: 'bad-received', lastModifiedDateTime: at(2), receivedDateTime: 'yesterday' },
      { id: 'inside', lastModifiedDateTime: at(3), receivedDateTime: at(6 * 24) },
    ] });
    expect(await recentMail(client, 'inbox', window, 5, narrow)).toEqual(['inside']);
    expect(built.filter).toBe(`lastModifiedDateTime ge ${window.changedAfter} and lastModifiedDateTime le ${window.changedBefore} and receivedDateTime ge ${narrow.receivedOnOrAfter}`);
  });

  it('refuses to list without a usable mail window, before sending anything', async () => {
    for (const bad of [{ receivedOnOrAfter: '' }, { receivedOnOrAfter: 'soon' }, undefined]) {
      const { built, client } = graph({ value: [] });
      await expect(recentMail(client, 'inbox', window, 5, bad as never)).rejects.toThrow();
      expect(built.path).toBeUndefined();
    }
  });

  it('refuses a page with no list, and a request for more than one batch read', async () => {
    await expect(recentMail(graph({ items: [] }).client, 'inbox', window, 5, bounds)).rejects.toMatchObject({ reason: 'graph-malformed' });
    await expect(recentMail(graph({ value: [] }).client, 'inbox', window, 21, bounds)).rejects.toThrow();
    await expect(recentMail(graph({ value: [] }).client, 'inbox', { changedAfter: window.changedBefore, changedBefore: window.changedAfter }, 5, bounds)).rejects.toThrow();
  });

  it('goes through the grant\'s Graph client, which never lets it name an excluded folder', () => {
    const raw = { api: () => ({}) };
    const g = restrictToOwnMail(raw as never, OWNER, new Set(['junk-id']));
    expect(() => g.api('/me/mailFolders/inbox/messages')).not.toThrow();
    expect(() => g.api('/me/mailFolders/junk-id/messages')).toThrow();
    expect(() => g.api('/me/mailFolders/drafts/messages')).toThrow();
  });
});
