/**
 * The sync copy's tables (src/services/syncTables.ts).
 *
 * The sync copy's storage identity holds roles on single tables, so the list
 * exists three times: here for the runtime refusal, in infra/sync-tables.json
 * for the template that creates the tables and assigns the roles, and in
 * scripts/sync-identity-check.js, which holds the snapshots to it. These tests
 * hold the three together and check what storageClient.ts does in sync mode.
 * That the grant module touches exactly these tables, and writes only the
 * read-write ones, is in indexGrants.test.ts ("the tables the sync copy uses").
 */
import { jest } from '@jest/globals';
import { readFileSync } from 'fs';
import { join } from 'path';

jest.mock('@azure/data-tables', () => jest.requireActual<{ dataTablesModule: unknown }>('./fixtures/memoryTables').dataTablesModule);

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';

import { memoryTables } from './fixtures/memoryTables';
import { getTableClient, getTableServiceClient } from '../services/storageClient.js';
import { isSyncMode, SyncTableReadOnly, SyncTableRefused, SYNC_READ_TABLES, SYNC_READ_WRITE_TABLES } from '../services/syncTables.js';

interface Check {
  READ_TABLES: string[];
  READ_WRITE_TABLES: string[];
  SESSION_TABLES: string[];
}
const check = require('../../scripts/sync-identity-check.js') as Check;
const template = JSON.parse(readFileSync(join(__dirname, '..', '..', 'infra', 'sync-tables.json'), 'utf8')) as { read: string[]; readWrite: string[] };

const sorted = (xs: readonly string[]): string[] => [...xs].sort();

describe('the sync table list', () => {
  it('is the same in the code, the template and the template check', () => {
    expect(sorted(SYNC_READ_TABLES)).toEqual(sorted(template.read));
    expect(sorted(SYNC_READ_WRITE_TABLES)).toEqual(sorted(template.readWrite));
    expect(sorted(SYNC_READ_TABLES)).toEqual(sorted(check.READ_TABLES));
    expect(sorted(SYNC_READ_WRITE_TABLES)).toEqual(sorted(check.READ_WRITE_TABLES));
  });

  it('names each table once and no session table', () => {
    const all = [...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES] as string[];
    expect(new Set(all).size).toBe(all.length);
    for (const t of ['mcpSessions', 'mcpMsalCache', 'mcpInstallNonces', ...check.SESSION_TABLES]) expect(all).not.toContain(t);
  });
});

describe('Table Storage in sync mode', () => {
  const mode = process.env.MCP_RUN_MODE;
  beforeEach(() => memoryTables.clear());
  afterEach(() => {
    if (mode === undefined) delete process.env.MCP_RUN_MODE;
    else process.env.MCP_RUN_MODE = mode;
  });

  it('refuses a table not on the list before a client is built', () => {
    process.env.MCP_RUN_MODE = 'sync';
    for (const t of ['mcpSessions', 'mcpMsalCache', 'mcpInstallNonces', 'agentKeys', 'UserEmailSettings']) {
      expect(() => getTableClient(t)).toThrow(SyncTableRefused);
    }
  });

  it('refuses the service client, which reaches every table', () => {
    process.env.MCP_RUN_MODE = 'sync';
    expect(() => getTableServiceClient()).toThrow(SyncTableRefused);
  });

  it('sends no createTable for a listed table, so a table-scoped role is never asked to create one', async () => {
    process.env.MCP_RUN_MODE = 'sync';
    await getTableClient('IndexGrantUsage').createTable();
    expect(memoryTables.tables.has('IndexGrantUsage')).toBe(false);
  });

  it('opens a listed table the template created', async () => {
    process.env.MCP_RUN_MODE = 'sync';
    memoryTables.createTables(['IndexGrantUsage']);
    await getTableClient('IndexGrantUsage').createEntity({ partitionKey: 'p', rowKey: 'r' });
    expect(memoryTables.rows('IndexGrantUsage')).toHaveLength(1);
  });

  it('refuses a write to a table it may only read, before it is sent, and still reads it', async () => {
    process.env.MCP_RUN_MODE = 'sync';
    memoryTables.createTables([...SYNC_READ_TABLES]);
    const sent: string[] = [];
    memoryTables.beforeWrite = (t) => void sent.push(t);
    const row = { partitionKey: 'p', rowKey: 'r' };
    for (const t of SYNC_READ_TABLES) {
      const client = getTableClient(t);
      await expect(client.createEntity(row)).rejects.toThrow(SyncTableReadOnly);
      await expect(client.upsertEntity(row)).rejects.toThrow(SyncTableReadOnly);
      await expect(client.updateEntity(row)).rejects.toThrow(SyncTableReadOnly);
      await expect(client.deleteEntity('p', 'r')).rejects.toThrow(SyncTableReadOnly);
      await expect(client.submitTransaction([['create', row]])).rejects.toThrow(SyncTableReadOnly);
      await expect(client.deleteTable()).rejects.toThrow(SyncTableReadOnly);
      await expect(client.setAccessPolicy([])).rejects.toThrow(SyncTableReadOnly);
      await expect(client.getEntity('p', 'r')).rejects.toMatchObject({ statusCode: 404 });
    }
    memoryTables.beforeWrite = null;
    expect(sent).toEqual([]);
  });

  it('holds an unknown run mode to the list too', () => {
    process.env.MCP_RUN_MODE = 'Sync ';
    expect(isSyncMode()).toBe(true);
    expect(() => getTableClient('mcpSessions')).toThrow(SyncTableRefused);
  });

  it('leaves the answering copy as it was', async () => {
    delete process.env.MCP_RUN_MODE;
    await getTableClient('mcpSessions').createTable();
    expect(memoryTables.tables.has('mcpSessions')).toBe(true);
    expect(() => getTableServiceClient()).not.toThrow();
  });
});
