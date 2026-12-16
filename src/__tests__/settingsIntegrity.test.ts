/**
 * Settings integrity (services/settingsIntegrity.ts): a configured tenant
 * whose settings tables are deleted, emptied or recreated is refused, while a
 * new install, an upgrade and a deliberate clear are not.
 *
 * Storage is an in-memory Table Storage, and the settings are written and read
 * through the real settings modules, so a "deliberate clear" is exactly what
 * the admin console does and a "recreated" table is the one the modules' own
 * ensureTable creates.
 */

import { jest } from '@jest/globals';

// ── In-memory Table Storage ──────────────────────────────────────────────────

type Entity = Record<string, unknown> & { partitionKey: string; rowKey: string };
const tables = new Map<string, Map<string, Entity>>();
let storageDown = false;

function notFound(): Error {
  return Object.assign(new Error('not found'), { statusCode: 404 });
}
function conflict(): Error {
  return Object.assign(new Error('conflict'), { statusCode: 409 });
}
function key(pk: string, rk: string): string {
  return `${pk}\u0000${rk}`;
}

function fakeClient(name: string) {
  const table = (): Map<string, Entity> => {
    if (storageDown) throw Object.assign(new Error('storage unavailable'), { statusCode: 503 });
    const t = tables.get(name);
    if (!t) throw notFound();
    return t;
  };
  return {
    createTable: async () => {
      if (storageDown) throw Object.assign(new Error('storage unavailable'), { statusCode: 503 });
      if (tables.has(name)) throw conflict();
      tables.set(name, new Map());
    },
    getEntity: async (pk: string, rk: string) => {
      const e = table().get(key(pk, rk));
      if (!e) throw notFound();
      return { ...e };
    },
    createEntity: async (e: Entity) => {
      const t = table();
      if (t.has(key(e.partitionKey, e.rowKey))) throw conflict();
      t.set(key(e.partitionKey, e.rowKey), { ...e });
    },
    upsertEntity: async (e: Entity) => {
      table().set(key(e.partitionKey, e.rowKey), { ...e });
    },
    deleteEntity: async (pk: string, rk: string) => {
      if (!table().delete(key(pk, rk))) throw notFound();
    },
    listEntities: (opts?: { queryOptions?: { filter?: string } }) => {
      const m = /^PartitionKey eq '(.*)'$/.exec(opts?.queryOptions?.filter ?? '');
      const pk = m ? m[1].replace(/''/g, "'") : undefined;
      const rows = [...table().values()].filter((e) => pk === undefined || e.partitionKey === pk);
      return (async function* () { for (const r of rows) yield { ...r }; })();
    },
  };
}

jest.mock('@azure/data-tables', () => ({
  TableClient: { fromConnectionString: (_conn: string, name: string) => fakeClient(name) },
  TableServiceClient: { fromConnectionString: () => ({}) },
  odata: (strings: TemplateStringsArray, ...values: unknown[]) =>
    strings.reduce((acc, s, i) => acc + s + (i < values.length ? `'${String(values[i]).replace(/'/g, "''")}'` : ''), ''),
}));

process.env.AZURE_STORAGE_CONNECTION_STRING = 'UseDevelopmentStorage=true';

import {
  SETTINGS_ROWS,
  SettingsIntegrityError,
  SETTINGS_MISSING_MARKER,
  __resetSettingsIntegrityForTests,
  confirmSettings,
  enforceSettingsIntegrity,
  getSettingsIntegrity,
} from '../services/settingsIntegrity.js';
import {
  getAllowedSites,
  getEnabledServices,
  getReadOnlyServices,
  setAllowedSites,
  setEnabledServices,
  setReadOnlyServices,
} from '../services/serviceSettings.js';
import { getOutboundPolicy, setOutboundPolicy } from '../services/outboundPolicy.js';
import { getEmailOutputModePolicy, setEmailOutputModePolicy } from '../services/userEmailSettings.js';
import {
  addGlobalDenyEntry,
  addUserDenyEntry,
  clearUserDenyList,
  listGlobalDenyEntries,
  listUserDenyEntries,
  removeGlobalDenyEntry,
} from '../services/denyList.js';
import { getUserServiceOverrides, setUserServiceOverrides } from '../services/userServiceOverrides.js';
import { getMailConfig, setMailConfig } from '../services/userMailConfig.js';
import { getTenantAgentKeyPolicy, setTenantAgentKeyPolicy } from '../services/agentKeys.js';

const TENANT = 'tenant-a';
const ADMIN = 'admin-1';
const USER = '00000000-0000-0000-0000-000000000001';

/** The settings tables, and a reader that recreates each through its module's own ensureTable. */
const SETTINGS_TABLES: Array<{ table: string; recreate: () => Promise<unknown> }> = [
  { table: 'serviceSettings', recreate: () => getReadOnlyServices(TENANT) },
  { table: 'OutboundPolicy', recreate: () => getOutboundPolicy(TENANT, { scope: 'tenant' }) },
  { table: 'EmailOutputModePolicy', recreate: () => getEmailOutputModePolicy(TENANT, { scope: 'tenant' }) },
  { table: 'GlobalDenyList', recreate: () => listGlobalDenyEntries(TENANT, 'mail') },
  { table: 'UserDenyList', recreate: () => listUserDenyEntries(USER, 'mail') },
  { table: 'UserServiceOverrides', recreate: () => getUserServiceOverrides(TENANT, USER) },
  { table: 'UserMailConfig', recreate: () => getMailConfig(TENANT, USER) },
];

/** What an administrator has typically set: one restriction in every table. */
async function configureRestrictions(): Promise<void> {
  await setEnabledServices(TENANT, ['mail', 'calendar']);
  await setReadOnlyServices(TENANT, ['calendar']);
  await setAllowedSites(TENANT, [{ id: 'site-1', name: 'Finance' }]);
  await setOutboundPolicy(TENANT, { scope: 'tenant' }, { teamsMessages: 'block' }, ADMIN);
  await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, true, ADMIN);
  await addGlobalDenyEntry(TENANT, 'mail', 'Finance', ADMIN);
  await addUserDenyEntry(USER, 'mail', 'HR');
  await setUserServiceOverrides(TENANT, USER, ['calendar']);
  await setMailConfig(TENANT, USER, { disable_mail_indexing: true }, ADMIN);
}

async function refusal(): Promise<SettingsIntegrityError> {
  __resetSettingsIntegrityForTests();
  try {
    await enforceSettingsIntegrity(TENANT);
  } catch (err: unknown) {
    if (err instanceof SettingsIntegrityError) return err;
    throw err;
  }
  throw new Error('expected the call to be refused');
}

async function passes(): Promise<void> {
  __resetSettingsIntegrityForTests();
  await expect(enforceSettingsIntegrity(TENANT)).resolves.toBeUndefined();
}

let consoleError: jest.SpiedFunction<typeof console.error>;

beforeEach(() => {
  tables.clear();
  storageDown = false;
  __resetSettingsIntegrityForTests();
  consoleError = jest.spyOn(console, 'error').mockImplementation(() => undefined);
});

afterEach(() => {
  consoleError.mockRestore();
});

describe('a new install', () => {
  it('is not refused, and reads exactly as it did before the check existed', async () => {
    await passes();

    expect(await getEnabledServices(TENANT)).toEqual(['mail', 'sharepoint']);
    expect(await getReadOnlyServices(TENANT)).toEqual([]);
    expect(await getAllowedSites(TENANT)).toEqual([]);
    expect(await getOutboundPolicy(TENANT, { scope: 'tenant' })).toEqual({ calendarInvites: 'allow', eventResponses: 'allow', teamsMessages: 'allow' });
    expect((await getEmailOutputModePolicy(TENANT, { scope: 'tenant' })).enforceDraft).toBe(false);
    expect((await getTenantAgentKeyPolicy(TENANT)).allowKeys).toBe(true);
    expect(await listGlobalDenyEntries(TENANT, 'mail')).toEqual([]);
    expect(await listUserDenyEntries(USER, 'mail')).toEqual([]);
    expect(await getUserServiceOverrides(TENANT, USER)).toEqual([]);
    expect((await getMailConfig(TENANT, USER)).disable_mail_indexing).toBe(false);
  });

  it('writes its marker outside the settings tables', async () => {
    await passes();
    expect(tables.get('DeploymentMarker')?.get(key(TENANT, 'settings'))).toMatchObject({ state: 'configured' });
    for (const { table } of SETTINGS_TABLES) expect(table).not.toBe('DeploymentMarker');
  });

  it('then refuses once a table it set up is lost', async () => {
    await passes();
    tables.delete('GlobalDenyList');
    expect((await refusal()).message).toContain(SETTINGS_MISSING_MARKER);
  });
});

describe('an existing install upgrading', () => {
  it('is not refused, keeps every setting, and gets its marker', async () => {
    await configureRestrictions();
    expect(tables.has('DeploymentMarker')).toBe(false);

    await passes();

    expect(tables.get('DeploymentMarker')?.get(key(TENANT, 'settings'))).toMatchObject({ state: 'configured' });
    expect(await getEnabledServices(TENANT)).toEqual(['mail', 'calendar']);
    expect(await getReadOnlyServices(TENANT)).toEqual(['calendar']);
    expect(await getAllowedSites(TENANT)).toEqual([{ id: 'site-1', name: 'Finance' }]);
    expect((await getOutboundPolicy(TENANT, { scope: 'tenant' })).teamsMessages).toBe('block');
    expect((await getEmailOutputModePolicy(TENANT, { scope: 'tenant' })).enforceDraft).toBe(true);
    expect((await listGlobalDenyEntries(TENANT, 'mail')).map((e) => e.path)).toEqual(['Finance']);
    expect((await listUserDenyEntries(USER, 'mail')).map((e) => e.path)).toEqual(['HR']);
    expect(await getUserServiceOverrides(TENANT, USER)).toEqual(['calendar']);
    expect((await getMailConfig(TENANT, USER)).disable_mail_indexing).toBe(true);
  });

  it('finishes a set-up that was cut off before the marker said configured', async () => {
    tables.set('DeploymentMarker', new Map([[key(TENANT, 'settings'), { partitionKey: TENANT, rowKey: 'settings', state: 'stamping', rows: '[]' }]]));
    await passes();
    expect(tables.get('DeploymentMarker')?.get(key(TENANT, 'settings'))).toMatchObject({ state: 'configured' });
  });

  it('adds a row a later release checks without refusing for it', async () => {
    await passes();
    // A marker written by a release that checked fewer rows.
    const marker = tables.get('DeploymentMarker')!.get(key(TENANT, 'settings'))!;
    marker.rows = JSON.stringify(SETTINGS_ROWS.filter((r) => r.id !== 'userMailConfig').map((r) => r.id));
    tables.delete('UserMailConfig');

    await passes();
    const after = tables.get('DeploymentMarker')!.get(key(TENANT, 'settings'))!;
    expect(JSON.parse(String(after.rows))).toContain('userMailConfig');
    expect(tables.get('UserMailConfig')?.size).toBe(1);
  });
});

describe.each(SETTINGS_TABLES)('a configured deployment that loses $table', ({ table, recreate }) => {
  beforeEach(async () => {
    await configureRestrictions();
    await passes();
  });

  it('is refused when the table is deleted', async () => {
    tables.delete(table);
    const err = await refusal();
    expect(err.status).toBe(403);
    expect(err.message).toContain(SETTINGS_MISSING_MARKER);
    expect(err.message).toContain('admin console');
  });

  it('is refused when the table is emptied', async () => {
    tables.get(table)!.clear();
    await refusal();
  });

  it('is refused when the table is recreated empty by a settings read', async () => {
    tables.delete(table);
    await recreate();
    expect(tables.get(table)?.size).toBe(0);
    await refusal();
  });

  it('names what is missing to the administrator', async () => {
    tables.delete(table);
    const integrity = await getSettingsIntegrity(TENANT);
    expect(integrity.status).toBe('missing');
    expect(integrity.missing.length).toBeGreaterThan(0);
    expect(integrity.missing.every((m) => m.table === table)).toBe(true);
  });

  it('raises an alert, once per burst', async () => {
    tables.delete(table);
    await refusal();
    // A second refused call in the same burst; refusal() would reset the alert clock.
    await expect(enforceSettingsIntegrity(TENANT)).rejects.toBeInstanceOf(SettingsIntegrityError);
    const alerts = consoleError.mock.calls.filter((c: unknown[]) => String(c[0]).startsWith('[settings-integrity] ALERT'));
    expect(alerts).toHaveLength(1);
    expect(String(alerts[0][0])).toContain(table);
  });

  it('is allowed again once an administrator confirms, with the lost settings at their defaults', async () => {
    tables.delete(table);
    await refusal();
    const result = await confirmSettings(TENANT, ADMIN);
    expect(result.status).toBe('ok');
    expect(result.missing.every((m) => m.table === table)).toBe(true);
    expect(result.confirmedBy).toBe(ADMIN);
    await passes();
  });
});

describe('a single tenant-wide row lost', () => {
  it.each(['enabledServices', 'readOnlyServices', 'allowedSites', 'agentKeyPolicy'])('refuses when %s is deleted', async (row) => {
    await configureRestrictions();
    await passes();
    tables.get('serviceSettings')!.delete(key(TENANT, row));
    const err = await refusal();
    expect(err.message).toContain(SETTINGS_ROWS.find((r) => r.id === row)!.label);
  });

  it('refuses when the tenant outbound policy row is deleted', async () => {
    await configureRestrictions();
    await passes();
    tables.get('OutboundPolicy')!.delete(key(TENANT, '__tenant__'));
    await refusal();
  });
});

describe('a deliberate clear', () => {
  it('is not refused', async () => {
    await configureRestrictions();
    await passes();

    // What the admin console does to lift each restriction.
    await setEnabledServices(TENANT, []);
    await setReadOnlyServices(TENANT, []);
    await setAllowedSites(TENANT, []);
    await setTenantAgentKeyPolicy(TENANT, { allowKeys: true, ownersMayWiden: true, disabledServices: [], readOnlyServices: [], maxKeyLifetimeDays: 90 });
    await setOutboundPolicy(TENANT, { scope: 'tenant' }, { calendarInvites: 'allow', eventResponses: 'allow', teamsMessages: 'allow' }, ADMIN);
    await setEmailOutputModePolicy(TENANT, { scope: 'tenant' }, false, ADMIN);
    await removeGlobalDenyEntry(TENANT, 'mail', 'Finance');
    await clearUserDenyList(USER, 'mail');
    await setUserServiceOverrides(TENANT, USER, []);
    await setMailConfig(TENANT, USER, { disable_mail_indexing: false }, ADMIN);

    await passes();
    expect(await getReadOnlyServices(TENANT)).toEqual([]);
    expect(await listGlobalDenyEntries(TENANT, 'mail')).toEqual([]);
    expect(await getUserServiceOverrides(TENANT, USER)).toEqual([]);
  });
});

describe('storage', () => {
  it('refuses with 503 when the check cannot read storage', async () => {
    await passes();
    storageDown = true;
    const err = await refusal();
    expect(err.status).toBe(503);
    expect(err.message).not.toContain('storage unavailable');
  });

  it('does not cache a refusal, so a confirmation takes effect on the next call', async () => {
    await passes();
    tables.delete('UserDenyList');
    await refusal();
    await confirmSettings(TENANT, ADMIN);
    await expect(enforceSettingsIntegrity(TENANT)).resolves.toBeUndefined();
  });

  it('is off when no storage account is configured', async () => {
    const saved = process.env.AZURE_STORAGE_CONNECTION_STRING;
    delete process.env.AZURE_STORAGE_CONNECTION_STRING;
    try {
      storageDown = true;
      await expect(enforceSettingsIntegrity(TENANT)).resolves.toBeUndefined();
    } finally {
      process.env.AZURE_STORAGE_CONNECTION_STRING = saved;
    }
  });
});
