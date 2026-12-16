/**
 * Settings integrity: refuse Microsoft 365 calls when a deployment that has
 * been configured has lost its settings.
 *
 * Every settings reader treats a missing row as "never configured": no row in
 * GlobalDenyList denies nothing, no readOnlyServices row is an empty list, no
 * OutboundPolicy row is 'allow', no EmailOutputModePolicy row is "not
 * enforced", and every `ensureTable` recreates a deleted table empty. That is
 * right for a new install and wrong after a table is deleted, emptied or
 * restored from the wrong copy: the restrictions disappear and nothing says so.
 * A storage outage is already refused, because those readers throw on anything
 * but a 404. Lost settings are not, because a lost row reads exactly like a
 * row that was never written.
 *
 * So two things are kept per tenant:
 *
 *   A marker, in its own table (DeploymentMarker), outside every settings
 *   table. It says this tenant's settings have been set up, and which of the
 *   rows below it covers.
 *
 *   A row in each settings table that is always there once the marker is
 *   written (SETTINGS_ROWS). For a table holding one tenant-wide row (the
 *   connected services, the outbound policy) it is that row, written with its
 *   default value if the administrator never set one. For a table holding one
 *   row per entry or per user (the deny lists, the per-user overrides) it is a
 *   sentinel row no reader looks at. No path in the server deletes any of
 *   them: clearing a list writes an empty list, and removing a deny entry or a
 *   user's override deletes that entry's row, never the sentinel.
 *
 * With the marker present, a missing row means the table was deleted, emptied
 * or recreated under the server. Microsoft 365 calls for the tenant are then
 * refused, the refusal says why, an alert line is logged, and the admin console
 * shows what is missing. The console itself keeps working, so an administrator
 * can restore the settings and then confirm them (confirmSettings), which
 * writes back whatever is still missing with its default value.
 *
 * With no marker, the tenant is new, or is running a release from before this
 * check. Either way its rows are written (defaults only where a row is absent,
 * so nothing an administrator set is touched) and then the marker. A new
 * install needs no step, and an existing one is not refused on upgrade.
 *
 * What this cannot see: the marker table lost together with the settings (the
 * whole storage account replaced), which reads as a new install, and one user's
 * row lost from a per-user table while the table's sentinel survives.
 */

import type { TableClient } from '@azure/data-tables';
import { getTableClient, isStorageConfigured } from './storageClient.js';
import { DEFAULT_SERVICES } from './serviceSettings.js';
import { DEFAULT_TENANT_AGENT_KEY_POLICY, normalizeTenantAgentKeyPolicy } from './agentKeys.js';
import { TENANT_POLICY_ROW_KEY } from './userEmailSettings.js';

const MARKER_TABLE = 'DeploymentMarker';
const MARKER_ROW_KEY = 'settings';

/** RowKey of the sentinel row in a table that holds one row per entry or user. */
export const SETTINGS_SENTINEL_ROW_KEY = '__settings_sentinel__';

/** How long a passing check is trusted before storage is read again. */
const OK_TTL_MS = 30 * 1000;

/** At most one alert line per tenant in this window, so a refused burst logs once. */
const ALERT_INTERVAL_MS = 5 * 60 * 1000;

export interface SettingsRow {
  /** Stable id, recorded in the marker. */
  id: string;
  table: string;
  partitionKey: (tenantId: string) => string;
  rowKey: string;
  /** What the administrator sees in the console. */
  label: string;
  /** The row written when it is absent: the value a missing row already reads as. */
  seed: () => Record<string, unknown>;
}

function sentinel(): Record<string, unknown> {
  return { sentinel: true, note: 'Settings integrity row. Deleting it refuses Microsoft 365 calls for this tenant.' };
}

/**
 * Every settings row whose loss would lift a restriction. UserEmailSettings is
 * not here: a lost preference reads as 'draft', the stricter mode. Nor is the
 * agentKeys table: a lost key row stops the key working.
 */
export const SETTINGS_ROWS: readonly SettingsRow[] = [
  {
    id: 'enabledServices',
    table: 'serviceSettings',
    partitionKey: (t) => t,
    rowKey: 'enabledServices',
    label: 'Connected services',
    seed: () => ({ services: JSON.stringify(DEFAULT_SERVICES) }),
  },
  {
    id: 'readOnlyServices',
    table: 'serviceSettings',
    partitionKey: (t) => t,
    rowKey: 'readOnlyServices',
    label: 'Read-only services',
    seed: () => ({ services: '[]' }),
  },
  {
    id: 'allowedSites',
    table: 'serviceSettings',
    partitionKey: (t) => t,
    rowKey: 'allowedSites',
    label: 'Allowed sites',
    seed: () => ({ sites: '[]' }),
  },
  {
    id: 'agentKeyPolicy',
    table: 'serviceSettings',
    partitionKey: (t) => t,
    rowKey: 'agentKeyPolicy',
    label: 'Agent key policy',
    seed: () => ({ policy: JSON.stringify(normalizeTenantAgentKeyPolicy(DEFAULT_TENANT_AGENT_KEY_POLICY)) }),
  },
  {
    id: 'outboundPolicy',
    table: 'OutboundPolicy',
    partitionKey: (t) => t,
    rowKey: '__tenant__',
    label: 'Outbound policy',
    // A row with no channel fields reads as 'allow' on every channel.
    seed: () => ({}),
  },
  {
    id: 'emailOutputModePolicy',
    table: 'EmailOutputModePolicy',
    partitionKey: (t) => t,
    rowKey: TENANT_POLICY_ROW_KEY,
    label: 'Email output policy',
    seed: () => ({ enforceDraft: false }),
  },
  {
    id: 'globalDenyList',
    table: 'GlobalDenyList',
    // Entries partition on `<tenant>:<type>`; no type is named `__settings__`.
    partitionKey: (t) => `${t}:__settings__`,
    rowKey: SETTINGS_SENTINEL_ROW_KEY,
    label: 'Global deny list',
    seed: sentinel,
  },
  {
    id: 'userDenyList',
    table: 'UserDenyList',
    // Entries partition on `<subject>:<type>`; this partition ends in a tenant id, never a type.
    partitionKey: (t) => `__settings__:${t}`,
    rowKey: SETTINGS_SENTINEL_ROW_KEY,
    label: 'User and agent key deny lists',
    seed: sentinel,
  },
  {
    id: 'userServiceOverrides',
    table: 'UserServiceOverrides',
    partitionKey: (t) => t,
    rowKey: SETTINGS_SENTINEL_ROW_KEY,
    label: 'Per-user service overrides',
    seed: sentinel,
  },
  {
    id: 'userMailConfig',
    table: 'UserMailConfig',
    partitionKey: (t) => t,
    rowKey: SETTINGS_SENTINEL_ROW_KEY,
    label: 'Per-user mail access',
    seed: sentinel,
  },
];

export interface MissingSetting {
  id: string;
  table: string;
  label: string;
}

export interface SettingsIntegrity {
  /** 'missing' when the marker is present and a row it covers is not. */
  status: 'ok' | 'missing';
  missing: MissingSetting[];
  /** When the marker was first written, or last confirmed. */
  configuredAt?: string;
  confirmedBy?: string;
}

/**
 * Text every refusal starts with. The MCP dispatcher and the REST wrapper
 * return it to the caller as it is.
 */
export const SETTINGS_MISSING_MARKER = "This deployment's settings are missing from storage";

/** A refusal because settings are missing or could not be checked. */
export class SettingsIntegrityError extends Error {
  readonly status: number;
  constructor(message: string, status: number, options?: { cause?: unknown }) {
    super(message, options);
    this.name = 'SettingsIntegrityError';
    this.status = status;
  }
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number }).statusCode;
}

async function ensureTable(client: TableClient): Promise<void> {
  try {
    await client.createTable();
  } catch (err: unknown) {
    if (statusOf(err) !== 409) throw err;
  }
}

interface Marker {
  state: 'stamping' | 'configured';
  rows: string[];
  configuredAt?: string;
  confirmedBy?: string;
}

async function readMarker(tenantId: string): Promise<Marker | null> {
  try {
    const entity = await getTableClient(MARKER_TABLE).getEntity<Record<string, unknown>>(tenantId, MARKER_ROW_KEY);
    let rows: string[] = [];
    try {
      const parsed: unknown = JSON.parse(String(entity.rows ?? '[]'));
      if (Array.isArray(parsed)) rows = parsed.filter((r): r is string => typeof r === 'string');
    } catch { /* an unreadable list covers every row; see below */ }
    // A marker whose list cannot be read is treated as covering every row:
    // the marker says the tenant was configured, so a missing row is refused.
    if (rows.length === 0 && entity.state === 'configured') rows = SETTINGS_ROWS.map((r) => r.id);
    return {
      state: entity.state === 'stamping' ? 'stamping' : 'configured',
      rows,
      configuredAt: typeof entity.configuredAt === 'string' ? entity.configuredAt : undefined,
      confirmedBy: typeof entity.confirmedBy === 'string' ? entity.confirmedBy : undefined,
    };
  } catch (err: unknown) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

async function writeMarker(tenantId: string, marker: Marker): Promise<void> {
  const client = getTableClient(MARKER_TABLE);
  await ensureTable(client);
  await client.upsertEntity({
    partitionKey: tenantId,
    rowKey: MARKER_ROW_KEY,
    state: marker.state,
    rows: JSON.stringify(marker.rows),
    ...(marker.configuredAt ? { configuredAt: marker.configuredAt } : {}),
    ...(marker.confirmedBy ? { confirmedBy: marker.confirmedBy } : {}),
  }, 'Replace');
}

/** True when the row exists. A missing table is a missing row. */
async function rowExists(tenantId: string, row: SettingsRow): Promise<boolean> {
  try {
    await getTableClient(row.table).getEntity(row.partitionKey(tenantId), row.rowKey);
    return true;
  } catch (err: unknown) {
    if (statusOf(err) === 404) return false;
    throw err;
  }
}

/** Write the row with its default value unless it is already there. */
async function seedRow(tenantId: string, row: SettingsRow): Promise<void> {
  const client = getTableClient(row.table);
  await ensureTable(client);
  try {
    await client.createEntity({ partitionKey: row.partitionKey(tenantId), rowKey: row.rowKey, ...row.seed() });
  } catch (err: unknown) {
    // 409: the row is there, written by an administrator or a concurrent seed. Keep it.
    if (statusOf(err) !== 409) throw err;
  }
}

/**
 * Write every row that is absent, then the marker covering all of them. The
 * marker goes first as 'stamping' so a run cut off halfway is finished by the
 * next request rather than read as lost settings.
 */
async function stamp(tenantId: string, previous: Marker | null, confirmedBy?: string): Promise<Marker> {
  const configuredAt = new Date().toISOString();
  if (!previous || previous.state === 'stamping') {
    await writeMarker(tenantId, { state: 'stamping', rows: [], configuredAt });
  }
  for (const row of SETTINGS_ROWS) await seedRow(tenantId, row);
  const marker: Marker = {
    state: 'configured',
    rows: SETTINGS_ROWS.map((r) => r.id),
    configuredAt: confirmedBy || !previous?.configuredAt ? configuredAt : previous.configuredAt,
    confirmedBy: confirmedBy ?? previous?.confirmedBy,
  };
  await writeMarker(tenantId, marker);
  return marker;
}

function describe(row: SettingsRow): MissingSetting {
  return { id: row.id, table: row.table, label: row.label };
}

/**
 * Read the tenant's settings integrity. Writes only to set up a tenant with no
 * marker (a new install or an upgrade) and to add a row a later release added
 * to SETTINGS_ROWS; it never writes over a missing row the marker covers.
 * Throws when storage cannot be read, so callers fail closed.
 */
export async function getSettingsIntegrity(tenantId: string): Promise<SettingsIntegrity> {
  const marker = await readMarker(tenantId);
  if (!marker || marker.state === 'stamping') {
    const stamped = await stamp(tenantId, marker);
    return { status: 'ok', missing: [], configuredAt: stamped.configuredAt, confirmedBy: stamped.confirmedBy };
  }

  const present = await Promise.all(SETTINGS_ROWS.map((row) => rowExists(tenantId, row)));
  const covered = new Set(marker.rows);
  const missing: SettingsRow[] = [];
  const added: SettingsRow[] = [];
  SETTINGS_ROWS.forEach((row, i) => {
    // eslint-disable-next-line security/detect-object-injection -- i indexes the array SETTINGS_ROWS was mapped from
    if (present[i]) return;
    (covered.has(row.id) ? missing : added).push(row);
  });

  if (missing.length > 0) {
    return { status: 'missing', missing: missing.map(describe), configuredAt: marker.configuredAt, confirmedBy: marker.confirmedBy };
  }
  if (SETTINGS_ROWS.some((r) => !covered.has(r.id))) {
    // Rows this release checks that the marker predates. They were never
    // promised, so they are written now rather than refused.
    for (const row of added) await seedRow(tenantId, row);
    await writeMarker(tenantId, { ...marker, rows: SETTINGS_ROWS.map((r) => r.id) });
  }
  return { status: 'ok', missing: [], configuredAt: marker.configuredAt, confirmedBy: marker.confirmedBy };
}

/**
 * An administrator's confirmation, after restoring settings or deciding the
 * lost ones should stay empty: every row still missing is written with its
 * default value, and the marker records who confirmed it.
 */
export async function confirmSettings(tenantId: string, confirmedBy: string): Promise<SettingsIntegrity> {
  const marker = await readMarker(tenantId);
  const before = marker && marker.state === 'configured' ? await getSettingsIntegrity(tenantId) : null;
  const stamped = await stamp(tenantId, marker, confirmedBy);
  okUntil.delete(tenantId);
  lastAlert.delete(tenantId);
  return {
    status: 'ok',
    missing: before?.missing ?? [],
    configuredAt: stamped.configuredAt,
    confirmedBy: stamped.confirmedBy,
  };
}

const okUntil = new Map<string, number>();
const lastAlert = new Map<string, number>();

/** Test hook: forget cached results and alert times. */
export function __resetSettingsIntegrityForTests(): void {
  okUntil.clear();
  lastAlert.clear();
}

function alert(tenantId: string, text: string): void {
  const now = Date.now();
  const last = lastAlert.get(tenantId);
  if (last !== undefined && now - last < ALERT_INTERVAL_MS) return;
  lastAlert.set(tenantId, now);
  // Stable prefix for a log alert rule; see "every call is refused" in docs/operations-runbook.md.
  console.error(`[settings-integrity] ALERT tenant=${tenantId} ${text}`);
}

/**
 * Refuse when the tenant's settings are missing or cannot be checked. Resolves
 * when Microsoft 365 calls may proceed. A pass is cached for a short while per
 * tenant; a refusal never is, so a restore takes effect on the next call.
 *
 * Off when no storage account is configured (the local emulator), the same
 * condition under which the session store skips its own table setup.
 */
export async function enforceSettingsIntegrity(tenantId: string): Promise<void> {
  if (!isStorageConfigured()) return;
  const until = okUntil.get(tenantId);
  if (until !== undefined && until > Date.now()) return;

  let integrity: SettingsIntegrity;
  try {
    integrity = await getSettingsIntegrity(tenantId);
  } catch (err: unknown) {
    throw new SettingsIntegrityError(
      "This deployment's settings could not be checked, so the call was refused. Try again shortly.",
      503,
      { cause: err },
    );
  }
  if (integrity.status === 'ok') {
    okUntil.set(tenantId, Date.now() + OK_TTL_MS);
    return;
  }
  const names = integrity.missing.map((m) => m.label).join(', ');
  alert(tenantId, `settings missing: ${integrity.missing.map((m) => `${m.table}/${m.id}`).join(', ')}`);
  throw new SettingsIntegrityError(
    `${SETTINGS_MISSING_MARKER} (${names}), so Microsoft 365 calls are refused until an administrator ` +
    'restores them or confirms them in the admin console.',
    403,
  );
}
