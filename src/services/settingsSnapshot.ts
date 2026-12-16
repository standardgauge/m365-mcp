import { createHash } from 'crypto';
import { getTableClient } from './storageClient.js';

/**
 * A settings snapshot: every row of every table that holds policy or a
 * per-person setting, as one JSON document. Table Storage has no backup and no
 * point-in-time restore, and the data is small, so the server writes a whole
 * copy every time it changes (settingsBackup.ts) and can put any copy back
 * (settingsRestore.ts). docs/settings-backup.md describes the design.
 *
 * What is in a snapshot is the list below and nothing else. Sessions, the MSAL
 * cache, install nonces, agent keys and the audit log stay out: they are
 * credentials or history, not settings, and restoring any of them would bring
 * back a signed-out session or a revoked key. Per-key deny entries are in,
 * because they live in UserDenyList and can only narrow what a key reaches.
 */
export const SNAPSHOT_TABLES = [
  'GlobalDenyList',
  'UserDenyList',
  'serviceSettings',
  'UserServiceOverrides',
  'UserMailConfig',
  'UserEmailSettings',
  'EmailOutputModePolicy',
  'OutboundPolicy',
] as const;

export type SnapshotTable = (typeof SNAPSHOT_TABLES)[number];

export const SNAPSHOT_FORMAT = 'm365-mcp/settings-snapshot';
/**
 * Bump when the document's shape or the meaning of a table changes. A restore
 * refuses a version it does not know rather than guess at it.
 */
export const SNAPSHOT_SCHEMA_VERSION = 1;

export type SnapshotReason = 'change' | 'startup' | 'periodic' | 'catch-up' | 'pre-restore' | 'restore' | 'manual';

/** A typed Table Storage value the SDK hands back as an object (Int64, DateTime, Guid, Binary). */
export interface TypedValue { value: string; type: string }

export type SnapshotValue = string | number | boolean | null | TypedValue;

export interface SnapshotRow {
  partitionKey: string;
  rowKey: string;
  properties: Record<string, SnapshotValue>;
}

export type SnapshotTables = Record<SnapshotTable, SnapshotRow[]>;

export interface SettingsSnapshot {
  format: typeof SNAPSHOT_FORMAT;
  schemaVersion: number;
  /** When capture started. Every change written before this is in the snapshot. */
  takenAt: string;
  reason: SnapshotReason;
  /** The audit operation that triggered a change snapshot, when there was one. */
  operation?: string;
  /** The Entra tenant the instance serves; a restore refuses another tenant's snapshot. */
  tenantId: string;
  tables: SnapshotTables;
  /** `sha256:<hex>` over the canonical JSON of every other field. */
  checksum: string;
}

// Row properties the service owns or the SDK adds. Never part of a setting.
const SYSTEM_PROPERTIES = new Set(['partitionKey', 'rowKey', 'etag', 'timestamp', 'Timestamp', 'odata.etag', 'odata.metadata']);

function isTypedValue(v: unknown): v is TypedValue {
  return typeof v === 'object' && v !== null
    && typeof (v as TypedValue).value === 'string' && typeof (v as TypedValue).type === 'string';
}

/** One entity as the SDK returns it, reduced to its settings and keys. */
export function toSnapshotRow(entity: Record<string, unknown>): SnapshotRow {
  const properties: Record<string, SnapshotValue> = {};
  for (const [name, value] of Object.entries(entity)) {
    if (SYSTEM_PROPERTIES.has(name) || name.startsWith('odata.')) continue;
    if (value === null || typeof value === 'string' || typeof value === 'number' || typeof value === 'boolean') {
      // eslint-disable-next-line security/detect-object-injection -- name is a key of the entity being copied
      properties[name] = value;
    } else if (value instanceof Date) {
      // eslint-disable-next-line security/detect-object-injection -- name is a key of the entity being copied
      properties[name] = { value: value.toISOString(), type: 'DateTime' };
    } else if (isTypedValue(value)) {
      // eslint-disable-next-line security/detect-object-injection -- name is a key of the entity being copied
      properties[name] = { value: value.value, type: value.type };
    } else if (value !== undefined) {
      throw new Error(`Unsupported value for property ${name}`);
    }
  }
  return { partitionKey: String(entity.partitionKey), rowKey: String(entity.rowKey), properties };
}

/** The entity to write back for a snapshot row. */
export function toEntity(row: SnapshotRow): Record<string, unknown> {
  return { ...row.properties, partitionKey: row.partitionKey, rowKey: row.rowKey };
}

function compareRows(a: SnapshotRow, b: SnapshotRow): number {
  if (a.partitionKey !== b.partitionKey) return a.partitionKey < b.partitionKey ? -1 : 1;
  if (a.rowKey !== b.rowKey) return a.rowKey < b.rowKey ? -1 : 1;
  return 0;
}

function isMissingTable(err: unknown): boolean {
  const e = err as { statusCode?: number; code?: string } | null;
  return e?.statusCode === 404 || e?.code === 'TableNotFound';
}

/** The key readSettingsTables files a row's ETag under. */
export function rowEtagKey(table: SnapshotTable, partitionKey: string, rowKey: string): string {
  return `${table}\u0000${partitionKey}\u0000${rowKey}`;
}

/**
 * Every row of one table, sorted. A table that does not exist yet is empty.
 * Pass `etags` to collect each row's ETag, keyed by rowEtagKey.
 */
export async function readTable(table: SnapshotTable, etags?: Map<string, string>): Promise<SnapshotRow[]> {
  const client = getTableClient(table);
  const rows: SnapshotRow[] = [];
  try {
    for await (const entity of client.listEntities()) {
      const row = toSnapshotRow(entity as Record<string, unknown>);
      rows.push(row);
      if (etags && typeof entity.etag === 'string') etags.set(rowEtagKey(table, row.partitionKey, row.rowKey), entity.etag);
    }
  } catch (err) {
    if (!isMissingTable(err)) throw err;
  }
  return rows.sort(compareRows);
}

/** Read every snapshot table, collecting row ETags into `etags` when given. */
export async function readSettingsTables(etags?: Map<string, string>): Promise<SnapshotTables> {
  const out = {} as SnapshotTables;
  // Sequential: the tables are small, and one at a time keeps the read gentle on storage.
  for (const table of SNAPSHOT_TABLES) {
    // eslint-disable-next-line security/detect-object-injection -- table iterates the SNAPSHOT_TABLES constant
    out[table] = await readTable(table, etags);
  }
  return out;
}

/**
 * JSON with object keys sorted at every level, so the same settings always
 * serialise to the same bytes and the checksum compares state, not key order.
 */
export function canonicalJson(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map((v) => canonicalJson(v === undefined ? null : v)).join(',')}]`;
  const entries = Object.entries(value as Record<string, unknown>)
    .filter(([, v]) => v !== undefined)
    .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
  return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonicalJson(v)}`).join(',')}}`;
}

function sha256(text: string): string {
  return `sha256:${createHash('sha256').update(text, 'utf8').digest('hex')}`;
}

/** Digest of the settings alone, ignoring when and why they were captured. */
export function tablesDigest(tables: SnapshotTables): string {
  return sha256(canonicalJson(tables));
}

function documentChecksum(doc: Omit<SettingsSnapshot, 'checksum'>): string {
  return sha256(canonicalJson(doc));
}

export function buildSnapshot(
  tables: SnapshotTables,
  meta: { takenAt: string; reason: SnapshotReason; operation?: string; tenantId: string },
): SettingsSnapshot {
  const body: Omit<SettingsSnapshot, 'checksum'> = {
    format: SNAPSHOT_FORMAT,
    schemaVersion: SNAPSHOT_SCHEMA_VERSION,
    takenAt: meta.takenAt,
    reason: meta.reason,
    ...(meta.operation ? { operation: meta.operation } : {}),
    tenantId: meta.tenantId,
    tables,
  };
  return { ...body, checksum: documentChecksum(body) };
}

/** The tenant this instance serves, recorded in each snapshot. */
export function instanceTenantId(): string {
  return process.env.AZURE_TENANT_ID?.trim() || 'unknown';
}

/** How many times a capture reads the settings again when they changed under it. */
const CAPTURE_ATTEMPTS = 5;

/** Every row's ETag, keyed and sorted, so two reads compare as one string. */
function etagFingerprint(etags: Map<string, string>): string {
  return canonicalJson([...etags.entries()].sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0)));
}

/**
 * Capture the current settings as they stood at one instant, `takenAt`.
 *
 * The tables are separate and read one after another, so a single read is
 * not a point in time: a write landing part way through could be in one
 * table's rows and missing from another's. So the capture reads every table
 * twice, collecting each row's ETag, and keeps the result only when both
 * reads agree row for row and ETag for ETag. Every write gives a row a new
 * ETag, even one that puts a value back, so agreement means no table changed
 * between its two reads; `takenAt` is recorded between them, so each table
 * held exactly these rows at that instant. A write that lands in between
 * makes the reads differ, and the capture starts again, up to
 * CAPTURE_ATTEMPTS times before it gives up and throws.
 *
 * This holds whether or not the caller holds the settings lease: the lease
 * keeps the retries rare and ties a change snapshot to its change, and this
 * keeps every snapshot a real state of the settings even when something
 * writes without the lease (an edit made directly in storage, or a holder
 * that lost its lease with a request in flight).
 */
export async function captureSnapshot(
  reason: SnapshotReason,
  opts: { operation?: string; now?: () => Date } = {},
): Promise<SettingsSnapshot> {
  const now = opts.now ?? (() => new Date());
  for (let attempt = 0; attempt < CAPTURE_ATTEMPTS; attempt++) {
    const firstEtags = new Map<string, string>();
    const first = await readSettingsTables(firstEtags);
    const takenAt = now().toISOString();
    const secondEtags = new Map<string, string>();
    const second = await readSettingsTables(secondEtags);
    if (tablesDigest(first) === tablesDigest(second) && etagFingerprint(firstEtags) === etagFingerprint(secondEtags)) {
      return buildSnapshot(second, { takenAt, reason, operation: opts.operation, tenantId: instanceTenantId() });
    }
  }
  throw new Error(`Settings kept changing while the ${reason} snapshot read them (${CAPTURE_ATTEMPTS} attempts)`);
}

/**
 * Parse and check a snapshot document: its format, a schema version this
 * build understands, every expected table and nothing else, and the checksum.
 * Throws with the reason on any mismatch; a restore never proceeds on a
 * document it could not fully verify.
 */
export function parseSnapshot(text: string): SettingsSnapshot {
  let doc: SettingsSnapshot;
  try {
    doc = JSON.parse(text) as SettingsSnapshot;
  } catch {
    throw new Error('Snapshot is not valid JSON');
  }
  if (!doc || typeof doc !== 'object' || doc.format !== SNAPSHOT_FORMAT) throw new Error('Not a settings snapshot');
  if (doc.schemaVersion !== SNAPSHOT_SCHEMA_VERSION) {
    throw new Error(`Snapshot schema version ${String(doc.schemaVersion)} is not supported by this build (expects ${SNAPSHOT_SCHEMA_VERSION})`);
  }
  if (typeof doc.takenAt !== 'string' || Number.isNaN(Date.parse(doc.takenAt))) throw new Error('Snapshot has no valid takenAt');
  if (!doc.tables || typeof doc.tables !== 'object') throw new Error('Snapshot has no tables');
  const names = Object.keys(doc.tables).sort();
  const expected = [...SNAPSHOT_TABLES].sort();
  if (canonicalJson(names) !== canonicalJson(expected)) {
    throw new Error(`Snapshot tables ${names.join(', ')} do not match ${expected.join(', ')}`);
  }
  for (const table of SNAPSHOT_TABLES) {
    // eslint-disable-next-line security/detect-object-injection -- table iterates the SNAPSHOT_TABLES constant
    const rows = doc.tables[table];
    if (!Array.isArray(rows)) throw new Error(`Snapshot table ${table} is not a list`);
    for (const row of rows) {
      if (typeof row?.partitionKey !== 'string' || typeof row?.rowKey !== 'string' || typeof row?.properties !== 'object' || row.properties === null) {
        throw new Error(`Snapshot table ${table} has a malformed row`);
      }
    }
  }
  const { checksum, ...body } = doc;
  if (typeof checksum !== 'string' || checksum !== documentChecksum(body)) {
    throw new Error('Snapshot checksum does not match its contents');
  }
  return doc;
}
