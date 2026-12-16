import { getTableClient } from './storageClient.js';
import { logAccess } from './auditLog.js';
import type { AuditEntry } from './auditLog.js';
import {
  canonicalJson,
  instanceTenantId,
  parseSnapshot,
  readSettingsTables,
  SNAPSHOT_TABLES,
  tablesDigest,
  toEntity,
} from './settingsSnapshot.js';
import type { SettingsSnapshot, SnapshotRow, SnapshotTable, SnapshotTables } from './settingsSnapshot.js';
import { listSnapshotRefs } from './settingsSnapshotStore.js';
import type { SnapshotRef, SnapshotStore } from './settingsSnapshotStore.js';
import { noteSettingsChanged, writeSnapshot } from './settingsBackup.js';
import { normalizeTenantAgentKeyPolicy } from './agentKeys.js';
import type { TenantAgentKeyPolicy } from './agentKeys.js';

/**
 * Point-in-time restore of settings from a snapshot (settingsSnapshot.ts).
 *
 * A restore makes every snapshot table equal to the snapshot: rows the
 * snapshot has are written back as they were, rows it lacks are deleted. It
 * touches nothing else, so sessions, the MSAL cache and agent keys are as they
 * are now: a key revoked or a session signed out after the snapshot stays
 * that way.
 *
 * Before writing, a restore snapshots the current state ('pre-restore') and
 * refuses to start if it cannot, so every restore can itself be undone. It
 * writes the changes that tighten access first and those that loosen it last,
 * one row at a time, each an idempotent upsert or delete. A restore stopped
 * part way leaves the instance no looser than before it started, and running
 * it again recomputes the remaining difference and finishes the job.
 */

export type ChangeKind = 'add' | 'remove' | 'change';

export interface RestoreChange {
  table: SnapshotTable;
  partitionKey: string;
  rowKey: string;
  kind: ChangeKind;
  /** The row now; null when the restore adds it. */
  current: SnapshotRow | null;
  /** The row the restore writes; null when the restore deletes it. */
  restored: SnapshotRow | null;
  /** True when the change gives someone access, or freedom, they do not have now. */
  loosens: boolean;
  /** One line a person can read. */
  summary: string;
}

export interface RestorePlan {
  snapshot: { name: string | null; takenAt: string; reason: string; checksum: string; tenantId: string };
  /** Digest of the settings as they are now; the confirm step must present it back. */
  currentDigest: string;
  changes: RestoreChange[];
  loosening: number;
}

// ── Reading values the way the enforcing code does ───────────────────────────

function parseJsonArray(value: unknown): string[] {
  if (typeof value !== 'string') return [];
  try {
    const parsed = JSON.parse(value) as unknown;
    return Array.isArray(parsed) ? parsed.map(String) : [];
  } catch {
    return [];
  }
}

function prop(row: SnapshotRow | null, name: string): unknown {
  // eslint-disable-next-line security/detect-object-injection -- name is a literal from this module
  return row ? row.properties[name] : undefined;
}

const missing = (a: string[], b: string[]): string[] => a.filter((x) => !b.includes(x));

function subjectOf(partitionKey: string): { subject: string; type: string } {
  const i = partitionKey.lastIndexOf(':');
  return i < 0 ? { subject: partitionKey, type: '' } : { subject: partitionKey.slice(0, i), type: partitionKey.slice(i + 1) };
}

function describeSubject(subject: string): string {
  return subject.startsWith('key:') ? `agent key ${subject.slice(4)}` : `user ${subject}`;
}

type Verdict = { loosens: boolean; summary: string };

// `before` is the row now, `after` the row the restore writes.
type Classifier = (before: SnapshotRow | null, after: SnapshotRow | null, rowKey: string, partitionKey: string) => Verdict;

const DEFAULT_ENABLED_SERVICES = ['mail', 'sharepoint'];
const OUTBOUND_RANK: Record<string, number> = { allow: 0, internal: 1, block: 2 };
const OUTBOUND_CHANNELS = ['calendarInvites', 'eventResponses', 'teamsMessages'];

function outboundRank(row: SnapshotRow | null, channel: string): number {
  const v = prop(row, channel);
  if (v === undefined || v === null) return 0;
  // An unreadable stored mode is enforced as 'block' (outboundPolicy.ts).
  // eslint-disable-next-line security/detect-object-injection -- own-property checked against a constant map
  return typeof v === 'string' && Object.prototype.hasOwnProperty.call(OUTBOUND_RANK, v) ? OUTBOUND_RANK[v] : 2;
}

function agentKeyPolicy(row: SnapshotRow | null): TenantAgentKeyPolicy {
  const raw = prop(row, 'policy');
  try {
    return normalizeTenantAgentKeyPolicy(typeof raw === 'string' ? JSON.parse(raw) as Partial<TenantAgentKeyPolicy> : null);
  } catch {
    return normalizeTenantAgentKeyPolicy(null);
  }
}

function denyEntry(scope: 'global' | 'user'): Classifier {
  return (before, after, _rowKey, partitionKey) => {
    const { subject, type } = subjectOf(partitionKey);
    const path = String(prop(after ?? before, 'path') ?? '');
    const whose = scope === 'global' ? 'global' : `${describeSubject(subject)}'s`;
    if (before && !after) return { loosens: true, summary: `Removes ${whose} ${type} deny entry "${path}"` };
    if (!before && after) return { loosens: false, summary: `Adds ${whose} ${type} deny entry "${path}"` };
    return { loosens: false, summary: `Restores the details of ${whose} ${type} deny entry "${path}"` };
  };
}

const serviceSettings: Classifier = (before, after, rowKey) => {
  if (rowKey === 'enabledServices') {
    const now = before ? parseJsonArray(prop(before, 'services')) : DEFAULT_ENABLED_SERVICES;
    const then = after ? parseJsonArray(prop(after, 'services')) : DEFAULT_ENABLED_SERVICES;
    const enables = missing(then, now);
    const disables = missing(now, then);
    return { loosens: enables.length > 0, summary: `Enabled services: ${enables.length ? `enables ${enables.join(', ')}` : ''}${enables.length && disables.length ? '; ' : ''}${disables.length ? `disables ${disables.join(', ')}` : ''}${!enables.length && !disables.length ? 'no change in effect' : ''}` };
  }
  if (rowKey === 'readOnlyServices') {
    const now = parseJsonArray(prop(before, 'services'));
    const then = parseJsonArray(prop(after, 'services'));
    const freed = missing(now, then);
    return { loosens: freed.length > 0, summary: `Read-only services: ${freed.length ? `makes ${freed.join(', ')} writable` : 'no service becomes writable'}${missing(then, now).length ? `; makes ${missing(then, now).join(', ')} read-only` : ''}` };
  }
  if (rowKey === 'allowedSites') {
    const ids = (row: SnapshotRow | null) => {
      try {
        const parsed = JSON.parse(String(prop(row, 'sites') ?? '[]')) as Array<{ id: string }>;
        return Array.isArray(parsed) ? parsed.map((s) => String(s.id)) : [];
      } catch {
        return [];
      }
    };
    const now = ids(before);
    const then = ids(after);
    // An empty allow-list allows every site.
    const loosens = now.length > 0 && (then.length === 0 || missing(then, now).length > 0);
    return { loosens, summary: then.length === 0 ? 'Allowed SharePoint sites: allows every site' : `Allowed SharePoint sites: ${then.length} site(s)${loosens ? ', including sites not allowed now' : ''}` };
  }
  if (rowKey === 'agentKeyPolicy') {
    const now = agentKeyPolicy(before);
    const then = agentKeyPolicy(after);
    const wider: string[] = [];
    if (then.allowKeys && !now.allowKeys) wider.push('allows agent keys again');
    if (then.ownersMayWiden && !now.ownersMayWiden) wider.push('lets owners widen their keys');
    if (then.maxKeyLifetimeDays > now.maxKeyLifetimeDays) wider.push(`raises the key lifetime cap to ${then.maxKeyLifetimeDays} days`);
    const enabled = missing(now.disabledServices, then.disabledServices);
    if (enabled.length) wider.push(`lets keys use ${enabled.join(', ')}`);
    const writable = missing(now.readOnlyServices, then.readOnlyServices);
    if (writable.length) wider.push(`lets keys write to ${writable.join(', ')}`);
    return { loosens: wider.length > 0, summary: `Tenant agent key policy: ${wider.length ? wider.join('; ') : 'no widening'}` };
  }
  // A setting this build does not know. Treat it as loosening so a person looks.
  return { loosens: true, summary: `Unrecognised setting ${rowKey}` };
};

const userServiceOverrides: Classifier = (before, after, rowKey) => {
  const freed = missing(parseJsonArray(prop(before, 'disabledServices')), parseJsonArray(prop(after, 'disabledServices')));
  return { loosens: freed.length > 0, summary: `Service overrides for user ${rowKey}: ${freed.length ? `re-enables ${freed.join(', ')}` : 'no service re-enabled'}` };
};

const userMailConfig: Classifier = (before, after, rowKey) => {
  const flag = (row: SnapshotRow | null) => {
    try {
      return (JSON.parse(String(prop(row, 'config') ?? '{}')) as { disable_mail_indexing?: unknown }).disable_mail_indexing === true;
    } catch {
      return false;
    }
  };
  const loosens = flag(before) && !flag(after);
  return { loosens, summary: `Mail config for user ${rowKey}: ${loosens ? 're-enables mail access' : flag(after) ? 'mail access disabled' : 'mail access allowed'}` };
};

const userEmailSettings: Classifier = (before, after, rowKey) => {
  const mode = (row: SnapshotRow | null) => (prop(row, 'emailOutputMode') === 'send' ? 'send' : 'draft');
  const loosens = mode(before) === 'draft' && mode(after) === 'send';
  return { loosens, summary: `Email output mode for user ${rowKey}: ${mode(after)}` };
};

const emailOutputModePolicy: Classifier = (before, after, rowKey) => {
  const on = (row: SnapshotRow | null) => prop(row, 'enforceDraft') === true;
  const loosens = on(before) && !on(after);
  const whose = rowKey === '__tenant__' ? 'tenant' : `user ${rowKey}`;
  return { loosens, summary: `Enforced draft mode (${whose}): ${on(after) ? 'on' : 'off'}` };
};

const outboundPolicy: Classifier = (before, after, rowKey) => {
  const wider = OUTBOUND_CHANNELS.filter((c) => outboundRank(after, c) < outboundRank(before, c));
  const whose = rowKey === '__tenant__' ? 'tenant' : `user ${rowKey}`;
  return { loosens: wider.length > 0, summary: `Outbound policy (${whose}): ${wider.length ? `loosens ${wider.join(', ')}` : 'no channel loosened'}` };
};

const CLASSIFIERS: Record<SnapshotTable, Classifier> = {
  GlobalDenyList: denyEntry('global'),
  UserDenyList: denyEntry('user'),
  serviceSettings,
  UserServiceOverrides: userServiceOverrides,
  UserMailConfig: userMailConfig,
  UserEmailSettings: userEmailSettings,
  EmailOutputModePolicy: emailOutputModePolicy,
  OutboundPolicy: outboundPolicy,
};

// ── Planning ─────────────────────────────────────────────────────────────────

const rowId = (r: { partitionKey: string; rowKey: string }) => `${r.partitionKey}\u0000${r.rowKey}`;

/** The changes that turn `current` into `target`, loosening ones flagged. */
export function diffSettings(current: SnapshotTables, target: SnapshotTables): RestoreChange[] {
  const changes: RestoreChange[] = [];
  for (const table of SNAPSHOT_TABLES) {
    // eslint-disable-next-line security/detect-object-injection -- table iterates the SNAPSHOT_TABLES constant
    const now = new Map(current[table].map((r) => [rowId(r), r]));
    // eslint-disable-next-line security/detect-object-injection -- table iterates the SNAPSHOT_TABLES constant
    const then = new Map(target[table].map((r) => [rowId(r), r]));
    // eslint-disable-next-line security/detect-object-injection -- table iterates the SNAPSHOT_TABLES constant
    const classify = CLASSIFIERS[table];
    for (const id of new Set([...now.keys(), ...then.keys()])) {
      const before = now.get(id) ?? null;
      const after = then.get(id) ?? null;
      if (before && after && canonicalJson(before.properties) === canonicalJson(after.properties)) continue;
      const { partitionKey, rowKey } = (after ?? before)!;
      const kind: ChangeKind = !before ? 'add' : !after ? 'remove' : 'change';
      changes.push({ table, partitionKey, rowKey, kind, current: before, restored: after, ...classify(before, after, rowKey, partitionKey) });
    }
  }
  return changes;
}

/** Snapshot newest at or before `at`. */
export function pickSnapshotAt(refs: SnapshotRef[], at: Date): SnapshotRef | null {
  const t = at.getTime();
  return refs.find((r) => Date.parse(r.takenAt) <= t) ?? null;
}

export async function loadSnapshot(store: SnapshotStore, name: string): Promise<SettingsSnapshot> {
  return parseSnapshot(await store.get(name));
}

/** Resolve a point in time to the snapshot that held then. */
export async function findSnapshotAt(store: SnapshotStore, at: Date): Promise<{ ref: SnapshotRef; snapshot: SettingsSnapshot } | null> {
  const ref = pickSnapshotAt(await listSnapshotRefs(store), at);
  if (!ref) return null;
  return { ref, snapshot: await loadSnapshot(store, ref.name) };
}

export async function planRestore(snapshot: SettingsSnapshot, name: string | null): Promise<RestorePlan> {
  const current = await readSettingsTables();
  const changes = diffSettings(current, snapshot.tables);
  return {
    snapshot: { name, takenAt: snapshot.takenAt, reason: snapshot.reason, checksum: snapshot.checksum, tenantId: snapshot.tenantId },
    currentDigest: tablesDigest(current),
    changes,
    loosening: changes.filter((c) => c.loosens).length,
  };
}

// ── Applying ─────────────────────────────────────────────────────────────────

export class RestoreRefused extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'RestoreRefused';
  }
}

export interface RestoreActor {
  tenantId: string;
  userId: string;
  userEmail: string;
  deviceLabel?: string;
  source: AuditEntry['source'];
}

export interface RestoreOptions {
  /** The snapshot's name in the store, for the audit trail; null when read from a file. */
  name: string | null;
  actor: RestoreActor;
  /** Where the pre-restore and post-restore snapshots go. Required. */
  store: SnapshotStore;
  /**
   * The current-state digest the person saw in the preview. When given and the
   * settings have changed since, the restore is refused so nobody confirms a
   * diff that is no longer the one that would run.
   */
  expectedCurrentDigest?: string;
  /** Must be true when any change loosens access. */
  acknowledgeLoosening: boolean;
  /** Accept a snapshot recorded for another tenant. The command's --force; never the console. */
  allowOtherTenant?: boolean;
}

export interface RestoreResult {
  preRestoreSnapshot: string;
  postRestoreSnapshot: string | null;
  applied: number;
  loosening: number;
}

async function ensureTable(table: SnapshotTable): Promise<void> {
  try {
    await getTableClient(table).createTable();
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode !== 409) throw err;
  }
}

async function applyChange(change: RestoreChange): Promise<void> {
  const client = getTableClient(change.table);
  if (change.restored) {
    await client.upsertEntity(toEntity(change.restored) as { partitionKey: string; rowKey: string }, 'Replace');
    return;
  }
  try {
    await client.deleteEntity(change.partitionKey, change.rowKey);
  } catch (err) {
    if ((err as { statusCode?: number }).statusCode !== 404) throw err;
  }
}

function audit(actor: RestoreActor, result: 'allowed' | 'denied', resource: string, reason: string, before?: string, after?: string): void {
  logAccess({
    tenantId: actor.tenantId,
    userId: actor.userId,
    userEmail: actor.userEmail,
    deviceLabel: actor.deviceLabel,
    operation: 'policy.settings.restore',
    resource,
    result,
    reason,
    source: actor.source,
    before,
    after,
  });
}

/**
 * Restore `snapshot`. Throws RestoreRefused when a precondition fails, before
 * anything is written. Any other error leaves a partly applied restore, which
 * is safe as it stands and is finished by running the same restore again.
 */
export async function applyRestore(snapshot: SettingsSnapshot, opts: RestoreOptions): Promise<RestoreResult> {
  const resource = opts.name ?? `snapshot taken ${snapshot.takenAt}`;
  const refuse = (message: string): never => {
    audit(opts.actor, 'denied', resource, message);
    throw new RestoreRefused(message);
  };

  // A document built in memory has not been through parseSnapshot; check it the same way.
  try {
    parseSnapshot(canonicalJson(snapshot));
  } catch (err) {
    refuse(err instanceof Error ? err.message : String(err));
  }
  const tenant = instanceTenantId();
  if (snapshot.tenantId !== tenant && !opts.allowOtherTenant) {
    refuse(`Snapshot was taken for tenant ${snapshot.tenantId}, not this instance's tenant ${tenant}`);
  }

  const plan = await planRestore(snapshot, opts.name);
  if (opts.expectedCurrentDigest && opts.expectedCurrentDigest !== plan.currentDigest) {
    refuse('Settings changed since the preview. Preview the restore again.');
  }
  if (plan.loosening > 0 && !opts.acknowledgeLoosening) {
    refuse(`${plan.loosening} change(s) loosen access and were not acknowledged`);
  }

  let pre: string;
  try {
    pre = (await writeSnapshot(opts.store, 'pre-restore')).name;
  } catch (err) {
    return refuse(`Could not snapshot the current settings first: ${err instanceof Error ? err.message : String(err)}`);
  }

  audit(opts.actor, 'allowed', resource, `restore started: ${plan.changes.length} change(s), ${plan.loosening} loosening`, pre, snapshot.checksum);

  // Tighten first, loosen last: a restore cut short is never looser than where it started.
  const ordered = [...plan.changes.filter((c) => !c.loosens), ...plan.changes.filter((c) => c.loosens)];
  let applied = 0;
  try {
    for (const table of SNAPSHOT_TABLES) await ensureTable(table);
    for (const change of ordered) {
      await applyChange(change);
      applied++;
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    audit(opts.actor, 'denied', resource, `restore stopped after ${applied} of ${ordered.length} change(s): ${message}. Run the same restore again to finish it.`, pre, snapshot.checksum);
    throw err;
  }

  let post: string | null = null;
  try {
    post = (await writeSnapshot(opts.store, 'restore', { operation: 'policy.settings.restore' })).name;
  } catch (err) {
    console.error('[settingsRestore] Post-restore snapshot failed:', err instanceof Error ? err.message : err);
    // Record the restore as a change, so it is retried and alerted on like any other.
    noteSettingsChanged('policy.settings.restore');
  }
  audit(opts.actor, 'allowed', resource, `restore completed: ${applied} change(s), ${plan.loosening} loosening`, pre, post ?? snapshot.checksum);
  return { preRestoreSnapshot: pre, postRestoreSnapshot: post, applied, loosening: plan.loosening };
}
