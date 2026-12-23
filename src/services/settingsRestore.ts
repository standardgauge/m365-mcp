import { getTableClient } from './storageClient.js';
import { logAccess } from './auditLog.js';
import type { AuditEntry } from './auditLog.js';
import {
  canonicalJson,
  instanceTenantId,
  parseSnapshot,
  readSettingsTables,
  rowEtagKey,
  SNAPSHOT_TABLES,
  tablesDigest,
  toEntity,
  toSnapshotRow,
} from './settingsSnapshot.js';
import type { SettingsSnapshot, SnapshotRow, SnapshotTable, SnapshotTables } from './settingsSnapshot.js';
import { listSnapshotRefs } from './settingsSnapshotStore.js';
import type { SnapshotRef, SnapshotStore } from './settingsSnapshotStore.js';
import { noteSettingsChanged, writeSnapshot } from './settingsBackup.js';
import { normalizeTenantAgentKeyPolicy } from './agentKeys.js';
import { canonicalizePath, normalizeLabelId } from './denyList.js';
import { acquireRestoreLock, SettingsLeaseLost, SettingsLocked } from './settingsWriteLock.js';
import type { SettingsLease } from './settingsWriteLock.js';
import type { TenantAgentKeyPolicy } from './agentKeys.js';
import { notePolicyChanged } from './changeFeed/policyRevision.js';

/**
 * Point-in-time restore of settings from a snapshot (settingsSnapshot.ts).
 *
 * A restore makes every snapshot table equal to the snapshot: rows the
 * snapshot has are written back as they were, rows it lacks are deleted. It
 * touches nothing else, so sessions, the MSAL cache and agent keys are as they
 * are now: a key revoked or a session signed out after the snapshot stays
 * that way.
 *
 * A restore holds the cross-replica settings lease (settingsWriteLock.ts)
 * while it plans and writes, so settings writes on every replica, and any
 * other restore, are refused until it ends. Under the lease it reads the settings again and checks
 * them against the digest the preview showed, writes each row on the
 * condition that it is still as it read it, and reads everything back at the
 * end. A change that slips in anyway stops the restore with an error, never a
 * silent mix of the snapshot and the newer change.
 *
 * The restore renews the lease as it goes and confirms it still holds it
 * before every write (assertHeld); a restore whose lease was lost stops.
 *
 * Before writing, a restore snapshots the current state ('pre-restore') and
 * refuses to start if it cannot, so every restore can itself be undone. It
 * writes the changes that tighten access first and those that loosen it last,
 * one row at a time, each an idempotent upsert or delete. A restore stopped
 * before it sent its first loosening write is no looser than where it
 * started. One stopped after that may have applied some of the loosening
 * changes the person acknowledged and not the rest, so it can be looser than
 * where it started; RestoreProgress says how many landed, and whether the
 * write it stopped on failed without a definite answer (a write whose
 * response was lost may still have committed), and the console and the
 * command say so.
 * Either way, running it again recomputes the remaining difference and
 * finishes the job, and the pre-restore snapshot undoes it.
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
//
// The services that enforce these settings parse a stored JSON value with a
// bare JSON.parse and let a failure throw, which denies the request: an
// unreadable value is enforced as restricted. The classifiers below read it
// the same way, as UNREADABLE rather than as an empty, permissive value, so a
// restore that replaces an unreadable value is flagged as loosening.

const UNREADABLE = Symbol('unreadable');
type Readable<T> = T | typeof UNREADABLE;

function prop(row: SnapshotRow | null, name: string): unknown {
  // eslint-disable-next-line security/detect-object-injection -- name is a literal from this module
  return row ? row.properties[name] : undefined;
}

/** A row's JSON property, parsed as the enforcing code parses it. */
function jsonProp(row: SnapshotRow, name: string): Readable<unknown> {
  const raw = prop(row, name);
  if (typeof raw !== 'string') return UNREADABLE;
  try {
    return JSON.parse(raw) as unknown;
  } catch {
    return UNREADABLE;
  }
}

/** A JSON list property; `absent` is what the enforcing code uses when there is no row. */
function listProp(row: SnapshotRow | null, name: string, absent: string[]): Readable<string[]> {
  if (!row) return absent;
  const v = jsonProp(row, name);
  return Array.isArray(v) ? v.map(String) : UNREADABLE;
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

/**
 * The verdict when one side cannot be read. An unreadable value now is
 * enforced as restricted, so replacing it may give access back and always
 * needs acknowledging. Writing an unreadable value back restricts, so it does
 * not loosen.
 */
function unreadable(label: string, now: Readable<unknown>): Verdict {
  return now === UNREADABLE
    ? { loosens: true, summary: `${label}: the current value cannot be read and is enforced as restricted; the restore replaces it and may give access back` }
    : { loosens: false, summary: `${label}: writes back a value that cannot be read, which is enforced as restricted` };
}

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

// getTenantAgentKeyPolicy: no row is the default policy; any parseable JSON is
// normalised; a value JSON.parse rejects throws.
function agentKeyPolicy(row: SnapshotRow | null): Readable<TenantAgentKeyPolicy> {
  if (!row) return normalizeTenantAgentKeyPolicy(null);
  const v = jsonProp(row, 'policy');
  return v === UNREADABLE ? UNREADABLE : normalizeTenantAgentKeyPolicy(v as Partial<TenantAgentKeyPolicy> | null);
}

// What a deny row denies, read the way loadDeniedPaths and its callers read
// it: only `path` is enforced. A path that is not a string makes the matcher
// throw, and every caller fails closed on the throw, so it is UNREADABLE.
// Folder-style paths are matched canonicalised and case-insensitive; a label
// entry is its normalised label id, and one that is not a label id is ignored
// (labelPolicy.ts), so it denies nothing (null).
function deniedValue(row: SnapshotRow, type: string): Readable<string | null> {
  const path = prop(row, 'path');
  if (typeof path !== 'string') return UNREADABLE;
  return type === 'label' ? normalizeLabelId(path) : canonicalizePath(path).toLowerCase();
}

function denyEntry(scope: 'global' | 'user'): Classifier {
  return (before, after, _rowKey, partitionKey) => {
    const { subject, type } = subjectOf(partitionKey);
    const shown = (row: SnapshotRow | null) => String(prop(row, 'path') ?? '');
    const path = shown(after ?? before);
    const whose = scope === 'global' ? 'global' : `${describeSubject(subject)}'s`;
    if (before && !after) return { loosens: true, summary: `Removes ${whose} ${type} deny entry "${shown(before)}"` };
    if (!before && after) return { loosens: false, summary: `Adds ${whose} ${type} deny entry "${path}"` };
    // Same row, so the row key is unchanged, but enforcement reads `path`, not
    // the row key: a restore that rewrites `path` stops denying the old value.
    const now = deniedValue(before!, type);
    const then = deniedValue(after!, type);
    const label = `${whose[0].toUpperCase()}${whose.slice(1)} ${type} deny entry "${shown(before)}"`;
    if (now === UNREADABLE || then === UNREADABLE) return unreadable(label, now);
    if (now === then || now === null) return { loosens: false, summary: `Restores the details of ${whose} ${type} deny entry "${path}"` };
    return { loosens: true, summary: `${label}: replaces the denied path with "${shown(after)}", so "${shown(before)}" is no longer denied by it` };
  };
}

function siteIds(row: SnapshotRow | null): Readable<string[]> {
  if (!row) return [];
  const v = jsonProp(row, 'sites');
  if (!Array.isArray(v)) return UNREADABLE;
  return v.map((s) => String((s as { id?: unknown } | null)?.id));
}

const serviceSettings: Classifier = (before, after, rowKey) => {
  if (rowKey === 'enabledServices') {
    const now = listProp(before, 'services', DEFAULT_ENABLED_SERVICES);
    const then = listProp(after, 'services', DEFAULT_ENABLED_SERVICES);
    if (now === UNREADABLE || then === UNREADABLE) return unreadable('Enabled services', now);
    const enables = missing(then, now);
    const disables = missing(now, then);
    return { loosens: enables.length > 0, summary: `Enabled services: ${enables.length ? `enables ${enables.join(', ')}` : ''}${enables.length && disables.length ? '; ' : ''}${disables.length ? `disables ${disables.join(', ')}` : ''}${!enables.length && !disables.length ? 'no change in effect' : ''}` };
  }
  if (rowKey === 'readOnlyServices') {
    const now = listProp(before, 'services', []);
    const then = listProp(after, 'services', []);
    if (now === UNREADABLE || then === UNREADABLE) return unreadable('Read-only services', now);
    const freed = missing(now, then);
    return { loosens: freed.length > 0, summary: `Read-only services: ${freed.length ? `makes ${freed.join(', ')} writable` : 'no service becomes writable'}${missing(then, now).length ? `; makes ${missing(then, now).join(', ')} read-only` : ''}` };
  }
  if (rowKey === 'allowedSites') {
    const now = siteIds(before);
    const then = siteIds(after);
    if (now === UNREADABLE || then === UNREADABLE) return unreadable('Allowed SharePoint sites', now);
    // An empty allow-list allows every site.
    const loosens = now.length > 0 && (then.length === 0 || missing(then, now).length > 0);
    return { loosens, summary: then.length === 0 ? 'Allowed SharePoint sites: allows every site' : `Allowed SharePoint sites: ${then.length} site(s)${loosens ? ', including sites not allowed now' : ''}` };
  }
  if (rowKey === 'agentKeyPolicy') {
    const now = agentKeyPolicy(before);
    const then = agentKeyPolicy(after);
    if (now === UNREADABLE || then === UNREADABLE) return unreadable('Tenant agent key policy', now);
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
  const now = listProp(before, 'disabledServices', []);
  const then = listProp(after, 'disabledServices', []);
  if (now === UNREADABLE || then === UNREADABLE) return unreadable(`Service overrides for user ${rowKey}`, now);
  const freed = missing(now, then);
  return { loosens: freed.length > 0, summary: `Service overrides for user ${rowKey}: ${freed.length ? `re-enables ${freed.join(', ')}` : 'no service re-enabled'}` };
};

// isMailIndexingDisabled: no row allows mail; a config that does not parse to
// an object throws, and the throw is enforced as disabled.
function mailDisabled(row: SnapshotRow | null): Readable<boolean> {
  if (!row) return false;
  const v = jsonProp(row, 'config');
  if (v === UNREADABLE || typeof v !== 'object' || v === null) return UNREADABLE;
  return (v as { disable_mail_indexing?: unknown }).disable_mail_indexing === true;
}

const userMailConfig: Classifier = (before, after, rowKey) => {
  const now = mailDisabled(before);
  const then = mailDisabled(after);
  if (now === UNREADABLE || then === UNREADABLE) return unreadable(`Mail config for user ${rowKey}`, now);
  const loosens = now && !then;
  return { loosens, summary: `Mail config for user ${rowKey}: ${loosens ? 're-enables mail access' : then ? 'mail access disabled' : 'mail access allowed'}` };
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
  return planFrom(await readSettingsTables(), snapshot, name);
}

function planFrom(current: SnapshotTables, snapshot: SettingsSnapshot, name: string | null): RestorePlan {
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

/** How far a restore got before it stopped. */
export interface RestoreProgress {
  applied: number;
  total: number;
  /** Loosening changes written before it stopped. */
  looseningApplied: number;
  /** Loosening changes in the whole restore. */
  looseningTotal: number;
  /**
   * The change whose write failed without a definite answer from storage
   * (a lost response, a timeout, a server error), or null when none did.
   * Such a write may have committed, so it is not counted in `applied` but
   * is not assumed to be absent either.
   */
  uncertain: 'tightening' | 'loosening' | null;
}

/**
 * What a restore that stopped part way has left, in words for a person: when
 * any loosening change landed, that settings may be looser than before it
 * started. The console and the restore command both show it.
 */
export function describeStoppedRestore(progress: RestoreProgress | undefined): string {
  if (!progress) return 'The restore may be partly applied.';
  const { applied, total, looseningApplied, looseningTotal, uncertain } = progress;
  const maybe = uncertain === null ? '' : ` One more, which ${uncertain === 'loosening' ? 'loosens' : 'tightens'} access, failed without a definite answer from storage and may have landed.`;
  const head = `The restore stopped after ${applied} of ${total} change(s)`;
  if (looseningApplied === 0 && uncertain !== 'loosening') return `${head}, before any change that loosens access, so settings are no looser than before it started.${maybe}`;
  if (looseningApplied === 0) return `${head}, before any change that loosens access had certainly landed.${maybe} So settings may now be looser than before it started.`;
  return `${head}, including ${looseningApplied} of the ${looseningTotal} acknowledged change(s) that loosen access, so settings may now be looser than before it started.${maybe}`;
}

/** The restore progress an error thrown by applyRestore carries, once it has started writing. */
export function restoreProgressOf(err: unknown): RestoreProgress | undefined {
  return (err as { restoreProgress?: RestoreProgress } | null)?.restoreProgress;
}

/** A row changed under a running restore; the restore stopped rather than overwrite it. */
export class RestoreInterrupted extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'RestoreInterrupted';
  }
}

// Every write is conditional on the row being as the restore read it under
// the lease: an update or delete carries the row's ETag, an add must find no
// row. A failed condition means some other writer got in, so stop.
//
// A failed condition is not proof the write did not land, though. The storage
// client retries a request whose response was lost, and when the first attempt
// committed, the resend is the one refused: an add finds the row it just
// wrote (409), an update or delete finds the ETag its first attempt changed
// (412), a delete finds no row (404). So on a refusal the row is read back. If
// it is already what the restore meant to write, the write landed and counts
// as applied. If it cannot be read, the original error is thrown as it is, and
// the caller counts the write as uncertain. Only a row that is readable and
// not what the restore wrote is a definite conflict.
async function applyChange(change: RestoreChange, etags: Map<string, string>): Promise<void> {
  const client = getTableClient(change.table);
  const etag = etags.get(rowEtagKey(change.table, change.partitionKey, change.rowKey));
  const where = `${change.table} ${change.partitionKey}/${change.rowKey}`;
  const conflict = async (err: unknown): Promise<void> => {
    const status = (err as { statusCode?: number }).statusCode;
    if (status !== 409 && status !== 412 && status !== 404) throw err;
    let now: SnapshotRow | null;
    try {
      now = toSnapshotRow(await client.getEntity(change.partitionKey, change.rowKey) as Record<string, unknown>);
    } catch (readErr) {
      if ((readErr as { statusCode?: number }).statusCode !== 404) throw err;
      now = null;
    }
    const intended = change.restored;
    if (now === null ? intended === null : intended !== null && canonicalJson(now.properties) === canonicalJson(intended.properties)) return;
    throw new RestoreInterrupted(`${where} changed while the restore was running`);
  };
  if (change.restored) {
    const entity = toEntity(change.restored) as { partitionKey: string; rowKey: string };
    if (!change.current) {
      await client.createEntity(entity).catch(conflict);
      return;
    }
    if (!etag) throw new RestoreInterrupted(`${where} has no ETag to write against`);
    await client.updateEntity(entity, 'Replace', { etag }).catch(conflict);
    return;
  }
  if (!etag) throw new RestoreInterrupted(`${where} has no ETag to write against`);
  await client.deleteEntity(change.partitionKey, change.rowKey, { etag }).catch(conflict);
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
 * anything is written. Any other error leaves a partly applied restore: the
 * error carries its RestoreProgress (restoreProgressOf), which says whether
 * any loosening change landed. Running the same restore again finishes it.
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

  let lease: SettingsLease;
  try {
    lease = await acquireRestoreLock(opts.actor.userEmail || opts.actor.userId);
  } catch (err) {
    if (err instanceof SettingsLocked) return refuse(err.message);
    throw err;
  }
  try {
    return await applyUnderLease(snapshot, opts, resource, refuse, lease);
  } finally {
    await lease.release();
  }
}

async function applyUnderLease(
  snapshot: SettingsSnapshot,
  opts: RestoreOptions,
  resource: string,
  refuse: (message: string) => never,
  lease: SettingsLease,
): Promise<RestoreResult> {
  // Read under the lease: this is the state the writes are conditioned on.
  const etags = new Map<string, string>();
  const plan = planFrom(await readSettingsTables(etags), snapshot, opts.name);
  if (opts.expectedCurrentDigest && opts.expectedCurrentDigest !== plan.currentDigest) {
    refuse('Settings changed since the preview. Preview the restore again.');
  }
  if (plan.loosening > 0 && !opts.acknowledgeLoosening) {
    refuse(`${plan.loosening} change(s) loosen access and were not acknowledged`);
  }

  let pre: string;
  try {
    pre = (await writeSnapshot(opts.store, 'pre-restore', { lease })).name;
  } catch (err) {
    return refuse(`Could not snapshot the current settings first: ${err instanceof Error ? err.message : String(err)}`);
  }

  audit(opts.actor, 'allowed', resource, `restore started: ${plan.changes.length} change(s), ${plan.loosening} loosening`, pre, snapshot.checksum);

  // Tighten first, loosen last: a restore cut short before it sends its
  // first loosening write is no looser than where it started.
  const ordered = [...plan.changes.filter((c) => !c.loosens), ...plan.changes.filter((c) => c.loosens)];
  let applied = 0;
  let looseningApplied = 0;
  // The change being written. Only RestoreInterrupted from applyChange (a
  // failed condition, with the row read back and found not to be what the
  // restore wrote) proves it did not commit; any other failure of its write
  // leaves it uncertain.
  let inFlight: RestoreChange | null = null;
  let uncertain: RestoreProgress['uncertain'] = null;
  try {
    for (const table of SNAPSHOT_TABLES) await ensureTable(table);
    for (const change of ordered) {
      // Renewed before every write: past a lost lease, writers are let back in.
      await lease.assertHeld();
      inFlight = change;
      await applyChange(change, etags);
      inFlight = null;
      applied++;
      if (change.loosens) looseningApplied++;
    }
    await lease.assertHeld();
    // A writer that passed its lease check just before the lease was taken can
    // land on a row the restore did not touch. Read back and compare.
    const left = diffSettings(await readSettingsTables(), snapshot.tables);
    if (left.length > 0) {
      throw new RestoreInterrupted(`${left.length} setting(s) changed while the restore was running (${left.slice(0, 3).map((c) => `${c.table} ${c.partitionKey}/${c.rowKey}`).join(', ')}${left.length > 3 ? ', ...' : ''})`);
    }
  } catch (err) {
    if (inFlight && !(err instanceof RestoreInterrupted)) uncertain = inFlight.loosens ? 'loosening' : 'tightening';
    const progress: RestoreProgress = { applied, total: ordered.length, looseningApplied, looseningTotal: plan.loosening, uncertain };
    const message = err instanceof Error ? err.message : String(err);
    const stoppedEarly = err instanceof RestoreInterrupted || err instanceof SettingsLeaseLost;
    const next = stoppedEarly ? 'Preview the restore again and confirm the new diff.' : 'Run the same restore again to finish it.';
    audit(opts.actor, 'denied', resource, `restore stopped: ${message}. ${describeStoppedRestore(progress)} ${next}`, pre, snapshot.checksum);
    // Whatever was written is a settings change like any other: snapshot it.
    // With the lease lost, the marker alone is recorded and the next check catches up.
    if (applied > 0 || uncertain) {
      await noteSettingsChanged('policy.settings.restore', lease);
      await notePolicyChanged('policy.settings.restore');
    }
    if (err && typeof err === 'object') Object.assign(err, { restoreProgress: progress });
    throw err;
  }

  if (applied > 0) await notePolicyChanged('policy.settings.restore');
  let post: string | null = null;
  try {
    post = (await writeSnapshot(opts.store, 'restore', { operation: 'policy.settings.restore', lease })).name;
  } catch (err) {
    console.error('[settingsRestore] Post-restore snapshot failed:', err instanceof Error ? err.message : err);
    // Record the restore as a change, so it is retried and alerted on like any other.
    await noteSettingsChanged('policy.settings.restore', lease);
  }
  audit(opts.actor, 'allowed', resource, `restore completed: ${applied} change(s), ${plan.loosening} loosening`, pre, post ?? snapshot.checksum);
  return { preRestoreSnapshot: pre, postRestoreSnapshot: post, applied, loosening: plan.loosening };
}
