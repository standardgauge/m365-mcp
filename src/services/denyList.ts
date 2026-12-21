import { TableClient, TableEntity, odata } from '@azure/data-tables';
import { getTableClient as getStorageTableClient } from './storageClient.js';
import { settleSettingsMutations, withSettingsWrite } from './settingsBackup.js';
import { currentAgentKeyId } from './clientAddress.js';

const GLOBAL_TABLE = 'GlobalDenyList';
const USER_TABLE = 'UserDenyList';

/**
 * What a deny entry names. Every type but `label` holds a path or a container
 * name. `label` holds a Purview sensitivity label id (a GUID): any file, message
 * or event carrying that label is refused (sensitivityLabels.ts). It lives here so
 * it inherits the same tiers: an administrator's global entries a user can't
 * remove, the user's own additions, and an agent key's narrowing.
 */
export type DenyListType = 'sharepoint' | 'mail' | 'calendar' | 'onedrive' | 'onenote' | 'contacts' | 'teams' | 'planner' | 'label';

export const DENY_LIST_TYPES: readonly DenyListType[] = ['sharepoint', 'mail', 'calendar', 'onedrive', 'onenote', 'contacts', 'teams', 'planner', 'label'];

const LABEL_ID_PATTERN = /^\{?([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\}?$/i;

/**
 * The canonical form of a sensitivity label id: lower case, no braces. Null when
 * `value` is not a GUID. Purview shows ids with and without braces and in either
 * case, so an entry and the label Graph reports compare equal only in this form.
 */
export function normalizeLabelId(value: string): string | null {
  const m = LABEL_ID_PATTERN.exec(value.trim());
  return m ? m[1].toLowerCase() : null;
}

/**
 * Check and canonicalise the value of a new deny entry. Returns the value to
 * store, or an error for the caller. Only `label` entries have a fixed shape; a
 * label entry that is not a GUID would never match anything, so it is refused
 * rather than stored as a control that silently does nothing.
 */
export function validateDenyEntryValue(type: DenyListType, value: string): { value: string } | { error: string } {
  if (type !== 'label') return { value };
  const id = normalizeLabelId(value);
  if (!id) return { error: 'A sensitivity label entry must be the label\'s id, a GUID (Get-Label | ft Name, Guid)' };
  return { value: id };
}

export interface DenyListEntry {
  partitionKey: string;
  rowKey: string;
  path: string;
  description: string;
  addedBy: string;
  addedByName?: string;
  addedAt: string;
}

function getTableClient(tableName: string): TableClient {
  return getStorageTableClient(tableName);
}

/** Creates the table if it doesn't already exist (409 = already exists, safe to ignore). */
async function ensureTable(tableName: string): Promise<void> {
  const client = getTableClient(tableName);
  try {
    await client.createTable();
  } catch (err: unknown) {
    const status = (err as { statusCode?: number }).statusCode;
    if (status !== 409) throw err;
  }
}

// ── Encoding helpers ──────────────────────────────────────────────────────────

/** Azure Table Storage row keys cannot contain certain characters; base64-encode paths. */
function encodeRowKey(path: string): string {
  return Buffer.from(path).toString('base64').replace(/=/g, '').replace(/\+/g, '-').replace(/\//g, '_');
}

// ── Global deny list (admin-managed) ─────────────────────────────────────────

export async function addGlobalDenyEntry(
  tenantId: string,
  type: DenyListType,
  path: string,
  addedBy: string,
  description = '',
  addedByName?: string
): Promise<void> {
  return withSettingsWrite('GlobalDenyList', async (fence) => {
    await ensureTable(GLOBAL_TABLE);
    const client = getTableClient(GLOBAL_TABLE);
    const pk = `${tenantId}:${type}`;
    const entity: TableEntity<DenyListEntry> = {
      partitionKey: pk,
      rowKey: encodeRowKey(path),
      path,
      description,
      addedBy,
      addedByName: addedByName ?? '',
      addedAt: new Date().toISOString(),
    };
    await fence();
    await client.upsertEntity(entity, 'Replace');
  });
}

export async function removeGlobalDenyEntry(
  tenantId: string,
  type: DenyListType,
  path: string
): Promise<void> {
  return withSettingsWrite('GlobalDenyList', async (fence) => {
    await ensureTable(GLOBAL_TABLE);
    const client = getTableClient(GLOBAL_TABLE);
    const pk = `${tenantId}:${type}`;
    await fence();
    await client.deleteEntity(pk, encodeRowKey(path));
  });
}

export async function listGlobalDenyEntries(
  tenantId: string,
  type: DenyListType
): Promise<DenyListEntry[]> {
  await ensureTable(GLOBAL_TABLE);
  const client = getTableClient(GLOBAL_TABLE);
  const pk = `${tenantId}:${type}`;
  const results: DenyListEntry[] = [];
  const entities = client.listEntities<DenyListEntry>({
    queryOptions: { filter: odata`PartitionKey eq ${pk}` },
  });
  for await (const entity of entities) {
    results.push(entity as DenyListEntry);
  }
  return results;
}

// ── Per-user deny list ────────────────────────────────────────────────────────

/** Partition key format: `{userId}:{type}` */
function userPk(userId: string, type: DenyListType): string {
  return `${userId}:${type}`;
}

export async function addUserDenyEntry(
  userId: string,
  type: DenyListType,
  path: string,
  addedByName?: string
): Promise<void> {
  return withSettingsWrite('UserDenyList', async (fence) => {
    await ensureTable(USER_TABLE);
    const client = getTableClient(USER_TABLE);
    const entity: TableEntity<DenyListEntry> = {
      partitionKey: userPk(userId, type),
      rowKey: encodeRowKey(path),
      path,
      description: '',
      addedBy: userId,
      addedByName: addedByName ?? '',
      addedAt: new Date().toISOString(),
    };
    await fence();
    await client.upsertEntity(entity, 'Replace');
  });
}

export async function removeUserDenyEntry(
  userId: string,
  type: DenyListType,
  path: string
): Promise<void> {
  return withSettingsWrite('UserDenyList', async (fence) => {
    await ensureTable(USER_TABLE);
    const client = getTableClient(USER_TABLE);
    await fence();
    await client.deleteEntity(userPk(userId, type), encodeRowKey(path));
  });
}

export async function listUserDenyEntries(
  userId: string,
  type: DenyListType
): Promise<DenyListEntry[]> {
  await ensureTable(USER_TABLE);
  const client = getTableClient(USER_TABLE);
  const pk = userPk(userId, type);
  const results: DenyListEntry[] = [];
  const entities = client.listEntities<DenyListEntry>({
    queryOptions: { filter: odata`PartitionKey eq ${pk}` },
  });
  for await (const entity of entities) {
    results.push(entity as DenyListEntry);
  }
  return results;
}

export async function clearUserDenyList(
  userId: string,
  type: DenyListType
): Promise<void> {
  return withSettingsWrite('UserDenyList', async (fence) => {
    const entries = await listUserDenyEntries(userId, type);
    if (entries.length === 0) return;
    const client = getTableClient(USER_TABLE);
    await fence();
    await settleSettingsMutations(entries.map((e) => client.deleteEntity(e.partitionKey, e.rowKey)));
  });
}

// ── Per-key deny list ─────────────────────────────────────────────────────────
//
// An agent key (agentKeys.ts) can be kept out of a folder, mail folder or
// calendar its owner may still see. Its entries are ordinary tier 2 rows under
// a synthetic subject, `key:<keyId>`, which cannot collide with a user id (an
// Entra object id, a GUID). loadDeniedPaths adds that subject whenever the
// request being handled authenticated with the key, so every deny check
// inherits the key's entries without the call site knowing keys exist.

const AGENT_KEY_SUBJECT_PREFIX = 'key:';

/** The tier 2 subject an agent key's own deny entries are stored under. */
export function agentKeyDenySubject(keyId: string): string {
  return `${AGENT_KEY_SUBJECT_PREFIX}${keyId}`;
}

/** True when a tier 2 subject names an agent key rather than a user. */
export function isAgentKeyDenySubject(subject: string): boolean {
  return subject.startsWith(AGENT_KEY_SUBJECT_PREFIX);
}

/** Delete every deny entry a key carries, across all types. */
export async function clearAgentKeyDenyEntries(keyId: string): Promise<void> {
  const subject = agentKeyDenySubject(keyId);
  await settleSettingsMutations(DENY_LIST_TYPES.map((type) => clearUserDenyList(subject, type)));
}

// ── Config-driven default deny lists ──────────────────────────────────────────

/**
 * Per-type env var holding a comma-separated list of default denied paths that
 * are enforced on top of the admin-managed table entries.
 *
 * These exist so a deployment can guarantee sensitive containers are
 * unreachable *before* an admin has seeded the table, and so that clearing the
 * table can never un-deny them. They are enforced identically to global/user
 * entries — same case-insensitive prefix matching — but live in deployment
 * config rather than storage, which makes them tamper-resistant.
 *
 * Unset → no defaults for that type (the canonical multi-tenant behaviour: a
 * fresh install denies nothing until an admin configures it). The Example deploy
 * sets `DEFAULT_MAIL_DENY_FOLDERS="Finance,HR,Legal,IR,Management"` on the
 * Container App (see infra/main.bicep).
 */
const DEFAULT_DENY_ENV_VARS: Partial<Record<DenyListType, string>> = {
  mail: 'DEFAULT_MAIL_DENY_FOLDERS',
  sharepoint: 'DEFAULT_SHAREPOINT_DENY_PATHS',
  label: 'DEFAULT_BLOCKED_SENSITIVITY_LABELS',
};

/**
 * Every setting the deployment's defaults come from. Both apps a deployment
 * runs must carry the same values (infra/main.bicep, infra/sync-copy.bicep);
 * syncCopyDefaultsInvariant.test.ts reads this list.
 */
export const DEFAULT_DENY_ENV_VAR_NAMES: readonly string[] = Object.values(DEFAULT_DENY_ENV_VARS);

/**
 * Returns the deployment-configured default denied paths for `type`, parsed
 * from the matching env var. Empty when the var is unset or blank. Read fresh
 * on each call so config changes (and tests) take effect without a restart.
 */
export function getDefaultDenyPaths(type: DenyListType): string[] {
  // `type` is a fixed union and the keys/values below are hard-coded literals,
  // so neither lookup is attacker-controlled.
  // eslint-disable-next-line security/detect-object-injection
  const envVar = DEFAULT_DENY_ENV_VARS[type];
  if (!envVar) return [];
  // eslint-disable-next-line security/detect-object-injection
  const raw = process.env[envVar];
  if (!raw) return [];
  return raw
    .split(',')
    .map((p) => p.trim())
    .filter((p) => p.length > 0);
}

// ── Combined path-check helpers ───────────────────────────────────────────────

/**
 * Whose per-user (tier 2) deny lists apply to an operation. Usually the
 * signed-in caller alone. When the caller reaches another user's mailbox or
 * calendar through delegation, it is the caller *and* the owner of that data
 * (see `resolveDenySubject` in mailboxOwner.ts): an owner who hides a folder
 * from AI hides it from every agent, not only their own. A request made with
 * an agent key also reads that key's own entries; see effectiveSubjects.
 */
export type DenySubject = string | readonly string[];

/**
 * The tier 2 subjects a check reads: the ones the caller named, plus the
 * agent key the current request authenticated with, if any. The key is added
 * here rather than at each call site so no check can forget it.
 */
function effectiveSubjects(subject: DenySubject): string[] {
  const ids = typeof subject === 'string' ? [subject] : [...subject];
  const keyId = currentAgentKeyId();
  if (keyId) ids.push(agentKeyDenySubject(keyId));
  return [...new Set(ids)];
}

/**
 * Default + global + every subject's per-user entries, as a flat path list.
 * Throws when storage can't be read; every caller decides how to fail closed.
 */
export async function loadDeniedPaths(
  tenantId: string,
  subject: DenySubject,
  type: DenyListType
): Promise<string[]> {
  const userIds = effectiveSubjects(subject);
  const [globalEntries, ...userEntryLists] = await Promise.all([
    listGlobalDenyEntries(tenantId, type),
    ...userIds.map((id) => listUserDenyEntries(id, type)),
  ]);
  return [
    ...getDefaultDenyPaths(type),
    ...[...globalEntries, ...userEntryLists.flat()].map((e) => e.path),
  ];
}

/**
 * Strips the Graph API drive prefix so paths from two different sources can be
 * compared on equal footing.
 *
 * Graph parentReference.path values look like:
 *   /drives/<driveId>/root:/Documents/SubFolder
 * Drive-relative user inputs (args.path for write tools) look like:
 *   Documents/SubFolder  or  /Documents/SubFolder
 *
 * Both reduce to /Documents/SubFolder so deny-list entries recorded in Graph
 * format correctly block write operations that supply a drive-relative path.
 * Paths that already lack the Graph prefix (mail folder names, plain SP paths)
 * are returned unchanged after a leading-slash is added if missing.
 *
 * Unicode NFC normalization is applied so that a deny entry and a runtime path
 * that are canonically equivalent but encoded differently (e.g. a precomposed
 * "é" vs "e" + combining accent) still match. Without it a folder could appear
 * blocked in the admin UI yet never match at runtime (F14).
 */
export function canonicalizePath(path: string): string {
  const normalized = path.normalize('NFC');
  const rootMarker = '/root:';
  const idx = normalized.indexOf(rootMarker);
  if (idx !== -1) {
    const rest = normalized.slice(idx + rootMarker.length);
    return rest.startsWith('/') ? rest : `/${rest}`;
  }
  return normalized.startsWith('/') ? normalized : `/${normalized}`;
}

/**
 * Returns true if `path` matches or is under any denied path.
 * Both sides are canonicalized before comparison to handle the mismatch
 * between Graph parentReference.path format and drive-relative write args.
 * Comparison is case-insensitive to prevent bypass via case manipulation
 * (SharePoint, OneDrive, and Exchange paths are all case-insensitive).
 */
export function matchesDenyList(path: string, deniedPaths: string[]): boolean {
  const normalizedPath = canonicalizePath(path).toLowerCase();
  return deniedPaths.some((denied) => {
    const normalizedDenied = canonicalizePath(denied).toLowerCase();
    if (normalizedPath === normalizedDenied) return true;
    const prefix = normalizedDenied.endsWith('/') ? normalizedDenied : `${normalizedDenied}/`;
    return normalizedPath.startsWith(prefix);
  });
}

/**
 * Checks both the global and per-user deny list for `path`.
 * Returns true if the path is blocked for this user — or, when `userId` names
 * several subjects (delegated access), for any of them.
 */
export async function isPathDenied(
  tenantId: string,
  userId: DenySubject,
  type: DenyListType,
  path: string
): Promise<boolean> {
  try {
    const allDenied = await loadDeniedPaths(tenantId, userId, type);
    return matchesDenyList(path, allDenied);
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    console.error('[denyList] Storage unavailable — failing closed (denying access):', message);
    return true; // Fail closed: treat as denied when storage is down
  }
}

/**
 * The deny-list verdict for `path`, telling a denied path from storage that
 * could not be read. isPathDenied folds the two together, failing closed, which
 * is right for a read that returns content. A caller that has to tell "never
 * allowed" from "ask again later" (the index sync, where a denial deletes the
 * item from the index) uses this instead and treats `unavailable` as neither.
 */
export async function denyListVerdict(
  tenantId: string,
  subject: DenySubject,
  type: DenyListType,
  path: string,
): Promise<'denied' | 'allowed' | 'unavailable'> {
  let allDenied: string[];
  try {
    allDenied = await loadDeniedPaths(tenantId, subject, type);
  } catch (err: unknown) {
    console.error('[denyList] Storage unavailable — no verdict:', err instanceof Error ? err.message : String(err));
    return 'unavailable';
  }
  return matchesDenyList(path, allDenied) ? 'denied' : 'allowed';
}

/**
 * Which tier of the deny list refuses `path`. `administrator` when the
 * deployment default or the administrator's global list names it, whatever the
 * per-user lists say; `personal` when only a per-user list does (the subjects'
 * own entries, or the agent key's); `unavailable` when storage could not be
 * read. Meaning search needs the difference: it tells an outside index to
 * forget an item only when administrator policy refuses it, because a
 * person's own rules or a key's narrowing say nothing about the item itself
 * (docs/search-by-meaning.md).
 */
export async function denyListTier(
  tenantId: string,
  subject: DenySubject,
  type: DenyListType,
  path: string,
): Promise<'allowed' | 'administrator' | 'personal' | 'unavailable'> {
  let administrator: string[];
  let personal: string[];
  try {
    const [globalEntries, ...userEntryLists] = await Promise.all([
      listGlobalDenyEntries(tenantId, type),
      ...effectiveSubjects(subject).map((id) => listUserDenyEntries(id, type)),
    ]);
    administrator = [...getDefaultDenyPaths(type), ...globalEntries.map((e) => e.path)];
    personal = userEntryLists.flat().map((e) => e.path);
  } catch (err: unknown) {
    console.error('[denyList] Storage unavailable — no verdict:', err instanceof Error ? err.message : String(err));
    return 'unavailable';
  }
  if (matchesDenyList(path, administrator)) return 'administrator';
  return matchesDenyList(path, personal) ? 'personal' : 'allowed';
}

/**
 * True if `path` sits inside a folder that a deny entry names — either by
 * prefix / exact match (the ordinary {@link matchesDenyList} rule) or by a
 * denied folder appearing as an *ancestor segment* anywhere in the path.
 *
 * Search hits carry a full site-relative path (e.g.
 * `/Shared Documents/Finance/deal.xlsx`), so a deny entry recorded as a bare
 * folder name (`Finance`) — or as a path that omits the document-library
 * segment (`/Finance`) — would never match by prefix alone. Matching each
 * denied entry's segment run against the path's ancestor segments closes that
 * gap, so a denied folder is honored regardless of the entry's recorded shape.
 * Segment comparison is exact per component, so `IR` blocks a folder literally
 * named `IR` but not `Investor IR Notes` — no accidental over-blocking.
 */
export function matchesSearchDenyList(path: string, deniedPaths: string[]): boolean {
  if (matchesDenyList(path, deniedPaths)) return true;
  const segs = canonicalizePath(path).toLowerCase().split('/').filter(Boolean);
  return deniedPaths.some((denied) => {
    const dsegs = canonicalizePath(denied).toLowerCase().split('/').filter(Boolean);
    if (dsegs.length === 0) return false;
    for (let i = 0; i + dsegs.length <= segs.length; i++) {
      let run = true;
      for (let j = 0; j < dsegs.length; j++) {
        // Numeric loop indices into local string arrays — not attacker-keyed.
        // eslint-disable-next-line security/detect-object-injection
        if (segs[i + j] !== dsegs[j]) { run = false; break; }
      }
      // Only an ANCESTOR match denies here (there is a segment after the run);
      // an exact leaf match is already handled by matchesDenyList above.
      if (run && i + dsegs.length < segs.length) return true;
    }
    return false;
  });
}

/**
 * Deny-list filter for Microsoft Search hits (`filterDeniedPaths`'s sibling for
 * the search surface). Unlike folder listings, search returns items from deep
 * inside the tree, so a hit under a denied folder must be dropped even when the
 * deny entry names only the folder (bare name or partial path). Uses
 * {@link matchesSearchDenyList} for that ancestor-segment matching while drawing
 * on the same default + global + per-user (and per-key) deny sources as
 * {@link filterDeniedPaths}. Callers must set each item's `path` to a resolved
 * site-relative path; items with no matchable path are the caller's to drop
 * (fail closed) before this runs. Fails closed (drops all) when storage is down.
 */
export async function filterDeniedSearchHits<
  T extends { path?: string; webUrl?: string; id?: string; name?: string }
>(tenantId: string, userId: string, items: T[]): Promise<T[]> {
  try {
    const allDenied = await loadDeniedPaths(tenantId, userId, 'sharepoint');
    return items.filter((item) => {
      const primary = item.path ?? item.webUrl ?? item.id ?? '';
      if (primary && matchesSearchDenyList(primary, allDenied)) return false;
      if (item.name && matchesDenyList(item.name, allDenied)) return false;
      return true;
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    console.error('[denyList] Storage unavailable — failing closed (denying all search hits):', message);
    return []; // Fail closed: deny all rather than allow all when storage is down
  }
}

/**
 * Filters `items` to exclude anything whose `path` or `webUrl` is blocked by
 * the two-tier deny list.
 */
export async function filterDeniedPaths<
  T extends { path?: string; webUrl?: string; id?: string; name?: string }
>(tenantId: string, userId: DenySubject, type: DenyListType, items: T[]): Promise<T[]> {
  try {
    const allDenied = await loadDeniedPaths(tenantId, userId, type);

    return items.filter((item) => {
      // Exclude when the primary identifier (path/webUrl/id) OR the display
      // name is denied. Name matching lets an admin block a shared/sensitive
      // calendar or folder by its human-readable name rather
      // than its opaque Graph ID.
      const primary = item.path ?? item.webUrl ?? item.id ?? '';
      if (primary && matchesDenyList(primary, allDenied)) return false;
      if (item.name && matchesDenyList(item.name, allDenied)) return false;
      return true;
    });
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    console.error('[denyList] Storage unavailable — failing closed (denying all access):', message);
    return []; // Fail closed: deny all rather than allow all when storage is down
  }
}
