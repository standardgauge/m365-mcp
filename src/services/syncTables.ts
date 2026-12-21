/**
 * The tables the sync copy may open, and what it may do in each.
 *
 * The sync copy reaches Table Storage as its own storage identity, which holds
 * roles on single tables and never on the account (infra/sync-copy.bicep). A
 * role on one table can't create that table or open any other, so in sync
 * mode storageClient.ts refuses every table not listed here before a request
 * is built, and never sends createTable: the template creates these tables.
 *
 *   read       the copy only reads them; storageClient.ts refuses a write
 *   readWrite  the copy writes them too
 *
 * The same list is infra/sync-tables.json, which the template loops over to
 * create the tables and assign the roles, and scripts/sync-identity-check.js,
 * which holds the snapshots to it. src/__tests__/syncTables.test.ts holds the
 * three together and checks the grant module opens exactly these.
 *
 * The session, MSAL cache and install nonce tables are not here and must
 * never be: they hold people's sessions.
 */

import { resolveRunMode } from './runMode.js';

export const SYNC_READ_TABLES = [
  'IndexChosenSites',
  'serviceSettings',
  'GlobalDenyList',
  // A grant reads its owner's mail, so the change feed applies the owner's own
  // deny list, mail indexing switch and service overrides to it.
  'UserDenyList',
  'UserMailConfig',
  'UserServiceOverrides',
  // The sync loop's firm-wide switch. Read-only so the workload it stops can't
  // delete or overwrite it (indexSync/control.ts).
  'IndexSyncControl',
] as const;

export const SYNC_READ_WRITE_TABLES = [
  // The grant store: the sync copy seals a rotated refresh token, records a
  // successful sync and deletes a grant it ends.
  'IndexGrants',
  // The stop record: the sync copy appends a stop when it ends a grant.
  'IndexGrantStops',
  // Only the sync copy seeds the revision row and raises it when its own
  // defaults change (changeFeed/policyRevision.ts).
  'IndexPolicyRevision',
  'IndexSiteTripwire',
  'IndexChangeCursors',
  'IndexGrantLeases',
  'IndexGrantUsage',
  'auditLog',
  // The full-resync cap the sync loop counts walks from the start in
  // (indexSync/control.ts). Never the switch, which is in the read list.
  'IndexSyncResyncCap',
  // Other systems' asks to check items now, which the answering copy keeps
  // and the sync copy sends as check_now and settles (indexSync/checkNow.ts).
  'IndexCheckAsks',
] as const;

const SYNC_TABLES: ReadonlySet<string> = new Set<string>([...SYNC_READ_TABLES, ...SYNC_READ_WRITE_TABLES]);

/** True when this process is the sync copy. An unknown mode counts as sync, so it is held to the list too. */
export function isSyncMode(env: NodeJS.ProcessEnv = process.env): boolean {
  try {
    return resolveRunMode(env) === 'sync';
  } catch {
    return true;
  }
}

export function isSyncTable(name: string): boolean {
  return SYNC_TABLES.has(name);
}

const SYNC_READ_ONLY: ReadonlySet<string> = new Set<string>(SYNC_READ_TABLES);

/** True for a table the sync copy may only read. */
export function isSyncReadOnlyTable(name: string): boolean {
  return SYNC_READ_ONLY.has(name);
}

/** Thrown in sync mode for a write to a table the storage identity holds only Reader on. */
export class SyncTableReadOnly extends Error {
  constructor(readonly table: string) {
    super(`The sync copy may only read table '${table}' (src/services/syncTables.ts)`);
    this.name = 'SyncTableReadOnly';
  }
}

/** Thrown in sync mode for a table the storage identity holds no role on. */
export class SyncTableRefused extends Error {
  constructor(readonly table: string) {
    super(`The sync copy may not open table '${table}': it is not on the sync table list (src/services/syncTables.ts)`);
    this.name = 'SyncTableRefused';
  }
}
