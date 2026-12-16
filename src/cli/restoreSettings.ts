import { readFile } from 'fs/promises';
import type { AccessToken, TokenCredential } from '@azure/core-auth';
import { isStorageConfigured, setStorageCredential } from '../services/storageClient.js';
import { flushAuditLogAnalytics } from '../services/auditLogAnalytics.js';
import { parseSnapshot } from '../services/settingsSnapshot.js';
import type { SettingsSnapshot } from '../services/settingsSnapshot.js';
import { configuredSnapshotStore, DirectorySnapshotStore, listSnapshotRefs } from '../services/settingsSnapshotStore.js';
import type { SnapshotStore } from '../services/settingsSnapshotStore.js';
import { flushSettingsBackup } from '../services/settingsBackup.js';
import { applyRestore, describeStoppedRestore, findSnapshotAt, loadSnapshot, planRestore, restoreProgressOf, RestoreInterrupted, RestoreRefused } from '../services/settingsRestore.js';
import { SettingsLeaseLost } from '../services/settingsWriteLock.js';
import type { RestorePlan } from '../services/settingsRestore.js';

/**
 * The settings restore command, for a fresh install or when the console is
 * down. It does what the console's restore does, with the same checks:
 * docs/settings-backup.md has the procedure.
 *
 *   node dist/cli/restoreSettings.js --list
 *   node dist/cli/restoreSettings.js --at 2026-01-31T17:00:00Z              preview only
 *   node dist/cli/restoreSettings.js --at <time> --yes --by <name> [--allow-loosening]
 *   node dist/cli/restoreSettings.js --file snapshot.json ...               a downloaded snapshot
 *
 *   --dir <path>        read and write snapshots in a directory instead of
 *                       the configured store
 *   --force-tenant      accept a snapshot recorded for another tenant
 *
 * Inside the Container App (`az containerapp exec`) it uses the app's
 * managed identity. On a workstation, set AZURE_STORAGE_TABLE_ENDPOINT and
 * SETTINGS_BACKUP_BLOB_ENDPOINT, and AZURE_STORAGE_ACCESS_TOKEN to a token from
 * `az account get-access-token --resource https://storage.azure.com/`.
 *
 * Without --yes nothing is written. Exit codes: 0 done (or previewed), 1
 * refused or failed, 2 usage.
 */

interface Args {
  list: boolean;
  at?: string;
  file?: string;
  dir?: string;
  yes: boolean;
  by?: string;
  allowLoosening: boolean;
  forceTenant: boolean;
}

const USAGE = 'usage: restoreSettings (--list | --at <ISO time> | --file <snapshot.json>) [--dir <path>] [--yes --by <name>] [--allow-loosening] [--force-tenant]';

function parseArgs(argv: string[]): Args | string {
  const args: Args = { list: false, yes: false, allowLoosening: false, forceTenant: false };
  for (let i = 0; i < argv.length; i++) {
    const flag = argv.at(i);
    const value = () => {
      const v = argv.at(i + 1);
      i++;
      if (v === undefined || v.startsWith('--')) throw new Error(`${flag} needs a value`);
      return v;
    };
    try {
      switch (flag) {
        case '--list': args.list = true; break;
        case '--at': args.at = value(); break;
        case '--file': args.file = value(); break;
        case '--dir': args.dir = value(); break;
        case '--by': args.by = value(); break;
        case '--yes': args.yes = true; break;
        case '--allow-loosening': args.allowLoosening = true; break;
        case '--force-tenant': args.forceTenant = true; break;
        default: return `unknown argument ${String(flag)}`;
      }
    } catch (err) {
      return (err as Error).message;
    }
  }
  const sources = [args.list, args.at !== undefined, args.file !== undefined].filter(Boolean).length;
  if (sources !== 1) return 'give exactly one of --list, --at, --file';
  if (args.yes && !args.by) return '--yes needs --by <name>, recorded in the audit log';
  return args;
}

class StaticTokenCredential implements TokenCredential {
  constructor(private readonly token: string) {}
  async getToken(): Promise<AccessToken> {
    // The token's own expiry is unknown here; an hour is what `az` issues.
    return { token: this.token, expiresOnTimestamp: Date.now() + 60 * 60 * 1000 };
  }
}

function printPlan(plan: RestorePlan, log: (line: string) => void): void {
  log(`Snapshot ${plan.snapshot.name ?? '(file)'} taken ${plan.snapshot.takenAt} (${plan.snapshot.reason}), ${plan.snapshot.checksum}`);
  if (plan.changes.length === 0) {
    log('The settings already match this snapshot. Nothing to restore.');
    return;
  }
  log(`${plan.changes.length} change(s), ${plan.loosening} loosening access:`);
  for (const c of plan.changes) {
    log(`  ${c.loosens ? 'LOOSENS ' : '        '}${c.table} ${c.kind}: ${c.summary}`);
  }
}

export async function runRestoreCommand(
  argv: string[],
  env: NodeJS.ProcessEnv,
  log: (line: string) => void,
): Promise<number> {
  const args = parseArgs(argv);
  if (typeof args === 'string') {
    log(`restoreSettings: ${args}`);
    log(USAGE);
    return 2;
  }

  const token = env.AZURE_STORAGE_ACCESS_TOKEN?.trim();
  if (token && !env.IDENTITY_ENDPOINT) setStorageCredential(new StaticTokenCredential(token));

  const store: SnapshotStore | null = args.dir ? new DirectorySnapshotStore(args.dir) : configuredSnapshotStore();
  if (!store) {
    log('restoreSettings: no snapshot store. Set SETTINGS_BACKUP_BLOB_ENDPOINT, or pass --dir.');
    return 1;
  }

  try {
    if (args.list) {
      const refs = await listSnapshotRefs(store);
      for (const r of refs) log(`${r.takenAt}  ${r.reason.padEnd(11)}  ${r.name}`);
      log(`${refs.length} snapshot(s) in ${store.location}`);
      return 0;
    }

    if (!isStorageConfigured()) {
      log('restoreSettings: Table Storage is not configured. Set AZURE_STORAGE_TABLE_ENDPOINT (or the connection string).');
      return 1;
    }

    let snapshot: SettingsSnapshot;
    let name: string | null = null;
    if (args.file) {
      // eslint-disable-next-line security/detect-non-literal-fs-filename -- the operator names the file on the command line
      snapshot = parseSnapshot(await readFile(args.file, 'utf8'));
    } else {
      const at = new Date(args.at ?? '');
      if (Number.isNaN(at.getTime())) {
        log(`restoreSettings: --at ${String(args.at)} is not a time`);
        return 2;
      }
      const found = await findSnapshotAt(store, at);
      if (!found) {
        log(`restoreSettings: no snapshot at or before ${at.toISOString()}`);
        return 1;
      }
      name = found.ref.name;
      snapshot = await loadSnapshot(store, name);
    }

    const plan = await planRestore(snapshot, name);
    printPlan(plan, log);
    if (!args.yes) {
      log('Preview only. Run again with --yes --by <name> to restore.');
      return 0;
    }
    if (plan.changes.length === 0) return 0;

    const result = await applyRestore(snapshot, {
      name,
      store,
      actor: {
        tenantId: env.AZURE_TENANT_ID?.trim() || snapshot.tenantId,
        userId: 'restore-command',
        userEmail: args.by ?? '',
        deviceLabel: 'restore-command',
        source: 'http',
      },
      expectedCurrentDigest: plan.currentDigest,
      acknowledgeLoosening: args.allowLoosening,
      allowOtherTenant: args.forceTenant,
    });
    log(`Restored ${result.applied} change(s). Settings before the restore are in ${result.preRestoreSnapshot}.`);
    if (!result.postRestoreSnapshot) log('WARNING: the snapshot after the restore failed; take one from the console.');
    return 0;
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    if (err instanceof RestoreRefused) {
      log(`restoreSettings: refused: ${message}`);
      if (/loosen/.test(message)) log('Read the LOOSENS lines above and add --allow-loosening if they are intended.');
    } else if (err instanceof RestoreInterrupted || err instanceof SettingsLeaseLost) {
      log(`restoreSettings: interrupted: ${message}`);
      log(`${describeStoppedRestore(restoreProgressOf(err))} Settings changed while the restore ran. Preview again, without --yes, before restoring.`);
    } else {
      log(`restoreSettings: failed: ${message}`);
      log(`${describeStoppedRestore(restoreProgressOf(err))} Run the same command again to finish it, or restore the pre-restore snapshot to undo it.`);
    }
    return 1;
  } finally {
    await flushSettingsBackup();
    await flushAuditLogAnalytics();
  }
}

if (require.main === module) {
  runRestoreCommand(process.argv.slice(2), process.env, (line) => console.log(line))
    .then((code) => { process.exitCode = code; })
    .catch((err: unknown) => {
      console.error(err);
      process.exitCode = 1;
    });
}
