import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { authenticateConsoleRequest, authorizeAdmin } from '../../services/authMiddleware.js';
import type { ConsoleAuthResult } from '../../services/authMiddleware.js';
import { auditActor, logAccess } from '../../services/auditLog.js';
import { withSecurity } from '../../services/securityHeaders.js';
import { settingsBackupStatus, withSettingsCapture, writeSnapshot } from '../../services/settingsBackup.js';
import { SettingsLeaseLost, settingsLockedResponse } from '../../services/settingsWriteLock.js';
import { configuredSnapshotStore, listSnapshotRefs } from '../../services/settingsSnapshotStore.js';
import {
  applyRestore,
  describeStoppedRestore,
  findSnapshotAt,
  loadSnapshot,
  planRestore,
  restoreProgressOf,
  RestoreInterrupted,
  RestoreRefused,
} from '../../services/settingsRestore.js';

/**
 * Settings backup and point-in-time restore (docs/settings-backup.md).
 *
 *   GET  /api/manage/settings-backup            status and the snapshot list
 *   POST /api/manage/settings-backup/snapshot   take a snapshot now
 *   POST /api/manage/settings-backup/preview    { at }  what a restore to `at` would change
 *   POST /api/manage/settings-backup/restore    { snapshot, currentDigest, acknowledgeLoosening }
 *
 * Global Administrator, in the console, only. authenticateConsoleRequest takes
 * a browser session with its console cookie and nothing else, so an agent key
 * or an installed client's session cannot reach any of these routes.
 */

const MAX_LISTED = 500;

type Authorized = { auth: ConsoleAuthResult } | { response: HttpResponseInit };

async function authorize(request: HttpRequest, operation: string): Promise<Authorized> {
  const auth = await authenticateConsoleRequest(request);
  if (!auth) return { response: { status: 401, jsonBody: { error: 'Authentication required' } } };
  if (!(await authorizeAdmin(auth, operation, 'tenant'))) {
    return { response: { status: 403, jsonBody: { error: 'Global Administrator role required' } } };
  }
  return { auth };
}

const NOT_CONFIGURED: HttpResponseInit = {
  status: 409,
  jsonBody: { error: 'Settings backup is not configured on this instance (docs/settings-backup.md)' },
};

async function status(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const a = await authorize(request, 'policy.settings.backup.read');
  if ('response' in a) return a.response;
  try {
    const report = await settingsBackupStatus();
    const store = configuredSnapshotStore();
    const snapshots = report.configured && store ? (await listSnapshotRefs(store)).slice(0, MAX_LISTED) : [];
    return { status: 200, jsonBody: { ...report, snapshots }, headers: { 'Cache-Control': 'no-store' } };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    context.error('settings backup status error:', message);
    return { status: 200, jsonBody: { configured: true, error: message, snapshots: [] }, headers: { 'Cache-Control': 'no-store' } };
  }
}

async function snapshotNow(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const a = await authorize(request, 'policy.settings.backup.snapshot');
  if ('response' in a) return a.response;
  const store = configuredSnapshotStore();
  if (!store) return NOT_CONFIGURED;
  try {
    // Under the settings lease, like every other capture: no write lands while it reads.
    const { name, snapshot } = await withSettingsCapture('manual', (lease) => writeSnapshot(store, 'manual', { lease }));
    logAccess({ ...auditActor(a.auth.session), operation: 'policy.settings.backup.snapshot', resource: name, result: 'allowed', source: 'http', after: snapshot.checksum });
    return { status: 200, jsonBody: { name, takenAt: snapshot.takenAt, checksum: snapshot.checksum } };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const locked = settingsLockedResponse(err);
    if (locked) return locked;
    context.error('settings snapshot error:', message);
    return { status: 502, jsonBody: { error: `Snapshot failed: ${message}` } };
  }
}

function parseAt(value: unknown): Date | null {
  if (typeof value !== 'string' || value.trim() === '') return null;
  const at = new Date(value);
  return Number.isNaN(at.getTime()) ? null : at;
}

async function preview(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const a = await authorize(request, 'policy.settings.restore.preview');
  if ('response' in a) return a.response;
  const store = configuredSnapshotStore();
  if (!store) return NOT_CONFIGURED;
  const body = (await request.json().catch(() => ({}))) as { at?: unknown };
  const at = parseAt(body.at);
  if (!at) return { status: 400, jsonBody: { error: 'Provide `at`, an ISO-8601 time' } };
  try {
    const found = await findSnapshotAt(store, at);
    if (!found) return { status: 404, jsonBody: { error: `No snapshot at or before ${at.toISOString()}` } };
    const plan = await planRestore(found.snapshot, found.ref.name);
    return { status: 200, jsonBody: plan, headers: { 'Cache-Control': 'no-store' } };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    context.error('settings restore preview error:', message);
    return { status: 502, jsonBody: { error: message } };
  }
}

async function restore(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  const a = await authorize(request, 'policy.settings.restore');
  if ('response' in a) return a.response;
  const store = configuredSnapshotStore();
  if (!store) return NOT_CONFIGURED;
  const body = (await request.json().catch(() => ({}))) as { snapshot?: unknown; currentDigest?: unknown; acknowledgeLoosening?: unknown };
  if (typeof body.snapshot !== 'string' || !body.snapshot) {
    return { status: 400, jsonBody: { error: 'Provide `snapshot`, the name the preview returned' } };
  }
  // The confirm must carry the state the person previewed; without it there is no diff they agreed to.
  if (typeof body.currentDigest !== 'string' || !body.currentDigest) {
    return { status: 400, jsonBody: { error: 'Provide `currentDigest` from the preview' } };
  }
  try {
    const snapshot = await loadSnapshot(store, body.snapshot);
    const result = await applyRestore(snapshot, {
      name: body.snapshot,
      store,
      actor: { ...auditActor(a.auth.session), source: 'http' },
      expectedCurrentDigest: body.currentDigest,
      acknowledgeLoosening: body.acknowledgeLoosening === true,
    });
    return { status: 200, jsonBody: result };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    if (err instanceof RestoreRefused) return { status: 409, jsonBody: { error: message } };
    const stopped = describeStoppedRestore(restoreProgressOf(err));
    if (err instanceof RestoreInterrupted || err instanceof SettingsLeaseLost) {
      return { status: 409, jsonBody: { error: `${message}. ${stopped} Preview it again and confirm the new diff.` } };
    }
    context.error('settings restore error:', message);
    return { status: 500, jsonBody: { error: `${message}. ${stopped} Run the same restore again to finish it, or restore the pre-restore snapshot to undo it.` } };
  }
}

app.http('settingsBackupStatus', {
  methods: ['GET'],
  authLevel: 'anonymous',
  route: 'api/manage/settings-backup',
  handler: withSecurity(status),
});

app.http('settingsBackupSnapshot', {
  methods: ['POST'],
  authLevel: 'anonymous',
  route: 'api/manage/settings-backup/snapshot',
  handler: withSecurity(snapshotNow),
});

app.http('settingsRestorePreview', {
  methods: ['POST'],
  authLevel: 'anonymous',
  route: 'api/manage/settings-backup/preview',
  handler: withSecurity(preview),
});

app.http('settingsRestore', {
  methods: ['POST'],
  authLevel: 'anonymous',
  route: 'api/manage/settings-backup/restore',
  handler: withSecurity(restore),
});
