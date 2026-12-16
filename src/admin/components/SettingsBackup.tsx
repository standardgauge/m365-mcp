import React, { useCallback, useEffect, useState } from 'react';

// Mirrors SettingsBackupStatus and RestorePlan in src/services/settingsBackup.ts
// and src/services/settingsRestore.ts.
interface SnapshotRef { name: string; takenAt: string; reason: string }

interface Status {
  configured: boolean;
  location?: string | null;
  retentionDays?: number | null;
  lastSnapshot?: (SnapshotRef & { ageSeconds: number }) | null;
  lastChange?: { changedAt: string; operation: string } | null;
  changeWithoutSnapshot?: boolean;
  error?: string;
  snapshots: SnapshotRef[];
}

interface Change {
  table: string;
  partitionKey: string;
  rowKey: string;
  kind: 'add' | 'remove' | 'change';
  loosens: boolean;
  summary: string;
}

interface Plan {
  snapshot: { name: string; takenAt: string; reason: string };
  currentDigest: string;
  changes: Change[];
  loosening: number;
}

/** Hourly snapshots run while the server is up; two hours without one means they stopped. */
const STALE_AFTER_SECONDS = 2 * 60 * 60;

function describeAge(seconds: number): string {
  if (seconds < 90) return `${seconds} seconds`;
  if (seconds < 90 * 60) return `${Math.round(seconds / 60)} minutes`;
  if (seconds < 36 * 3600) return `${Math.round(seconds / 3600)} hours`;
  return `${Math.round(seconds / 86400)} days`;
}

async function readJson<T>(res: Response): Promise<T> {
  const data = (await res.json().catch(() => ({}))) as T & { error?: string };
  if (!res.ok) throw new Error(data.error ?? `HTTP ${res.status}`);
  return data;
}

/**
 * Settings backup and point-in-time restore (docs/settings-backup.md).
 *
 * Shows how old the last snapshot is and says so loudly when a change has no
 * snapshot. A restore is two steps: pick a time and preview what would change,
 * with every change that loosens access marked, then confirm. The confirm
 * carries the state the preview was computed against, so a change made in
 * between makes the server refuse rather than apply a diff nobody saw.
 */
export default function SettingsBackup() {
  const [status, setStatus] = useState<Status | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [at, setAt] = useState('');
  const [plan, setPlan] = useState<Plan | null>(null);
  const [acknowledged, setAcknowledged] = useState(false);
  const [busy, setBusy] = useState(false);
  const [message, setMessage] = useState<{ kind: 'ok' | 'error'; text: string } | null>(null);

  const load = useCallback(async () => {
    try {
      setStatus(await readJson<Status>(await fetch('/api/manage/settings-backup', { credentials: 'same-origin' })));
      setError(null);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }, []);

  useEffect(() => { void load(); }, [load]);

  const post = async <T,>(path: string, body: unknown): Promise<T> => readJson<T>(await fetch(`/api/manage/settings-backup${path}`, {
    method: 'POST',
    credentials: 'same-origin',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(body),
  }));

  const run = async (fn: () => Promise<void>) => {
    setBusy(true);
    setMessage(null);
    try {
      await fn();
    } catch (err: unknown) {
      setMessage({ kind: 'error', text: err instanceof Error ? err.message : String(err) });
    } finally {
      setBusy(false);
    }
  };

  const snapshotNow = () => run(async () => {
    const r = await post<{ name: string }>('/snapshot', {});
    setMessage({ kind: 'ok', text: `Snapshot taken: ${r.name}` });
    await load();
  });

  const preview = () => run(async () => {
    setPlan(null);
    setAcknowledged(false);
    const when = new Date(at);
    if (!at || Number.isNaN(when.getTime())) throw new Error('Pick a date and time to restore to.');
    setPlan(await post<Plan>('/preview', { at: when.toISOString() }));
  });

  const restore = () => run(async () => {
    if (!plan) return;
    const r = await post<{ applied: number; preRestoreSnapshot: string }>('/restore', {
      snapshot: plan.snapshot.name,
      currentDigest: plan.currentDigest,
      acknowledgeLoosening: acknowledged,
    });
    setPlan(null);
    setMessage({ kind: 'ok', text: `Restored ${r.applied} change(s). The settings from before the restore are in ${r.preRestoreSnapshot}.` });
    await load();
  });

  const last = status?.lastSnapshot ?? null;
  const warn = status !== null && (!status.configured || status.changeWithoutSnapshot === true || !last || last.ageSeconds > STALE_AFTER_SECONDS || Boolean(status.error));

  return (
    <>
      <p className="section-hint">
        Every settings change is saved as a full snapshot in a separate, write-once storage account: the deny
        lists, services and overrides, mail settings, the draft-mode and outbound policies. Sessions and agent
        keys are not, so a restore never brings back a revoked key or a signed-out session.
      </p>
      {error && <div className="error-msg">Backup status could not be read: {error}</div>}
      {!status && !error && <div className="empty-state">Checking…</div>}
      {status && (
        <div className={`readiness-check ${warn ? 'readiness-check--open' : 'readiness-check--ok'}`} role="status">
          <span className="readiness-status">{warn ? 'Attention' : 'OK'}</span>
          <div className="readiness-info">
            {!status.configured ? (
              <span className="readiness-title">Settings backup is not configured. See docs/settings-backup.md.</span>
            ) : (
              <>
                <span className="readiness-title">
                  {last
                    ? `Last snapshot ${describeAge(last.ageSeconds)} ago (${new Date(last.takenAt).toLocaleString()}, ${last.reason})`
                    : 'No snapshot yet'}
                </span>
                <span className="readiness-desc">
                  {status.changeWithoutSnapshot && status.lastChange
                    ? `A settings change at ${new Date(status.lastChange.changedAt).toLocaleString()} has no snapshot. It is retried within the hour; take one now to be sure. `
                    : ''}
                  {status.error ? `The snapshot store could not be read: ${status.error}. ` : ''}
                  {status.retentionDays ? `Snapshots are kept ${status.retentionDays} days.` : ''}
                </span>
              </>
            )}
          </div>
          {status.configured && (
            <button type="button" onClick={() => void snapshotNow()} disabled={busy}>Take a snapshot now</button>
          )}
        </div>
      )}

      {status?.configured && (
        <div className="settings-restore">
          <h3>Restore settings to a point in time</h3>
          <label>
            Restore to{' '}
            <input
              type="datetime-local"
              aria-label="Restore to"
              value={at}
              onChange={(e) => { setAt(e.target.value); setPlan(null); }}
            />
          </label>{' '}
          <button type="button" onClick={() => void preview()} disabled={busy || !at}>Preview</button>

          {plan && (
            <div className="restore-plan">
              <p>
                Snapshot from {new Date(plan.snapshot.takenAt).toLocaleString()} ({plan.snapshot.reason}).{' '}
                {plan.changes.length === 0
                  ? 'The settings already match it.'
                  : `${plan.changes.length} change(s); ${plan.loosening} loosen access.`}
              </p>
              {plan.changes.length > 0 && (
                <ul className="restore-changes">
                  {plan.changes.map((c) => (
                    <li key={`${c.table}\u0000${c.partitionKey}\u0000${c.rowKey}`} className={c.loosens ? 'restore-change--loosens' : undefined}>
                      {c.loosens && <strong>Loosens access: </strong>}
                      {c.summary}
                    </li>
                  ))}
                </ul>
              )}
              {plan.loosening > 0 && (
                <label>
                  <input type="checkbox" checked={acknowledged} onChange={(e) => setAcknowledged(e.target.checked)} />{' '}
                  I have read the {plan.loosening} change(s) that loosen access and want them restored
                </label>
              )}
              {plan.changes.length > 0 && (
                <p>
                  <button
                    type="button"
                    onClick={() => void restore()}
                    disabled={busy || (plan.loosening > 0 && !acknowledged)}
                  >
                    Restore these settings
                  </button>
                </p>
              )}
            </div>
          )}
        </div>
      )}
      {message && <p className={`status-msg status-msg--${message.kind}`}>{message.text}</p>}
    </>
  );
}
