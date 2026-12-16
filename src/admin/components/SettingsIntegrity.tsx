import React, { useCallback, useEffect, useState } from 'react';

// Mirrors SettingsIntegrity in src/services/settingsIntegrity.ts.
interface MissingSetting {
  id: string;
  table: string;
  label: string;
}

interface Integrity {
  status: 'ok' | 'missing';
  missing: MissingSetting[];
  configuredAt?: string;
  confirmedBy?: string;
}

interface Props {
  /** Logged-in admin's userId (for auth headers) */
  userId: string;
}

/**
 * Shown at the top of the Admin view only when this deployment's settings are
 * missing from storage. While they are, every Microsoft 365 call is refused
 * (services/settingsIntegrity.ts). The administrator restores them, from a
 * backup or by entering them again below, and then confirms; confirming also
 * accepts that anything not restored stays at its default, which for the deny
 * lists and overrides is empty.
 */
export default function SettingsIntegrity({ userId }: Props) {
  const [integrity, setIntegrity] = useState<Integrity | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [confirming, setConfirming] = useState(false);

  const load = useCallback(async () => {
    try {
      const res = await fetch('/api/manage/settings-integrity', { headers: { 'x-user-id': userId } });
      const data = (await res.json().catch(() => ({}))) as Integrity & { error?: string };
      if (!res.ok) throw new Error(data.error ?? `HTTP ${res.status}`);
      setIntegrity(data);
      setError(null);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }, [userId]);

  useEffect(() => { void load(); }, [load]);

  const confirm = async () => {
    setConfirming(true);
    try {
      const res = await fetch('/api/manage/settings-integrity', {
        method: 'POST',
        headers: { 'x-user-id': userId, 'Content-Type': 'application/json' },
        body: JSON.stringify({ confirm: true }),
      });
      const data = (await res.json().catch(() => ({}))) as { error?: string };
      if (!res.ok) throw new Error(data.error ?? `HTTP ${res.status}`);
      await load();
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setConfirming(false);
    }
  };

  if (error) {
    return (
      <div className="card readiness-card readiness-card--open">
        <h2>Settings</h2>
        <div className="error-msg">Settings integrity could not be read: {error}</div>
      </div>
    );
  }
  if (!integrity || integrity.status === 'ok') return null;

  return (
    <div className="card readiness-card readiness-card--open" role="alert">
      <h2>Settings missing</h2>
      <p className="section-hint">
        These settings were configured and are no longer in storage, so every Microsoft 365 call
        is refused. Restore them from a backup or enter them again below, then confirm. Anything
        not restored when you confirm stays at its default, and for deny lists and overrides that
        means empty.
      </p>
      <ul className="readiness-list">
        {integrity.missing.map((m) => (
          <li key={m.id} className="readiness-check readiness-check--open">
            <span className="readiness-status">Missing</span>
            <div className="readiness-info">
              <span className="readiness-title">{m.label}</span>
              <span className="readiness-desc">Table <code>{m.table}</code></span>
            </div>
          </li>
        ))}
      </ul>
      <button onClick={() => { void confirm(); }} disabled={confirming}>
        {confirming ? 'Confirming…' : 'Confirm settings'}
      </button>
    </div>
  );
}
