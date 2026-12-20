import React, { useEffect, useState } from 'react';

interface ChosenSite {
  siteId: string;
  name: string;
  lifetime: string;
  chosenAt: string;
  chosenBy: string;
  expiresAt: string | null;
}

interface State {
  notice: string;
  lifetimes: string[];
  defaultLifetime: string;
  sites: ChosenSite[];
}

interface Props {
  /** The allow-list. Only a site on it can be chosen. */
  allowedSites: Array<{ id: string; name: string }>;
}

const LIFETIME_LABELS: Record<string, string> = {
  '14d': '14 days',
  '30d': '30 days',
  '90d': '90 days',
  '180d': '180 days',
  '365d': '365 days',
  always: 'Always',
};

function lifetimeLabel(value: string): string {
  return Object.prototype.hasOwnProperty.call(LIFETIME_LABELS, value) ? LIFETIME_LABELS[value as keyof typeof LIFETIME_LABELS] : value;
}

/**
 * The shared sites the retrieval index reads with the sync copy's own
 * identity. Shown only when the server has chosen sites turned on. Picking a
 * site shows what that means, and the pick can't be sent until it has been
 * confirmed.
 */
export default function IndexedSites({ allowedSites }: Props) {
  const [state, setState] = useState<State | null>(null);
  const [siteId, setSiteId] = useState('');
  const [lifetime, setLifetime] = useState('');
  const [acknowledged, setAcknowledged] = useState(false);
  const [saving, setSaving] = useState(false);
  const [statusMsg, setStatusMsg] = useState<{ kind: 'ok' | 'error'; text: string } | null>(null);

  const load = async () => {
    const r = await fetch('/api/manage/indexed-sites', { credentials: 'same-origin' });
    if (!r.ok) return;
    const data = (await r.json()) as State;
    setState(data);
    setLifetime((current) => current || data.defaultLifetime);
  };

  useEffect(() => {
    void load().catch(() => {});
  }, []);

  if (!state) return null;

  const chosenIds = new Set(state.sites.map((s) => s.siteId));
  const available = allowedSites.filter((s) => !chosenIds.has(s.id));

  const choose = async () => {
    setSaving(true);
    setStatusMsg(null);
    try {
      const res = await fetch('/api/manage/indexed-sites', {
        method: 'POST',
        credentials: 'same-origin',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ siteId, lifetime, acknowledgeEverythingIndexed: acknowledged }),
      });
      if (!res.ok) {
        const data = (await res.json()) as { error?: string };
        throw new Error(data.error ?? `HTTP ${res.status}`);
      }
      setSiteId('');
      setAcknowledged(false);
      setStatusMsg({ kind: 'ok', text: 'Chosen. Grant the site to the sync identity with the site identity script before it is read.' });
      await load();
    } catch (err) {
      setStatusMsg({ kind: 'error', text: err instanceof Error ? err.message : String(err) });
    } finally {
      setSaving(false);
    }
  };

  const remove = async (id: string) => {
    setSaving(true);
    setStatusMsg(null);
    try {
      const res = await fetch(`/api/manage/indexed-sites?siteId=${encodeURIComponent(id)}`, { method: 'DELETE', credentials: 'same-origin' });
      if (!res.ok) throw new Error(`HTTP ${res.status}`);
      setStatusMsg({ kind: 'ok', text: 'Removed. Remove the site\'s grant with the site identity script too; the audit fails until you do.' });
      await load();
    } catch (err) {
      setStatusMsg({ kind: 'error', text: err instanceof Error ? err.message : String(err) });
    } finally {
      setSaving(false);
    }
  };

  return (
    <>
      <p style={{ fontSize: 13, color: '#374151', margin: '0 0 12px' }}>
        Shared sites the retrieval index reads with the sync copy&apos;s own identity. A site must be on the allow-list.
      </p>
      {state.sites.length > 0 && (
        <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: 13, marginBottom: 12 }}>
          <thead>
            <tr style={{ borderBottom: '1px solid #e0e0e0' }}>
              <th style={{ textAlign: 'left', padding: '6px 8px', fontWeight: 600 }}>Name</th>
              <th style={{ textAlign: 'left', padding: '6px 8px', fontWeight: 600 }}>Site id</th>
              <th style={{ textAlign: 'left', padding: '6px 8px', fontWeight: 600 }}>Until</th>
              <th style={{ width: 80 }} />
            </tr>
          </thead>
          <tbody>
            {state.sites.map((s) => (
              <tr key={s.siteId} style={{ borderBottom: '1px solid #f0f0f0' }}>
                <td style={{ padding: '6px 8px' }}>{s.name}</td>
                <td style={{ padding: '6px 8px', fontFamily: 'monospace', fontSize: 12 }}>{s.siteId}</td>
                <td style={{ padding: '6px 8px' }}>{s.expiresAt ? new Date(s.expiresAt).toLocaleDateString() : 'Always'}</td>
                <td style={{ padding: '4px 8px' }}>
                  <button className="remove-btn" disabled={saving} onClick={() => void remove(s.siteId)}>Remove</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      )}
      <div style={{ display: 'flex', gap: 8, alignItems: 'center' }}>
        <select
          aria-label="Site to index"
          style={{ flex: 1, padding: '6px 8px', fontSize: 13, borderRadius: 4, border: '1px solid #ccc' }}
          value={siteId}
          onChange={(e) => { setSiteId(e.target.value); setAcknowledged(false); }}
          disabled={saving}
        >
          <option value="">— select an allowed site to index —</option>
          {available.map((s) => <option key={s.id} value={s.id}>{s.name}</option>)}
        </select>
        <select
          aria-label="How long"
          style={{ padding: '6px 8px', fontSize: 13, borderRadius: 4, border: '1px solid #ccc' }}
          value={lifetime}
          onChange={(e) => setLifetime(e.target.value)}
          disabled={saving}
        >
          {state.lifetimes.map((l) => <option key={l} value={l}>{lifetimeLabel(l)}</option>)}
        </select>
      </div>
      {siteId && (
        <div role="alert" style={{ marginTop: 10, padding: '8px 10px', background: '#fffbeb', border: '1px solid #f59e0b', borderRadius: 4, fontSize: 13 }}>
          <p style={{ margin: '0 0 8px' }}>{state.notice}</p>
          <label style={{ display: 'flex', gap: 6, alignItems: 'center' }}>
            <input type="checkbox" checked={acknowledged} onChange={(e) => setAcknowledged(e.target.checked)} disabled={saving} />
            I understand that everything in this site will be indexed.
          </label>
        </div>
      )}
      <div style={{ marginTop: 8 }}>
        <button className="primary-btn" disabled={!siteId || !acknowledged || saving} onClick={() => void choose()}>
          Index this site
        </button>
      </div>
      {statusMsg && <p className={`status-msg status-msg--${statusMsg.kind}`}>{statusMsg.text}</p>}
    </>
  );
}
