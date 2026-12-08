import React, { useCallback, useEffect, useState } from 'react';

interface DenyEntry {
  path: string;
  description: string;
  addedBy: string;
  addedByName?: string;
  addedAt: string;
}

export type DenyListType = 'sharepoint' | 'mail' | 'calendar' | 'onedrive' | 'onenote' | 'contacts' | 'teams' | 'planner' | 'label';

const TYPE_LABELS: Record<DenyListType, string> = {
  sharepoint: 'SharePoint Folders',
  mail: 'Mail Folders',
  calendar: 'Calendars',
  onedrive: 'OneDrive Folders',
  onenote: 'OneNote Notebooks',
  contacts: 'Contact Folders',
  teams: 'Teams',
  planner: 'Planner Plans',
  label: 'Blocked Sensitivity Labels',
};

const ALL_TYPES: DenyListType[] = ['sharepoint', 'mail', 'calendar', 'onedrive', 'onenote', 'contacts', 'teams', 'planner', 'label'];

/**
 * A `label` entry is a Purview sensitivity label id, not a path: any file, message
 * or event carrying that label is refused to agents. The server refuses anything
 * that is not a GUID.
 */
const LABEL_HINT =
  'Files, mail and calendar items carrying one of these Purview labels are refused to agents. ' +
  'Enter the label id (a GUID; Get-Label | ft Name, Guid), and its name as the description.';

interface Props {
  /** 'global' = admin-managed deny list; 'user' = per-user personal list */
  scope: 'global' | 'user';
  userId: string;
  /** When scope='user', this is the target user ID (may differ from admin's userId) */
  targetUserId?: string;
  /** When scope='user', manage this agent key's own entries instead of a user's */
  keyId?: string;
  /** When true, hides add/remove controls and shows a "Global Admin Setting" badge instead */
  readOnly?: boolean;
  /** Overrides the badge text shown in place of Remove when readOnly */
  readOnlyBadge?: string;
  /** Overrides the default card heading */
  label?: string;
  /** Pre-fills the SharePoint path input (e.g. from FolderBrowser selection) */
  externalSpPath?: string;
  /** Pre-fills the mail path input (e.g. from MailFolderBrowser selection) */
  externalMailPath?: string;
  /** Display name of the logged-in user, stored alongside the UUID addedBy */
  addedByName?: string;
  /** When true, hides the path input and Block button (entries added externally) */
  hideAddInput?: boolean;
  /** Limit which service types are rendered (default: all) */
  visibleTypes?: DenyListType[];
  /** When true, skip the .card wrapper and h2 heading (used when nested in CollapsibleSection) */
  bare?: boolean;
}

async function apiFetch(path: string, userId: string, options?: RequestInit) {
  const res = await fetch(`/api/${path}`, {
    ...options,
    headers: { 'x-user-id': userId, 'Content-Type': 'application/json', ...(options?.headers ?? {}) },
  });
  if (!res.ok) {
    const body = await res.json().catch(() => ({}));
    throw new Error(body.error ?? `${res.status} ${res.statusText}`);
  }
  return res.json();
}

export default function DenyListManager({ scope, userId, targetUserId, keyId, readOnly = false, readOnlyBadge = 'Global Admin Setting', label, externalSpPath, externalMailPath, addedByName, hideAddInput = false, visibleTypes, bare = false }: Props) {
  const [entries, setEntries] = useState<Record<DenyListType, DenyEntry[]>>({
    sharepoint: [], mail: [], calendar: [], onedrive: [], onenote: [], contacts: [], teams: [], planner: [], label: [],
  });
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [newPath, setNewPath] = useState<Record<DenyListType, string>>({
    sharepoint: '', mail: '', calendar: '', onedrive: '', onenote: '', contacts: '', teams: '', planner: '', label: '',
  });
  const [newDesc, setNewDesc] = useState<Record<DenyListType, string>>({
    sharepoint: '', mail: '', calendar: '', onedrive: '', onenote: '', contacts: '', teams: '', planner: '', label: '',
  });

  useEffect(() => { if (externalSpPath) setNewPath((p) => ({ ...p, sharepoint: externalSpPath })); }, [externalSpPath]);
  useEffect(() => { if (externalMailPath) setNewPath((p) => ({ ...p, mail: externalMailPath })); }, [externalMailPath]);

  const listEndpoint = scope === 'global' ? 'manage/deny-list/global' : 'manage/deny-list/user';
  const resolvedKey = scope === 'user' ? keyId : undefined;
  const resolvedTarget = scope === 'user' && !resolvedKey ? (targetUserId ?? userId) : undefined;
  // Who the entries belong to, as the API takes it: a key, a user, or neither (global).
  const subjectQuery = resolvedKey
    ? `&keyId=${encodeURIComponent(resolvedKey)}`
    : resolvedTarget ? `&targetUserId=${resolvedTarget}` : '';
  const subjectBody = resolvedKey
    ? { keyId: resolvedKey }
    : resolvedTarget ? { targetUserId: resolvedTarget } : {};
  const activeTypes = visibleTypes ?? ALL_TYPES;

  const load = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const results = await Promise.all(
        activeTypes.map((type) =>
          apiFetch(
            `${listEndpoint}?type=${type}${subjectQuery}`,
            userId
          ).then((data) => ({ type, entries: (data.entries ?? []) as DenyEntry[] }))
        )
      );
      setEntries((prev) => {
        const next = { ...prev };
        for (const r of results) next[r.type] = r.entries;
        return next;
      });
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : 'Failed to load deny list');
    } finally {
      setLoading(false);
    }
  }, [listEndpoint, userId, subjectQuery, activeTypes.join(',')]); // eslint-disable-line react-hooks/exhaustive-deps

  useEffect(() => { void load(); }, [load]);

  const addEntry = async (type: DenyListType, path: string, description: string) => {
    if (!path.trim()) return;
    setError(null);
    try {
      await apiFetch(
        scope === 'global' ? 'manage/deny-list/global' : 'manage/deny-list/user',
        userId,
        {
          method: 'POST',
          body: JSON.stringify({
            type,
            path: path.trim(),
            description: description.trim(),
            ...subjectBody,
            ...(addedByName ? { addedByName } : {}),
          }),
        }
      );
      setNewPath((p) => ({ ...p, [type]: '' }));
      setNewDesc((d) => ({ ...d, [type]: '' }));
      await load();
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : 'Failed to add entry');
    }
  };

  const removeEntry = async (type: DenyListType, path: string) => {
    setError(null);
    try {
      await apiFetch(
        scope === 'global' ? 'manage/deny-list/global' : 'manage/deny-list/user',
        userId,
        {
          method: 'DELETE',
          body: JSON.stringify({
            type,
            path,
            ...subjectBody,
          }),
        }
      );
      await load();
    } catch (e: unknown) {
      setError(e instanceof Error ? e.message : 'Failed to remove entry');
    }
  };

  const renderTable = (type: DenyListType) => {
    // eslint-disable-next-line security/detect-object-injection -- type is the DenyListType union and entries is a Record<DenyListType, ...>
    const typeEntries = entries[type];
    // eslint-disable-next-line security/detect-object-injection -- as above, Record<DenyListType, string>
    const path = newPath[type];
    // eslint-disable-next-line security/detect-object-injection -- as above, Record<DenyListType, string>
    const desc = newDesc[type];
    return (
      <div key={type} style={{ marginBottom: 20 }}>
        <h3>
          {/* eslint-disable-next-line security/detect-object-injection -- type is the DenyListType union and TYPE_LABELS a Record<DenyListType, string> */}
          {TYPE_LABELS[type]}
          <span className="badge-count">{typeEntries.length}</span>
        </h3>
        {type === 'label' && <p className="section-hint">{LABEL_HINT}</p>}

        {typeEntries.length === 0 ? (
          <p className="empty-state">No entries.</p>
        ) : (
          <table className="deny-table">
            <thead>
              <tr>
                <th>{type === 'label' ? 'Label id' : 'Path'}</th>
                {scope === 'global' && <th>Description</th>}
                <th>Added by</th>
                <th>Date</th>
                <th></th>
              </tr>
            </thead>
            <tbody>
              {typeEntries.map((e) => (
                <tr key={e.path}>
                  <td style={{ fontFamily: 'monospace', fontSize: 12 }}>{e.path}</td>
                  {scope === 'global' && <td>{e.description}</td>}
                  <td>{e.addedByName || e.addedBy}</td>
                  <td>{new Date(e.addedAt).toLocaleDateString()}</td>
                  <td>
                    {readOnly ? (
                      <span className="admin-setting-badge">{readOnlyBadge}</span>
                    ) : (
                      <button className="remove-btn" onClick={() => removeEntry(type, e.path)}>
                        Remove
                      </button>
                    )}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        )}

        {!readOnly && !hideAddInput && (
          <div style={{ display: 'flex', gap: 8, marginTop: 10 }}>
            <input
              style={{ flex: 2, padding: '5px 8px', fontSize: 13, border: '1px solid #ccc', borderRadius: 4 }}
              placeholder={type === 'label' ? 'Label id, e.g. 5feba255-812e-446a-ac59-a7044ef827b5' : 'Path'}
              value={path}
              onChange={(e) => setNewPath((p) => ({ ...p, [type]: e.target.value }))}
              onKeyDown={(e) => e.key === 'Enter' && addEntry(type, path, desc)}
            />
            {scope === 'global' && (
              <input
                style={{ flex: 1, padding: '5px 8px', fontSize: 13, border: '1px solid #ccc', borderRadius: 4 }}
                placeholder="Description (optional)"
                value={desc}
                onChange={(e) => setNewDesc((d) => ({ ...d, [type]: e.target.value }))}
                onKeyDown={(e) => e.key === 'Enter' && addEntry(type, path, desc)}
              />
            )}
            <button
              style={{ padding: '5px 14px', background: '#0078d4', color: '#fff', border: 'none', borderRadius: 4, cursor: 'pointer', fontSize: 13 }}
              onClick={() => addEntry(type, path, desc)}
            >
              Block
            </button>
          </div>
        )}
      </div>
    );
  };

  const title = label ?? (scope === 'global' ? 'Global Deny List' : 'Personal Deny List');

  const content = (
    <>
      {loading && <p style={{ color: '#666', fontSize: 13 }}>Loading…</p>}
      {error && <p className="error-msg">{error}</p>}
      {!loading && activeTypes.map((type) => renderTable(type))}
    </>
  );

  if (bare) return content;

  return (
    <div className="card">
      <h2>{title}</h2>
      {content}
    </div>
  );
}
