import { useCallback, useEffect, useState } from 'react';
import CollapsibleSection from './CollapsibleSection';

// Mirrors services/indexConsole/consoleService.ts. The console shows nothing
// while the feature is off: every route answers 404 and the section stays hidden.

type Lifetime = '14d' | '30d' | '90d' | '180d' | '365d' | 'always';
type ClearKind = 'stop' | 'rebuild';
type Target = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string } | { kind: 'firm' };

interface Menu { lifetimes: Lifetime[]; defaultLifetime: Lifetime }

interface ClearView {
  requestId: string;
  kind: ClearKind;
  target: Target;
  requestedAt: string;
  state: 'joined' | 'not_cleared_yet' | 'under_way' | 'done';
  /** For a webhook rebuild joined to a later slot: when it goes. */
  slotAt?: string | null;
  tries: number;
  lastCode: string | null;
  countBefore: number | null;
  countAfter: number | null;
  backupExpiresAt: string | null;
}

interface PersonView {
  menu: Menu;
  notice: string;
  grant: null | { lifetime: Lifetime; expiresAt: string | null; reminderAt: string | null; lastSyncAt: string | null };
  indexAvailable: boolean;
  mailbox: null | { lastSuccess: string | null; lastError: string | null; coverage?: number | null; firstPass?: 'running' | 'finished' };
  clears: ClearView[];
  readsToday: number | null;
  suspended: boolean;
}

interface AdminView {
  menu: Menu;
  siteNotice: string;
  indexAvailable: boolean;
  mailboxes: Array<{ owner: string; email: string | null; lastSuccess: string | null; lastError: string | null; expiresAt: string | null }>;
  sites: Array<{ siteId: string; name: string; lifetime: Lifetime; expiresAt: string | null; expired: boolean; lastSuccess: string | null; lastError: string | null; coverage: number | null; firstPass: 'running' | 'finished' | null; indexLoading: boolean }>;
  pickable: Array<{ id: string; name: string }>;
  signals: Array<{ signal: string; state: 'ok' | 'alert'; at: string | null }>;
  clears: ClearView[];
  suspended: { suspended: boolean; by: string | null; at: string | null };
}

const LIFETIME_LABELS: ReadonlyMap<Lifetime, string> = new Map<Lifetime, string>([
  ['14d', '14 days'],
  ['30d', '30 days'],
  ['90d', '90 days'],
  ['180d', '180 days'],
  ['365d', '365 days'],
  ['always', 'Always'],
]);

function label(l: Lifetime): string {
  return LIFETIME_LABELS.get(l) ?? l;
}

function when(iso: string | null): string {
  return iso ? new Date(iso).toLocaleString() : 'never';
}

async function call<T>(url: string, userId: string, body?: unknown): Promise<{ status: number; data: T & { error?: string } }> {
  const res = await fetch(url, {
    method: body === undefined ? 'GET' : 'POST',
    headers: { 'x-user-id': userId, ...(body === undefined ? {} : { 'Content-Type': 'application/json' }) },
    body: body === undefined ? undefined : JSON.stringify(body),
  });
  const data = (await res.json().catch(() => ({}))) as T & { error?: string };
  return { status: res.status, data };
}

function LifetimePicker({ menu, value, onChange }: { menu: Menu; value: Lifetime; onChange: (l: Lifetime) => void }) {
  return (
    <select aria-label="How long" value={value} onChange={(e) => onChange(e.target.value as Lifetime)}>
      {menu.lifetimes.map((l) => (
        <option key={l} value={l}>{label(l)}</option>
      ))}
    </select>
  );
}

/** One clear: not cleared yet until the index records it, then the counts and the backup date. */
function ClearRow({ c }: { c: ClearView }) {
  const what = c.kind === 'stop' ? 'Clear and stop' : 'Clear and rebuild';
  if (c.state === 'joined') {
    return (
      <li className="readiness-check readiness-check--open">
        <span className="readiness-status">Waiting for its slot</span>
        <div className="readiness-info">
          <span className="readiness-title">{what} from another system, asked {when(c.requestedAt)}</span>
          <span className="readiness-desc">
            A rebuild through the webhook runs at most once an hour. This one goes at {when(c.slotAt ?? null)}, and nothing is searched or synced for it meanwhile.
          </span>
        </div>
      </li>
    );
  }
  if (c.state === 'not_cleared_yet') {
    return (
      <li className="readiness-check readiness-check--open">
        <span className="readiness-status">Not cleared yet</span>
        <div className="readiness-info">
          <span className="readiness-title">{what}, asked {when(c.requestedAt)}</span>
          <span className="readiness-desc">
            The index has not recorded it. Nothing is searched or synced for it meanwhile, and it is tried again every minute
            {c.tries ? ` (${c.tries} tries so far)` : ''}.
          </span>
        </div>
      </li>
    );
  }
  return (
    <li className="readiness-check">
      <span className="readiness-status">{c.state === 'done' ? 'Cleared' : 'Under way'}</span>
      <div className="readiness-info">
        <span className="readiness-title">{what}, asked {when(c.requestedAt)}</span>
        <span className="readiness-desc">
          Entries before: {c.countBefore ?? 'unknown'}. After: {c.countAfter ?? 'still counting'}.
          {c.backupExpiresAt ? ` The last backup holding them expires ${when(c.backupExpiresAt)}.` : ''}
        </span>
      </div>
    </li>
  );
}

/** Asks which kind of clear, then sends it. */
function ClearButtons({ onClear, busy }: { onClear: (kind: ClearKind) => void; busy: boolean }) {
  const [asking, setAsking] = useState(false);
  if (!asking) return <button disabled={busy} onClick={() => setAsking(true)}>Clear now…</button>;
  return (
    <div className="settings-restore">
      <p className="section-hint">Rebuild empties it and syncs it again from the start. Stop empties it and ends the reading until someone opts in again.</p>
      <button disabled={busy} onClick={() => { setAsking(false); onClear('rebuild'); }}>Clear and rebuild</button>{' '}
      <button disabled={busy} onClick={() => { setAsking(false); onClear('stop'); }}>Clear and stop</button>{' '}
      <button disabled={busy} onClick={() => setAsking(false)}>Cancel</button>
    </div>
  );
}

/** While a clear isn't done, the page is read again this often, so it moves on to done with its counts without a reload. */
export const CLEAR_POLL_MS = 15_000;

/** Read the page again every CLEAR_POLL_MS while any clear on it isn't done. */
function usePollWhileClearing(clears: ClearView[] | undefined, load: () => Promise<void>): void {
  const clearing = (clears ?? []).some((c) => c.state !== 'done');
  useEffect(() => {
    if (!clearing) return;
    const timer = setInterval(() => { void load(); }, CLEAR_POLL_MS);
    return () => clearInterval(timer);
  }, [clearing, load]);
}

const REFUSAL_MESSAGES: ReadonlyMap<string, string> = new Map([
  ['not_recorded', 'The index took the opt-in, but this server could not record your grant, so nothing will be read. Opt in again.'],
]);

const AGREE_MESSAGES: ReadonlyMap<string, string> = new Map([
  ['held', 'A clear of your mailbox is still waiting for the index, so the opt-in was not sent. Try again once it shows as cleared.'],
  ['refused', 'The index refused this opt-in, because something stopped your mailbox after this screen was shown. Look at the page again and opt in again if you still want to.'],
  ['try_again', 'The index could not take the opt-in just now. Nothing was recorded. Try again in a minute.'],
]);

/** A person's own mailbox. */
export function IndexMyMailbox({ userId }: { userId: string }) {
  const [view, setView] = useState<PersonView | null>(null);
  const [hidden, setHidden] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [message, setMessage] = useState<string | null>(null);
  const [screenId, setScreenId] = useState<string | null>(null);
  const [lifetime, setLifetime] = useState<Lifetime>('90d');
  const [busy, setBusy] = useState(false);

  const load = useCallback(async () => {
    try {
      const { status, data } = await call<PersonView>('/api/manage/index/me', userId);
      if (status === 404) { setHidden(true); return; }
      if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
      setView(data);
      setError(null);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }, [userId]);

  // Back from consenting: hand the code to the server under this console session, then forget it.
  useEffect(() => {
    const hash = window.location.hash;
    if (!hash.startsWith('#index-consent')) return;
    window.history.replaceState(null, '', window.location.pathname + window.location.search);
    const params = new URLSearchParams(hash.slice('#index-consent'.length).replace(/^&/, ''));
    const screen = params.get('screen');
    const code = params.get('code');
    if (!screen || !code) { setMessage('Consent was not given, so nothing changed.'); return; }
    void (async () => {
      setBusy(true);
      try {
        const { status, data } = await call<{ outcome: string; code?: string }>('/api/manage/index/me/agree', userId, { screenId: screen, code });
        if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
        setMessage(data.outcome === 'accepted' ? 'Your mailbox is in the index.' : (data.code && REFUSAL_MESSAGES.get(data.code)) || AGREE_MESSAGES.get(data.outcome) || `Not opted in (${data.code ?? data.outcome}).`);
      } catch (err: unknown) {
        setError(err instanceof Error ? err.message : String(err));
      } finally {
        setBusy(false);
        void load();
      }
    })();
  }, [userId, load]);

  useEffect(() => { void load(); }, [load]);
  usePollWhileClearing(view?.clears, load);

  const showScreen = async (kind: 'opt_in' | 'renewal') => {
    setBusy(true);
    setMessage(null);
    try {
      const { status, data } = await call<{ screenId: string; menu: Menu }>('/api/manage/index/me/screen', userId, { kind });
      if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
      setScreenId(data.screenId);
      setLifetime(data.menu.defaultLifetime);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  const agree = async () => {
    if (!screenId) return;
    setBusy(true);
    try {
      const { status, data } = await call<{ consentUrl?: string; held?: boolean }>('/api/manage/index/me/consent', userId, { screenId, lifetime });
      if (status === 409 && data.held) { setMessage(AGREE_MESSAGES.get('held') ?? null); setScreenId(null); return; }
      if (status !== 200 || !data.consentUrl) throw new Error(data.error ?? `HTTP ${status}`);
      window.location.assign(data.consentUrl);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
    }
  };

  const clear = async (kind: ClearKind) => {
    setBusy(true);
    try {
      const { status, data } = await call<ClearView>('/api/manage/index/me/clear', userId, { kind });
      if (status !== 202) throw new Error(data.error ?? `HTTP ${status}`);
      setMessage(data.state === 'not_cleared_yet' ? 'Not cleared yet: the index has not recorded it. Your mailbox is no longer searched or synced while it waits.' : 'The index has recorded the clear.');
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
      void load();
    }
  };

  if (hidden) return null;
  if (error && !view) return <div className="card"><h2>Search index</h2><div className="error-msg">{error}</div></div>;
  if (!view) return null;

  const m = view.mailbox;
  return (
    <div className="card">
      <h2>Search index</h2>
      {message && <p className="section-hint" role="status">{message}</p>}
      {error && <div className="error-msg">{error}</div>}
      {view.suspended && <p className="section-hint">An administrator has paused syncing. Your choice is kept.</p>}
      {view.grant ? (
        <>
          <p>
            Your mailbox is in the index for {label(view.grant.lifetime).toLowerCase()}
            {view.grant.expiresAt ? `, until ${when(view.grant.expiresAt)}` : ', with no end date'}.
            {view.grant.reminderAt ? ` A reminder is on your calendar for ${when(view.grant.reminderAt)}.` : ''}
          </p>
          <ul className="readiness-list">
            <li className="readiness-check">
              <span className="readiness-status">{view.indexAvailable ? (m?.lastError ? 'Error' : 'Syncing') : 'Unknown'}</span>
              <div className="readiness-info">
                <span className="readiness-title">Last synced {when(m?.lastSuccess ?? null)}</span>
                <span className="readiness-desc">
                  {!view.indexAvailable
                    ? 'The index could not be asked just now.'
                    : `Coverage ${m?.coverage ?? 'not measured yet'}${typeof m?.coverage === 'number' ? '%' : ''}` +
                      `${m?.firstPass === 'running' ? ', first pass still running' : ''}` +
                      `${m?.lastError ? `. Last error: ${m.lastError}` : ''}.`}
                  {view.readsToday !== null ? ` Read ${view.readsToday} times today.` : ''}
                </span>
              </div>
            </li>
          </ul>
          <button disabled={busy} onClick={() => { void showScreen('renewal'); }}>Renew or change the length</button>{' '}
          <button disabled={busy} onClick={() => { void clear('stop'); }}>Opt out</button>{' '}
          <ClearButtons busy={busy} onClear={(k) => { void clear(k); }} />
        </>
      ) : (
        <>
          <p className="section-hint">Your mailbox is not in the index. Searches by meaning use keywords for your mail.</p>
          <button disabled={busy} onClick={() => { void showScreen('opt_in'); }}>Opt in…</button>
        </>
      )}
      {screenId && (
        <div className="settings-restore">
          <p className="section-hint">{view.notice}</p>
          <label>How long: <LifetimePicker menu={view.menu} value={lifetime} onChange={setLifetime} /></label>{' '}
          <button disabled={busy} onClick={() => { void agree(); }}>Agree and continue to Microsoft</button>{' '}
          <button disabled={busy} onClick={() => setScreenId(null)}>Cancel</button>
        </div>
      )}
      {view.clears.length > 0 && <ul className="readiness-list">{view.clears.map((c) => <ClearRow key={c.requestId} c={c} />)}</ul>}
    </div>
  );
}

// Mirrors services/indexChanges/admin.ts. Hidden while the webhook is off.

type ChangeAction = 'check' | 'rebuild' | 'stop';

interface SystemCredential {
  systemId: string;
  name: string;
  limits: { actions: ChangeAction[]; mailboxes: 'any' | string[]; sites: string[] };
  auth: { kind: 'entra'; objectId: string } | { kind: 'secret'; expiresAt: string };
  createdAt: string;
  createdBy: string;
  revokedAt: string | null;
}

interface SystemsView {
  systems: SystemCredential[];
  capped: Array<{ target: { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string } | null; heldAt: string | null }>;
}

const ACTIONS: ChangeAction[] = ['check', 'rebuild', 'stop'];

function listOf(text: string): string[] {
  return text.split(/[\s,]+/).map((t) => t.trim()).filter((t) => t !== '');
}

/**
 * Other systems that call the webhook: their credentials, issued and revoked
 * here, and the partitions the rebuild cap holds. Renders nothing while the
 * webhook is off.
 */
export function IndexSystems({ userId, busy, onRebuild }: { userId: string; busy: boolean; onRebuild: (target: Target) => void }) {
  const [view, setView] = useState<SystemsView | null>(null);
  const [hidden, setHidden] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [issued, setIssued] = useState<{ name: string; systemId: string; secret: string | null } | null>(null);
  const [name, setName] = useState('');
  const [actions, setActions] = useState<ChangeAction[]>(['check']);
  const [anyMailbox, setAnyMailbox] = useState(false);
  const [mailboxes, setMailboxes] = useState('');
  const [sites, setSites] = useState('');
  const [authKind, setAuthKind] = useState<'secret' | 'entra'>('secret');
  const [days, setDays] = useState(90);
  const [objectId, setObjectId] = useState('');

  const load = useCallback(async () => {
    try {
      const { status, data } = await call<SystemsView>('/api/manage/index/admin/systems', userId);
      if (status === 404) { setHidden(true); return; }
      if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
      setView(data);
      setError(null);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }, [userId]);

  useEffect(() => { void load(); }, [load]);

  const issue = async () => {
    setError(null);
    const body = {
      name,
      limits: { actions, mailboxes: anyMailbox ? 'any' : listOf(mailboxes), sites: listOf(sites) },
      auth: authKind === 'secret' ? { kind: 'secret', days } : { kind: 'entra', objectId: objectId.trim() },
    };
    const { status, data } = await call<{ system: SystemCredential; secret: string | null }>('/api/manage/index/admin/systems', userId, body);
    if (status !== 201) { setError(data.error ?? `HTTP ${status}`); return; }
    setIssued({ name: data.system.name, systemId: data.system.systemId, secret: data.secret });
    setName('');
    void load();
  };

  const revoke = async (s: SystemCredential) => {
    if (!window.confirm(`Revoke the credential for ${s.name}? Its next call is refused.`)) return;
    const { status, data } = await call<{ ok: boolean }>(`/api/manage/index/admin/systems/${encodeURIComponent(s.systemId)}/revoke`, userId, {});
    if (status !== 200) setError(data.error ?? `HTTP ${status}`);
    void load();
  };

  if (hidden || !view) return error ? <div className="error-msg">{error}</div> : null;

  return (
    <>
      <h3>Other systems</h3>
      <p className="section-hint">
        Systems the firm runs can ask this server to check, rebuild or stop what the index holds, through the webhook at /api/index/changes.
        Each has its own credential, limited to the actions and the mailboxes or sites named here. None can search, read, opt anyone in or clear the whole firm.
      </p>
      {error && <div className="error-msg">{error}</div>}
      {issued && (
        <div className="settings-restore" role="status">
          <p>Issued for {issued.name}. Its id is <code>{issued.systemId}</code>.</p>
          {issued.secret && <p>Its signing secret, shown this once: <code>{issued.secret}</code></p>}
          <button onClick={() => setIssued(null)}>Done</button>
        </div>
      )}
      <ul className="readiness-list">
        {view.systems.map((s) => (
          <li key={s.systemId} className={`readiness-check${s.revokedAt ? ' readiness-check--open' : ''}`}>
            <span className="readiness-status">{s.revokedAt ? 'Revoked' : s.auth.kind === 'secret' && Date.parse(s.auth.expiresAt) <= Date.now() ? 'Expired' : 'Active'}</span>
            <div className="readiness-info">
              <span className="readiness-title">{s.name}</span>
              <span className="readiness-desc">
                May ask {s.limits.actions.join(', ')} for {s.limits.mailboxes === 'any' ? 'any person\'s mailbox' : `${s.limits.mailboxes.length} named mailboxes`} and {s.limits.sites.length} named sites.
                {' '}{s.auth.kind === 'entra' ? `Entra identity ${s.auth.objectId}.` : `Signed requests, secret until ${when(s.auth.expiresAt)}.`}
                {s.revokedAt ? ` Revoked ${when(s.revokedAt)}.` : ''}
              </span>
              {!s.revokedAt && <span><button disabled={busy} onClick={() => { void revoke(s); }}>Revoke</button></span>}
            </div>
          </li>
        ))}
      </ul>
      <div className="settings-restore">
        <label>Name: <input value={name} onChange={(e) => setName(e.target.value)} /></label>
        <br />
        {ACTIONS.map((a) => (
          <label key={a}>
            <input type="checkbox" checked={actions.includes(a)} onChange={(e) => setActions(e.target.checked ? [...actions, a] : actions.filter((x) => x !== a))} /> {a}{' '}
          </label>
        ))}
        <br />
        <label><input type="checkbox" checked={anyMailbox} onChange={(e) => setAnyMailbox(e.target.checked)} /> Any person&apos;s mailbox</label>
        {!anyMailbox && <label> or these people, by object id: <input value={mailboxes} onChange={(e) => setMailboxes(e.target.value)} /></label>}
        <br />
        <label>Sites, by id: <input value={sites} onChange={(e) => setSites(e.target.value)} /></label>
        <br />
        <label><input type="radio" checked={authKind === 'secret'} onChange={() => setAuthKind('secret')} /> Signing secret, for</label>{' '}
        <input type="number" aria-label="Days" min={1} max={365} value={days} onChange={(e) => setDays(Number(e.target.value))} /> days{' '}
        <label><input type="radio" checked={authKind === 'entra'} onChange={() => setAuthKind('entra')} /> Entra identity, object id</label>{' '}
        <input aria-label="Object id" value={objectId} onChange={(e) => setObjectId(e.target.value)} disabled={authKind !== 'entra'} />
        <br />
        <button disabled={busy || name.trim() === '' || actions.length === 0} onClick={() => { void issue(); }}>Issue credential</button>
      </div>
      {view.capped.length > 0 && (
        <>
          <h4>Held by the rebuild cap</h4>
          <p className="section-hint">These were asked to rebuild a fourth time in 24 hours through the webhook. A rebuild from this console releases one.</p>
          <ul className="readiness-list">
            {view.capped.map((c) => (
              <li key={c.target ? JSON.stringify(c.target) : `unreadable-${c.heldAt ?? ''}`} className="readiness-check readiness-check--open">
                <span className="readiness-status">Held</span>
                <div className="readiness-info">
                  <span className="readiness-title">{c.target ? (c.target.kind === 'mailbox' ? c.target.owner : c.target.site) : 'A row that could not be read'}</span>
                  <span className="readiness-desc">Since {when(c.heldAt)}.</span>
                  {c.target && <span><button disabled={busy} onClick={() => { if (c.target) onRebuild(c.target); void load(); }}>Clear and rebuild</button></span>}
                </div>
              </li>
            ))}
          </ul>
        </>
      )}
    </>
  );
}

/** The administrator's side: sites, mailboxes, clears and the switches. Renders its own section, and nothing while the feature is off. */
export function IndexAdmin({ userId }: { userId: string }) {
  const [view, setView] = useState<AdminView | null>(null);
  const [hidden, setHidden] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [message, setMessage] = useState<string | null>(null);
  const [busy, setBusy] = useState(false);
  const [picking, setPicking] = useState<{ siteId: string; screenId: string } | null>(null);
  const [lifetime, setLifetime] = useState<Lifetime>('90d');
  const [acknowledged, setAcknowledged] = useState(false);

  const load = useCallback(async () => {
    try {
      const { status, data } = await call<AdminView>('/api/manage/index/admin', userId);
      if (status === 404) { setHidden(true); return; }
      if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
      setView(data);
      setError(null);
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    }
  }, [userId]);

  useEffect(() => { void load(); }, [load]);
  usePollWhileClearing(view?.clears, load);

  const run = async (fn: () => Promise<void>) => {
    setBusy(true);
    setMessage(null);
    try {
      await fn();
    } catch (err: unknown) {
      setError(err instanceof Error ? err.message : String(err));
    } finally {
      setBusy(false);
      void load();
    }
  };

  const pick = (siteId: string, kind: 'site_added' | 'renewal') => run(async () => {
    const { status, data } = await call<{ screenId: string; menu: Menu }>('/api/manage/index/admin/site-screen', userId, { siteId, kind });
    if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
    setPicking({ siteId, screenId: data.screenId });
    setLifetime(data.menu.defaultLifetime);
    setAcknowledged(false);
  });

  const addSite = () => run(async () => {
    if (!picking) return;
    const { status, data } = await call<{ outcome: string; code?: string }>('/api/manage/index/admin/sites', userId, { screenId: picking.screenId, lifetime, acknowledged });
    if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
    setPicking(null);
    setMessage(data.outcome === 'accepted' ? 'The site is in the index.' : data.outcome === 'held' ? 'A clear covering this site is still waiting for the index, so nothing was sent.' : data.code === 'not_allowed' ? 'The site is no longer on the allow-list, so nothing was sent.' : `Not added (${data.code ?? data.outcome}). Pick the site again to see the screen again.`);
  });

  const clear = (target: Target, kind: ClearKind) => run(async () => {
    const { status, data } = await call<ClearView>('/api/manage/index/admin/clear', userId, { target, kind });
    if (status !== 202) throw new Error(data.error ?? `HTTP ${status}`);
    setMessage(data.state === 'not_cleared_yet' ? 'Not cleared yet: the index has not recorded it. The target is not searched or synced while it waits, and it is tried again every minute.' : 'The index has recorded the clear.');
  });

  const suspend = (suspended: boolean) => run(async () => {
    const { status, data } = await call<{ ok: boolean }>('/api/manage/index/admin/suspend', userId, { suspended });
    if (status !== 200) throw new Error(data.error ?? `HTTP ${status}`);
  });

  const endAll = () => run(async () => {
    if (!window.confirm('End every grant and every site? Nothing returns until people opt in again and sites are picked again.')) return;
    const { status, data } = await call<ClearView>('/api/manage/index/admin/end-all', userId, { confirm: true });
    if (status !== 202) throw new Error(data.error ?? `HTTP ${status}`);
  });

  if (hidden) return null;
  if (error && !view) return <CollapsibleSection storageKey="search-index" title="Search Index"><div className="error-msg">{error}</div></CollapsibleSection>;
  if (!view) return null;

  return (
    <CollapsibleSection storageKey="search-index" title="Search Index">
      {message && <p className="section-hint" role="status">{message}</p>}
      {error && <div className="error-msg">{error}</div>}
      {!view.indexAvailable && <p className="error-msg">The index could not be asked just now. Age, coverage and errors are unknown.</p>}

      <h3>Switches</h3>
      <p className="section-hint">
        Suspend stops the sync copy reading anything and keeps every grant. End all clears and stops the whole firm.
        {view.suspended.suspended ? ` Suspended by ${view.suspended.by ?? 'unknown'} at ${when(view.suspended.at)}.` : ''}
      </p>
      <button disabled={busy} onClick={() => { void suspend(!view.suspended.suspended); }}>{view.suspended.suspended ? 'Resume syncing' : 'Suspend syncing'}</button>{' '}
      <button disabled={busy} onClick={() => { void endAll(); }}>End all</button>{' '}
      <ClearButtons busy={busy} onClear={(k) => { void clear({ kind: 'firm' }, k); }} />

      <h3>Sites</h3>
      <ul className="readiness-list">
        {view.sites.map((s) => (
          <li key={s.siteId} className={`readiness-check${s.lastError || s.expired ? ' readiness-check--open' : ''}`}>
            <span className="readiness-status">{s.expired ? 'Ended' : s.lastError ? 'Error' : 'Syncing'}</span>
            <div className="readiness-info">
              <span className="readiness-title">{s.name}</span>
              <span className="readiness-desc">
                {label(s.lifetime)}{s.expiresAt ? `, until ${when(s.expiresAt)}` : ''}. Last synced {when(s.lastSuccess)}{s.indexLoading ? ', index loading' : ''}.
                {' '}Coverage {s.coverage ?? 'not measured yet'}{typeof s.coverage === 'number' ? '%' : ''}{s.firstPass === 'running' ? ', first pass still running' : ''}.
                {s.lastError ? ` Last error: ${s.lastError}.` : ''}
              </span>
              <span>
                <button disabled={busy} onClick={() => { void pick(s.siteId, 'renewal'); }}>Renew</button>{' '}
                <ClearButtons busy={busy} onClear={(k) => { void clear({ kind: 'site', site: s.siteId }, k); }} />
              </span>
            </div>
          </li>
        ))}
      </ul>
      {view.pickable.length > 0 && (
        <p>
          Add a site from the allow-list:{' '}
          {view.pickable.map((s) => (
            <button key={s.id} disabled={busy} onClick={() => { void pick(s.id, 'site_added'); }}>{s.name}</button>
          ))}
        </p>
      )}
      {picking && (
        <div className="settings-restore">
          <p className="section-hint">{view.siteNotice}</p>
          <label><input type="checkbox" checked={acknowledged} onChange={(e) => setAcknowledged(e.target.checked)} /> I understand that everything in the site will be indexed.</label>
          <br />
          <label>How long: <LifetimePicker menu={view.menu} value={lifetime} onChange={setLifetime} /></label>{' '}
          <button disabled={busy || !acknowledged} onClick={() => { void addSite(); }}>Add to the index</button>{' '}
          <button disabled={busy} onClick={() => setPicking(null)}>Cancel</button>
        </div>
      )}

      <h3>Mailboxes</h3>
      <p className="section-hint">Age and last error only. How much mail someone has is theirs to see.</p>
      <ul className="readiness-list">
        {view.mailboxes.map((mb) => (
          <li key={mb.owner} className={`readiness-check${mb.lastError ? ' readiness-check--open' : ''}`}>
            <span className="readiness-status">{mb.lastError ? 'Error' : 'Syncing'}</span>
            <div className="readiness-info">
              <span className="readiness-title">{mb.email ?? mb.owner}</span>
              <span className="readiness-desc">Last synced {when(mb.lastSuccess)}.{mb.lastError ? ` Last error: ${mb.lastError}.` : ''}{mb.expiresAt ? ` Until ${when(mb.expiresAt)}.` : ''}</span>
              <ClearButtons busy={busy} onClear={(k) => { void clear({ kind: 'mailbox', owner: mb.owner }, k); }} />
            </div>
          </li>
        ))}
      </ul>

      {view.signals.length > 0 && (
        <>
          <h3>Index health</h3>
          <ul className="readiness-list">
            {view.signals.map((s) => (
              <li key={s.signal} className={`readiness-check${s.state === 'alert' ? ' readiness-check--open' : ''}`}>
                <span className="readiness-status">{s.state === 'alert' ? 'Alert' : 'OK'}</span>
                <div className="readiness-info"><span className="readiness-title">{s.signal}</span><span className="readiness-desc">Last recorded {when(s.at)}</span></div>
              </li>
            ))}
          </ul>
        </>
      )}

      {view.clears.length > 0 && (
        <>
          <h3>Clears</h3>
          <ul className="readiness-list">{view.clears.map((c) => <ClearRow key={c.requestId} c={c} />)}</ul>
        </>
      )}

      <IndexSystems userId={userId} busy={busy} onRebuild={(t) => { void clear(t, 'rebuild'); }} />
    </CollapsibleSection>
  );
}
