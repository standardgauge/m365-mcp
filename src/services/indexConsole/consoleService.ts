import { createHash, randomBytes } from 'crypto';
import { logAccess } from '../auditLog.js';
import { getAllowedSites } from '../serviceSettings.js';
import type { UserSession } from '../tokenCache.js';
import {
  DEFAULT_GRANT_LIFETIME,
  GRANT_LIFETIMES,
  GrantRefused,
  isGrantLifetime,
  requireGrantsEnabled,
  type GrantLifetime,
} from '../indexGrants/config.js';
import { grantConsentUrl, redeemGrantConsent } from '../indexGrants/grantRegistration.js';
import { createGrant, describeGrant, grantExpiresAtMs, listGrantOwners, renewGrant } from '../indexGrants/grantStore.js';
import { readSuspend, writeSuspend } from '../indexGrants/stopRecord.js';
import { grantOperationsToday } from '../indexGrants/usageCount.js';
import { listChosenSites, putChosenSite, siteExpired } from './chosenSites.js';
import { covers, indexConsoleCalls, type ClearKind, type IndexTarget, type PartitionStatus, type SignalStatus } from './indexCalls.js';
import { agreeToOptIn, consentVerifier, getOptInScreen, prepareConsent, showOptInScreen, type AgreeOutcome, type OptInScreen } from './optIn.js';
import { grantReminderAtMs, createIndexExpiryReminder } from './reminders.js';
import { clearView, clearViews, isHeld, requestClear, type ClearView } from './requests.js';
import { indexChangesEnabled } from '../indexChanges/config.js';
import { releaseRebuildCap } from '../indexChanges/rebuildCap.js';

/**
 * What the console's routes call (functions/index/indexConsole.ts and
 * functions/admin/manageIndex.ts). Every function here starts with
 * requireGrantsEnabled, so with the feature off nothing runs.
 *
 * A person sees and changes only their own mailbox. An administrator picks
 * sites, clears any person, any site or the whole firm, and holds the suspend
 * and end-all switches. Neither is reachable by an agent: the routes take only
 * a console session, which an agent key never is.
 */

/** What the console says about a site before an administrator picks it. */
export const SITE_NOTICE =
  'Everything in the site will be indexed, including folders most people there cannot open. ' +
  'Those files are never shown to anyone who cannot open them, but they are read and stored as search entries. ' +
  'Deny a folder, or leave the site out, if that is not acceptable.';

/** What the console says about a grant at opt-in. */
export const GRANT_NOTICE =
  'The copy of this server that fills the index will read your mail, read-only, for as long as you pick. ' +
  'It keeps going while the consent you give next keeps working, whether or not you sign in again. ' +
  'It ends when you opt out, sign out everywhere, leave, or the length you picked runs out.';

const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

export interface Menu {
  lifetimes: readonly GrantLifetime[];
  defaultLifetime: GrantLifetime;
}

const MENU: Menu = { lifetimes: GRANT_LIFETIMES, defaultLifetime: DEFAULT_GRANT_LIFETIME };

export interface PersonView {
  menu: Menu;
  notice: string;
  grant: null | {
    lifetime: GrantLifetime;
    expiresAt: string | null;
    reminderAt: string | null;
    lastSyncAt: string | null;
  };
  /** False when the index couldn't answer; then `mailbox` is null and age, coverage and errors are unknown. */
  indexAvailable: boolean;
  mailbox: PartitionStatus | null;
  clears: ClearView[];
  /** Operations the sync copy ran through the person's grant today (C9). */
  readsToday: number | null;
  suspended: boolean;
}

function lower(id: string): string {
  return id.toLowerCase();
}

function iso(ms: number | null): string | null {
  return ms === null ? null : new Date(ms).toISOString();
}

function samePartition(a: PartitionStatus['partition'], b: IndexTarget): boolean {
  return covers(b, a) && covers(a, b);
}

// ── A person ──

export async function personView(session: UserSession): Promise<PersonView> {
  requireGrantsEnabled();
  const tenantId = session.tenantId;
  const owner = lower(session.userId);
  const [grant, status, clears, suspend] = await Promise.all([
    describeGrant(tenantId, session.userId),
    indexConsoleCalls().status({ kind: 'person', person: owner }),
    clearViews(tenantId, { kind: 'mailbox', owner }),
    readSuspend(tenantId),
  ]);
  let readsToday: number | null = null;
  try {
    readsToday = await grantOperationsToday(tenantId, session.userId);
  } catch {
    readsToday = null;
  }
  return {
    menu: MENU,
    notice: GRANT_NOTICE,
    grant: grant && {
      lifetime: grant.lifetime,
      expiresAt: grant.expiresAt,
      reminderAt: iso(grantReminderAtMs(grant.lifetime, grantExpiresAtMs(grant))),
      lastSyncAt: grant.lastSyncAt,
    },
    indexAvailable: status.ok,
    mailbox: status.ok ? status.value.partitions.find((p) => samePartition(p.partition, { kind: 'mailbox', owner })) ?? null : null,
    clears,
    readsToday,
    suspended: suspend.suspended,
  };
}

/** Show the opt-in or renewal screen. Reads the newest record number from the index now. */
export async function personShowScreen(session: UserSession, kind: 'opt_in' | 'renewal'): Promise<{ screenId: string; menu: Menu; notice: string }> {
  requireGrantsEnabled();
  const owner = lower(session.userId);
  const screen = await showOptInScreen({
    tenantId: session.tenantId,
    viewer: { kind: 'person', person: owner },
    viewerId: session.userId,
    kind,
    target: { kind: 'mailbox', owner },
    requestedBy: { kind: 'person', id: owner },
  });
  return { screenId: screen.screenId, menu: MENU, notice: GRANT_NOTICE };
}

/**
 * The person picked a length on the screen: keep it, and send them to consent
 * to the grant registration. Refused while a clear of their mailbox is
 * waiting, so they don't consent to something that can't be sent.
 */
export async function personStartConsent(session: UserSession, screenId: string, lifetime: unknown): Promise<{ held: true } | { consentUrl: string }> {
  requireGrantsEnabled();
  if (!isGrantLifetime(lifetime)) throw new GrantRefused('misconfigured', 'pick a length from the menu');
  const screen = await getOptInScreen(session.tenantId, screenId, session.userId);
  if (!screen || screen.state !== 'shown') throw new GrantRefused('not-found', 'no open opt-in screen; show it again');
  if (await isHeld(session.tenantId, screen.target)) return { held: true };
  const verifier = randomBytes(32).toString('base64url');
  await prepareConsent(session.tenantId, screenId, session.userId, lifetime, verifier);
  const consentUrl = grantConsentUrl({
    state: screenId,
    codeChallenge: createHash('sha256').update(verifier).digest('base64url'),
    loginHint: session.email || undefined,
  });
  return { consentUrl };
}

export type PersonAgreeResult = AgreeOutcome & { reminder?: 'set' | 'none' | 'failed' };

/**
 * The person came back from consenting. Redeem the consent as them, send the
 * opt-in the screen carries, and record the grant with the number the index
 * gave it. A refusal for good is final for this screen: the console shows the
 * screen again.
 */
export async function personAgree(session: UserSession, screenId: string, code: string): Promise<PersonAgreeResult> {
  requireGrantsEnabled();
  const screen = await getOptInScreen(session.tenantId, screenId, session.userId);
  if (!screen) return { outcome: 'refused', code: 'no_screen' };
  if (screen.state !== 'shown') return agreeToOptIn({ tenantId: session.tenantId, screenId, viewerId: session.userId, lifetime: screen.lifetime ?? DEFAULT_GRANT_LIFETIME, record: async () => undefined });
  const lifetime = screen.lifetime;
  const verifier = await consentVerifier(session.tenantId, screenId, session.userId);
  if (!lifetime || !verifier) return { outcome: 'refused', code: 'no_consent_started' };
  const consent = await redeemGrantConsent({ code, codeVerifier: verifier, expect: { tenantId: session.tenantId, userId: session.userId } });

  let recorded: { expiresAt: string | null } | null = null;
  const result = await agreeToOptIn({
    tenantId: session.tenantId,
    screenId,
    viewerId: session.userId,
    lifetime,
    record: async (record) => {
      const owner = { userId: session.userId, email: session.email };
      const view = screen.kind === 'renewal'
        ? await renewGrant({ tenantId: session.tenantId, by: { userId: session.userId }, ownerId: session.userId, consent, lifetime, optInNumber: record })
        : await createGrant({ tenantId: session.tenantId, owner, consent, lifetime, optInNumber: record });
      recorded = { expiresAt: view.expiresAt };
    },
  });
  if (result.outcome !== 'accepted' || !recorded) return result;
  return { ...result, reminder: await reminder(session, { what: 'mailbox', name: session.email, lifetime, expiresAt: (recorded as { expiresAt: string | null }).expiresAt }) };
}

async function reminder(session: UserSession, input: Parameters<typeof createIndexExpiryReminder>[1]): Promise<'set' | 'none' | 'failed'> {
  try {
    return (await createIndexExpiryReminder(session, input)) ? 'set' : 'none';
  } catch (err) {
    console.warn('[indexConsole] expiry reminder not created:', err instanceof Error ? err.message : String(err));
    return 'failed';
  }
}

/** Clear the person's own mailbox: `stop` opts out, `rebuild` empties it and syncs it again. */
export async function personClear(session: UserSession, kind: ClearKind): Promise<ClearView> {
  requireGrantsEnabled();
  const owner = lower(session.userId);
  return requestClear({ tenantId: session.tenantId, kind, target: { kind: 'mailbox', owner }, requestedBy: { kind: 'person', id: owner } });
}

/** One of the person's own clears, or null. */
export async function personClearView(session: UserSession, requestId: string): Promise<ClearView | null> {
  requireGrantsEnabled();
  const view = await clearView(session.tenantId, requestId);
  const owner = lower(session.userId);
  return view && view.target.kind === 'mailbox' && view.target.owner === owner ? view : null;
}

// ── An administrator ──

export interface AdminView {
  menu: Menu;
  siteNotice: string;
  indexAvailable: boolean;
  /** For each mailbox, age and last error only, never coverage (how much mail someone has). */
  mailboxes: Array<{ owner: string; email: string | null; lastSuccess: string | null; lastError: string | null; expiresAt: string | null }>;
  sites: Array<{
    siteId: string;
    name: string;
    lifetime: GrantLifetime;
    expiresAt: string | null;
    expired: boolean;
    reminderAt: string | null;
    lastSuccess: string | null;
    lastError: string | null;
    coverage: number | null;
    firstPass: 'running' | 'finished' | null;
    /** The index hasn't read this site's index into memory yet, so a question over sites is answered by keyword. */
    indexLoading: boolean;
  }>;
  /** Sites on the allow-list not yet chosen. */
  pickable: Array<{ id: string; name: string }>;
  signals: SignalStatus[];
  clears: ClearView[];
  suspended: { suspended: boolean; by: string | null; at: string | null };
}

export async function adminView(session: UserSession): Promise<AdminView> {
  requireGrantsEnabled();
  const tenantId = session.tenantId;
  const [status, chosen, allowed, clears, suspended, owners] = await Promise.all([
    indexConsoleCalls().status({ kind: 'administrator', id: lower(session.userId) }),
    listChosenSites(tenantId),
    getAllowedSites(tenantId),
    clearViews(tenantId, null),
    readSuspend(tenantId),
    listGrantOwners(tenantId),
  ]);
  const partitions = status.ok ? status.value.partitions : [];
  const now = Date.now();
  const mailboxes: AdminView['mailboxes'] = [];
  for (const owner of owners) {
    const grant = await describeGrant(tenantId, owner);
    const p = partitions.find((x) => samePartition(x.partition, { kind: 'mailbox', owner: lower(owner) }));
    mailboxes.push({ owner: lower(owner), email: grant?.ownerEmail ?? null, lastSuccess: p?.lastSuccess ?? null, lastError: p?.lastError ?? null, expiresAt: grant?.expiresAt ?? null });
  }
  const chosenIds = new Set(chosen.map((s) => s.siteId));
  return {
    menu: MENU,
    siteNotice: SITE_NOTICE,
    indexAvailable: status.ok,
    mailboxes,
    sites: chosen.map((s) => {
      const p = partitions.find((x) => samePartition(x.partition, { kind: 'site', site: s.siteId }));
      return {
        siteId: s.siteId,
        name: s.name,
        lifetime: s.lifetime,
        expiresAt: s.expiresAt,
        expired: siteExpired(s, now),
        reminderAt: iso(grantReminderAtMs(s.lifetime, s.expiresAt === null ? null : Date.parse(s.expiresAt))),
        lastSuccess: p?.lastSuccess ?? null,
        lastError: p?.lastError ?? null,
        coverage: p?.coverage ?? null,
        firstPass: p?.firstPass ?? null,
        indexLoading: p?.indexLoading === true,
      };
    }),
    pickable: allowed.filter((s) => !chosenIds.has(s.id)),
    signals: status.ok ? status.value.signals ?? [] : [],
    clears,
    suspended,
  };
}

/** Show the screen for adding or renewing a site. The site must be on the allow-list. */
export async function adminShowSiteScreen(session: UserSession, siteId: unknown, kind: 'site_added' | 'renewal'): Promise<{ screenId: string; menu: Menu; notice: string }> {
  requireGrantsEnabled();
  if (typeof siteId !== 'string' || !siteId) throw new GrantRefused('not-found', 'name a site');
  const allowed = await getAllowedSites(session.tenantId);
  if (!allowed.some((s) => s.id === siteId)) throw new GrantRefused('not-found', 'only a site on the allow-list can be picked');
  const admin = lower(session.userId);
  const screen = await showOptInScreen({
    tenantId: session.tenantId,
    viewer: { kind: 'administrator', id: admin },
    viewerId: session.userId,
    kind,
    target: { kind: 'site', site: siteId },
    requestedBy: { kind: 'administrator', id: admin },
  });
  return { screenId: screen.screenId, menu: MENU, notice: SITE_NOTICE };
}

/** Agree to a site screen. The administrator must have acknowledged that everything in the site is indexed. */
export async function adminAgreeSite(session: UserSession, screenId: string, lifetime: unknown, acknowledged: unknown): Promise<PersonAgreeResult> {
  requireGrantsEnabled();
  if (acknowledged !== true) return { outcome: 'refused', code: 'notice_not_acknowledged' };
  if (!isGrantLifetime(lifetime)) return { outcome: 'refused', code: 'no_length' };
  const screen: OptInScreen | null = await getOptInScreen(session.tenantId, screenId, session.userId);
  if (!screen || screen.target.kind !== 'site') return { outcome: 'refused', code: 'no_screen' };
  const site = screen.target.site;
  // The allow-list is read again now, not trusted from when the screen was shown: a site taken off it since is refused.
  let name: string | null = null;
  let expiresAt: string | null = null;
  const result = await agreeToOptIn({
    tenantId: session.tenantId,
    screenId,
    viewerId: session.userId,
    lifetime,
    allowed: async () => {
      name = (await getAllowedSites(session.tenantId)).find((s) => s.id === site)?.name ?? null;
      return name !== null;
    },
    record: async (record) => {
      if (name === null) throw new GrantRefused('not-found', 'the site is no longer on the allow-list');
      expiresAt = (await putChosenSite(session.tenantId, { siteId: site, name: name as string, lifetime, optInNumber: record, addedBy: session.email || session.userId })).expiresAt;
    },
  });
  if (result.outcome !== 'accepted') return result;
  logAccess({ tenantId: session.tenantId, userId: session.userId, userEmail: session.email, operation: 'index.site_add', resource: `site:${site}`, result: 'allowed', reason: `lifetime ${lifetime}, opt-in ${result.record}`, source: 'http' });
  return { ...result, reminder: await reminder(session, { what: 'site', name: name ?? site, lifetime, expiresAt }) };
}

/** Parse the target an administrator names. */
export function parseAdminTarget(raw: unknown): IndexTarget | null {
  if (typeof raw !== 'object' || raw === null) return null;
  const t = raw as Record<string, unknown>;
  if (t.kind === 'firm') return { kind: 'firm' };
  if (t.kind === 'mailbox' && typeof t.owner === 'string' && OBJECT_ID.test(t.owner.toLowerCase())) return { kind: 'mailbox', owner: t.owner.toLowerCase() };
  if (t.kind === 'site' && typeof t.site === 'string' && t.site.length > 0 && t.site.length <= 512) return { kind: 'site', site: t.site };
  return null;
}

export async function adminClear(session: UserSession, target: IndexTarget, kind: ClearKind): Promise<ClearView> {
  requireGrantsEnabled();
  const view = await requestClear({ tenantId: session.tenantId, kind, target, requestedBy: { kind: 'administrator', id: lower(session.userId) } });
  // An administrator's rebuild doesn't count against the webhook's rebuild cap, and it is the release:
  // what it covers starts its count again (docs/index-changes.md, "The rebuild cap").
  if (kind === 'rebuild' && indexChangesEnabled()) {
    await releaseRebuildCap(session.tenantId, target).catch((err: unknown) => {
      console.error('[indexConsole] the rebuild cap could not be released:', err instanceof Error ? err.message : String(err));
    });
  }
  return view;
}

export async function adminClearView(session: UserSession, requestId: string): Promise<ClearView | null> {
  requireGrantsEnabled();
  return clearView(session.tenantId, requestId);
}

/** Suspend or resume the sync copy. Suspending keeps every grant; the sync copy refuses to read until it is resumed. */
export async function adminSuspend(session: UserSession, suspended: boolean): Promise<void> {
  requireGrantsEnabled();
  await writeSuspend(session.tenantId, suspended, session.email || session.userId);
  logAccess({ tenantId: session.tenantId, userId: session.userId, userEmail: session.email, operation: suspended ? 'index.suspend' : 'index.resume', resource: 'tenant', result: 'allowed', source: 'http' });
}

/** End every grant and every site: a whole-firm clear and stop. Nothing returns until people opt in again and sites are picked again. */
export async function adminEndAll(session: UserSession): Promise<ClearView> {
  return adminClear(session, { kind: 'firm' }, 'stop');
}
