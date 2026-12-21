import { randomBytes } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { decryptWithDek, encryptWithDek, envelopeAad } from '../credentialCrypto.js';
import { GrantRefused, grantTenant, isGrantLifetime, requireGrantsEnabled, type GrantLifetime } from '../indexGrants/config.js';
import { isHeld } from './requests.js';
import { indexConsoleCalls, type OptInKind, type OptInTarget, type Requester, type Viewer } from './indexCalls.js';

/**
 * Opt-in screens (docs/index-console.md, "Opting in").
 *
 * An opt-in is tied to what the person saw. When the console shows the opt-in
 * screen it asks the index for the newest control record number it has
 * applied, and keeps it on the screen with a request id of its own. The opt-in
 * the person agrees to there carries that number and that id, and nothing
 * else: the number is never read again after they agree, and never taken from
 * anywhere else, because a number read later could get past a stop they never
 * saw.
 *
 * What agreeing does, in order:
 *
 *  1. A screen already refused for good answers refused again and sends
 *     nothing. The person is shown a new screen, which reads the number again.
 *  2. While a clear covering the target is waiting for the index, nothing is
 *     sent: the opt-in is held, and the screen stays as it was.
 *  3. The opt-in goes to the index with the screen's id and number. A
 *     `try_again` answer leaves the screen as it was, so agreeing again sends
 *     the same request. A refusal for good, a stop added since the number was
 *     read above all, marks the screen refused. Nothing is ever sent again by
 *     itself.
 *  4. Accepted by the index: the caller records the grant or the site with
 *     the number the index gave the opt-in, and only then is the screen marked
 *     accepted, so a screen never says accepted without the grant or site
 *     behind it. When the grant or site can't be recorded, the screen is
 *     refused for good with `not_recorded` and the person is shown a new
 *     screen: a mailbox consent's code is spent by then, so the only way to
 *     a working grant is a new consent, and a new screen reads the number
 *     again. The opt-in the index accepted has no grant here, so nothing is
 *     read through it.
 *
 * A screen lasts 30 minutes, long enough to consent and come back.
 */

const TABLE = 'IndexOptInScreens';
const VERIFIER_COLUMN = 'codeVerifier';

/** How long a screen can be agreed to after it was shown. */
export const SCREEN_LIFETIME_MS = 30 * 60 * 1000;

export type ScreenState = 'shown' | 'refused' | 'accepted';

export interface OptInScreen {
  screenId: string;
  kind: OptInKind;
  target: OptInTarget;
  /** The person or administrator the screen was shown to. Only they can agree to it. */
  viewerId: string;
  state: ScreenState;
  createdAt: string;
  lifetime: GrantLifetime | null;
  /** The number the index gave the opt-in, once accepted. */
  record: number | null;
  /** The code of the refusal, once refused. */
  refusal: string | null;
}

export type AgreeOutcome =
  | { outcome: 'accepted'; record: number }
  | { outcome: 'held' }
  | { outcome: 'refused'; code: string }
  | { outcome: 'try_again'; code: string };

interface ScreenEntity {
  partitionKey: string;
  rowKey: string;
  [k: string]: unknown;
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

let tableReady = false;

async function table() {
  const client = getTableClient(TABLE);
  if (!tableReady) {
    try {
      await client.createTable();
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    tableReady = true;
  }
  return client;
}

/** Test hook: forget that the table was created. */
export function resetOptInScreensForTests(): void {
  tableReady = false;
}

function parseTarget(v: unknown): OptInTarget | null {
  if (typeof v !== 'string') return null;
  try {
    const t = JSON.parse(v) as OptInTarget;
    if (t.kind === 'mailbox' && typeof t.owner === 'string') return { kind: 'mailbox', owner: t.owner };
    if (t.kind === 'site' && typeof t.site === 'string') return { kind: 'site', site: t.site };
  } catch {
    // fall through
  }
  return null;
}

function viewOf(e: ScreenEntity): OptInScreen | null {
  const target = parseTarget(e.target);
  if (!target || typeof e.viewerId !== 'string' || (e.kind !== 'opt_in' && e.kind !== 'renewal' && e.kind !== 'site_added')) return null;
  const state: ScreenState = e.state === 'refused' ? 'refused' : e.state === 'accepted' ? 'accepted' : 'shown';
  const record = Number(e.record);
  return {
    screenId: e.rowKey,
    kind: e.kind,
    target,
    viewerId: e.viewerId,
    state,
    createdAt: String(e.createdAt ?? ''),
    lifetime: isGrantLifetime(e.lifetime) ? e.lifetime : null,
    record: Number.isSafeInteger(record) && record > 0 ? record : null,
    refusal: typeof e.refusal === 'string' && e.refusal ? e.refusal : null,
  };
}

async function readEntity(tenantId: string, screenId: string): Promise<ScreenEntity | null> {
  if (!/^[A-Za-z0-9_-]{16,64}$/.test(screenId)) return null;
  try {
    return (await (await table()).getEntity<ScreenEntity>(tenantId, screenId)) as ScreenEntity;
  } catch (err) {
    if (statusOf(err) === 404) return null;
    throw err;
  }
}

/**
 * Show an opt-in screen: read the newest record number from the index as the
 * viewer, and keep it with a new request id. Throws GrantRefused(`try-again`)
 * when the index can't answer, so no screen exists that carries a number from
 * anywhere else.
 */
export async function showOptInScreen(input: {
  tenantId?: string;
  viewer: Viewer;
  viewerId: string;
  kind: OptInKind;
  target: OptInTarget;
  requestedBy: Requester;
  now?: number;
}): Promise<OptInScreen> {
  requireGrantsEnabled();
  const tenantId = grantTenant(input.tenantId);
  if (input.kind === 'site_added' && input.target.kind !== 'site') throw new Error('site_added is only for a site');
  if (input.kind === 'opt_in' && input.target.kind !== 'mailbox') throw new Error('opt_in is only for a mailbox');
  const now = input.now ?? Date.now();
  const status = await indexConsoleCalls().status(input.viewer);
  if (!status.ok) throw new GrantRefused('try-again', `the index could not say what it has recorded (${status.code})`);

  const screenId = randomBytes(24).toString('base64url');
  const entity = {
    partitionKey: tenantId,
    rowKey: screenId,
    kind: input.kind,
    target: JSON.stringify(input.target),
    viewerId: input.viewerId,
    requestedBy: JSON.stringify(input.requestedBy),
    seenRecord: String(status.value.newestRecord),
    requestId: `oin_${randomBytes(18).toString('base64url')}`,
    state: 'shown',
    createdAt: new Date(now).toISOString(),
  };
  await (await table()).createEntity(entity);
  return viewOf(entity) as OptInScreen;
}

/** A screen, for the viewer it was shown to. Null when there is none, it is someone else's, or it can't be read. */
export async function getOptInScreen(tenantIdIn: string | undefined, screenId: string, viewerId: string): Promise<OptInScreen | null> {
  requireGrantsEnabled();
  const e = await readEntity(grantTenant(tenantIdIn), screenId);
  const view = e ? viewOf(e) : null;
  return view && view.viewerId === viewerId ? view : null;
}

/**
 * Keep the length the person picked and the PKCE verifier for the consent they
 * are about to give, on their screen. The verifier is sealed under the data
 * key and bound to the screen.
 */
export async function prepareConsent(tenantIdIn: string | undefined, screenId: string, viewerId: string, lifetime: GrantLifetime, codeVerifier: string): Promise<void> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  const screen = await getOptInScreen(tenantId, screenId, viewerId);
  if (!screen || screen.state !== 'shown') throw new GrantRefused('not-found', 'no open opt-in screen');
  const sealed = encryptWithDek(codeVerifier, envelopeAad(TABLE, tenantId, screenId, VERIFIER_COLUMN));
  await (await table()).updateEntity({ partitionKey: tenantId, rowKey: screenId, lifetime, verifierCiphertext: sealed.ciphertext, verifierIv: sealed.iv, verifierAuthTag: sealed.authTag }, 'Merge');
}

/** The PKCE verifier kept on a screen, for the viewer it was shown to, or null. */
export async function consentVerifier(tenantIdIn: string | undefined, screenId: string, viewerId: string): Promise<string | null> {
  requireGrantsEnabled();
  const tenantId = grantTenant(tenantIdIn);
  const e = await readEntity(tenantId, screenId);
  if (!e || e.viewerId !== viewerId || typeof e.verifierCiphertext !== 'string') return null;
  try {
    return decryptWithDek({ ciphertext: e.verifierCiphertext, iv: String(e.verifierIv), authTag: String(e.verifierAuthTag) }, envelopeAad(TABLE, tenantId, screenId, VERIFIER_COLUMN));
  } catch {
    return null;
  }
}

/**
 * Agree to a screen. `allowed`, when given, is asked whether the target may
 * still be opted in, before anything is sent. `record` is called only when
 * the index accepts, with the number it gave the opt-in; it records the grant
 * or the site. See the module comment for the order of the checks.
 */
export async function agreeToOptIn(input: {
  tenantId?: string;
  screenId: string;
  viewerId: string;
  lifetime: GrantLifetime;
  record: (record: number) => Promise<void>;
  /** Checked before anything is sent: false refuses the screen for good with `not_allowed`. */
  allowed?: (target: OptInTarget) => Promise<boolean>;
  now?: number;
}): Promise<AgreeOutcome> {
  requireGrantsEnabled();
  const tenantId = grantTenant(input.tenantId);
  const now = input.now ?? Date.now();
  const e = await readEntity(tenantId, input.screenId);
  const screen = e ? viewOf(e) : null;
  if (!e || !screen || screen.viewerId !== input.viewerId) return { outcome: 'refused', code: 'no_screen' };
  if (screen.state === 'refused') return { outcome: 'refused', code: screen.refusal ?? 'refused' };
  if (screen.state === 'accepted' && screen.record !== null) return { outcome: 'accepted', record: screen.record };
  if (input.allowed && !(await input.allowed(screen.target))) {
    await mark(tenantId, input.screenId, { state: 'refused', refusal: 'not_allowed' });
    return { outcome: 'refused', code: 'not_allowed' };
  }
  if (now - Date.parse(screen.createdAt) > SCREEN_LIFETIME_MS) {
    await mark(tenantId, input.screenId, { state: 'refused', refusal: 'screen_expired' });
    return { outcome: 'refused', code: 'screen_expired' };
  }

  // A clear covering the target is still waiting: send nothing, so it can't land after this and undo it.
  if (await isHeld(tenantId, screen.target)) return { outcome: 'held' };

  const requestedBy = JSON.parse(String(e.requestedBy)) as Requester;
  const outcome = await indexConsoleCalls().optIn({
    requestId: String(e.requestId),
    kind: screen.kind,
    target: screen.target,
    seenRecord: Number(e.seenRecord),
    requestedBy,
  });
  if (!outcome.ok) {
    if (outcome.kind === 'refused') {
      await mark(tenantId, input.screenId, { state: 'refused', refusal: outcome.code });
      return { outcome: 'refused', code: outcome.code };
    }
    return { outcome: 'try_again', code: outcome.code };
  }
  try {
    await input.record(outcome.value.record);
  } catch (err) {
    console.error('[indexConsole] opt-in accepted by the index, not recorded here:', err instanceof Error ? err.message : String(err));
    // If this mark fails too the screen stays `shown`: agreeing again resends the same request, and for a mailbox the spent code is refused.
    await mark(tenantId, input.screenId, { state: 'refused', refusal: 'not_recorded', record: String(outcome.value.record) }).catch(() => undefined);
    return { outcome: 'refused', code: 'not_recorded' };
  }
  await mark(tenantId, input.screenId, { state: 'accepted', record: String(outcome.value.record), lifetime: input.lifetime });
  return { outcome: 'accepted', record: outcome.value.record };
}

async function mark(tenantId: string, screenId: string, fields: Record<string, unknown>): Promise<void> {
  await (await table()).updateEntity({ partitionKey: tenantId, rowKey: screenId, ...fields }, 'Merge');
}
