/**
 * Index grants: a person's opt-in that lets the sync copy read their mail for
 * an outside retrieval index while they aren't present (docs/index-grants.md).
 *
 * Off unless a deployment turns it on. With it off nothing in
 * services/indexGrants runs: no table, no token request, no Graph call, and
 * every entry point refuses with `disabled`.
 *
 * A grant is not a session and not a key. It holds a refresh token issued to a
 * separate app registration that carries delegated `Mail.Read` and nothing
 * else, kept in its own table under its own key. No bearer is ever handed to
 * anyone, and nothing a request can reach uses one: only the sync copy's own
 * loop opens a grant (grantUse.ts).
 */

import { resolveRunMode, RunModeError } from '../runMode.js';

export const INDEX_GRANTS_ENV = 'MCP_INDEX_GRANTS_ENABLED';
export const GRANT_KEY_ENV = 'MCP_INDEX_GRANT_KEY';
export const GRANT_CLIENT_ID_ENV = 'MCP_INDEX_GRANT_CLIENT_ID';
export const GRANT_CLIENT_SECRET_ENV = 'MCP_INDEX_GRANT_CLIENT_SECRET';
export const GRANT_REDIRECT_URI_ENV = 'MCP_INDEX_GRANT_REDIRECT_URI';
export const MAIL_WINDOW_DAYS_ENV = 'MCP_INDEX_MAIL_WINDOW_DAYS';
export const DAILY_OPERATIONS_ENV = 'MCP_INDEX_GRANT_DAILY_OPERATIONS';

/** The session store's keys. The sync copy must hold neither (docs/index-grants.md, "What the sync copy holds"). */
export const SESSION_KEY_ENV_VARS = ['MCP_SESSION_HMAC_KEY', 'MCP_DATA_ENCRYPTION_KEY'] as const;

/** Sync operations one grant may run in a UTC day unless the deployment sets its own cap. */
export const DEFAULT_DAILY_OPERATIONS = 10_000;

/** A grant with no successful sync for this long is stopped here, not only by the index. */
export const NO_SYNC_STOP_MS = 14 * 24 * 60 * 60 * 1000;

/** The lengths a person can pick at opt-in. `always` has no end date and still ends every other way. */
export const GRANT_LIFETIMES = ['14d', '30d', '90d', '180d', '365d', 'always'] as const;
export type GrantLifetime = (typeof GRANT_LIFETIMES)[number];
export const DEFAULT_GRANT_LIFETIME: GrantLifetime = '90d';

const DAY_MS = 24 * 60 * 60 * 1000;
const LIFETIME_DAYS: ReadonlyMap<GrantLifetime, number> = new Map([
  ['14d', 14],
  ['30d', 30],
  ['90d', 90],
  ['180d', 180],
  ['365d', 365],
]);

export function isGrantLifetime(value: unknown): value is GrantLifetime {
  return typeof value === 'string' && (GRANT_LIFETIMES as readonly string[]).includes(value);
}

/** When a grant anchored at `anchorMs` runs out, or null for `always`. */
export function grantExpiryMs(lifetime: GrantLifetime, anchorMs: number): number | null {
  const days = LIFETIME_DAYS.get(lifetime);
  return days === undefined ? null : anchorMs + days * DAY_MS;
}

/** True when MCP_INDEX_GRANTS_ENABLED is `true`. Read on every call, so turning it off takes effect at once. */
export function indexGrantsEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  // eslint-disable-next-line security/detect-object-injection -- INDEX_GRANTS_ENV is a constant
  return (env[INDEX_GRANTS_ENV] ?? '').trim().toLowerCase() === 'true';
}

/**
 * Refuse with `disabled` unless grants are on. Every exported grant function
 * that reaches storage or Entra calls this first, so with grants off none of
 * them creates a table, reads a row or sends a request
 * (indexGrants.test.ts, "with grants off").
 */
export function requireGrantsEnabled(env: NodeJS.ProcessEnv = process.env): void {
  if (!indexGrantsEnabled(env)) throw new GrantRefused('disabled', 'index grants are off on this instance');
}

/**
 * Why a grant was refused. Every refusal is whole: nothing is read.
 *
 *  - `disabled`: grants are off on this instance.
 *  - `not-sync-copy`: only the sync copy's own loop may use a grant.
 *  - `session-key-present`: this process holds a session store key, so it
 *    could decrypt people's sessions; the sync copy must not.
 *  - `misconfigured`: a grant setting is missing or unsafe.
 *  - `not-found`: no grant for this person.
 *  - `stopped`: this server's stop record covers the grant.
 *  - `opt-in-mismatch`: the index named a newer opt-in than the grant carries.
 *  - `renewed`: the grant carries a newer opt-in than the session or the
 *    index's work was cut for. The person renewed since; the grant is not
 *    ended, and the next work naming the new number reads through it.
 *  - `expired`: the lifetime the person picked has run out.
 *  - `no-recent-sync`: 14 days without a successful sync.
 *  - `refresh-refused`: Entra refused the refresh token (signed out
 *    everywhere in Entra, password reset, account disabled or deleted).
 *  - `scope-refused`: Entra issued more than `Mail.Read`.
 *  - `identity-mismatch`: consent was given by someone other than the person opting in.
 *  - `cap-reached`: the grant has used its operations for the day.
 *  - `audit-unavailable`: the audit row for the read couldn't be written.
 *  - `record-unavailable`: the stop record, the grant or its count couldn't be read.
 *  - `write-refused`: a write was attempted through the grant.
 *  - `service-refused`: something other than the owner's mail was asked for.
 *  - `folder-refused`: an excluded folder (Junk, Deleted Items, Drafts) was asked for.
 *  - `suspended`: an administrator has suspended the sync copy; grants are kept.
 *  - `held`: a clear covering the grant is waiting for the index; the grant is kept.
 *  - `try-again`: a passing failure (Entra or storage); try later.
 */
export type GrantRefusal =
  | 'disabled'
  | 'not-sync-copy'
  | 'session-key-present'
  | 'misconfigured'
  | 'not-found'
  | 'stopped'
  | 'opt-in-mismatch'
  | 'renewed'
  | 'expired'
  | 'no-recent-sync'
  | 'refresh-refused'
  | 'scope-refused'
  | 'identity-mismatch'
  | 'cap-reached'
  | 'audit-unavailable'
  | 'record-unavailable'
  | 'write-refused'
  | 'service-refused'
  | 'folder-refused'
  | 'suspended'
  | 'held'
  | 'released'
  | 'try-again';

export class GrantRefused extends Error {
  constructor(readonly reason: GrantRefusal, detail: string) {
    super(`Index grant refused (${reason}): ${detail}`);
    this.name = 'GrantRefused';
  }
}

/** Decode a 64-hex-char key, or null when the value isn't one. */
function hexKey(raw: string | undefined): Buffer | null {
  const hex = (raw ?? '').trim();
  return /^[0-9a-fA-F]{64}$/.test(hex) ? Buffer.from(hex, 'hex') : null;
}

/**
 * The grant store's key. It must be its own: equal to either session store key
 * would let a holder of one decrypt the other's rows.
 */
export function grantKey(env: NodeJS.ProcessEnv = process.env): Buffer {
  // eslint-disable-next-line security/detect-object-injection -- GRANT_KEY_ENV is a constant
  const key = hexKey(env[GRANT_KEY_ENV]);
  if (!key) throw new GrantRefused('misconfigured', `${GRANT_KEY_ENV} must be 32 random bytes as 64 hex characters`);
  for (const name of SESSION_KEY_ENV_VARS) {
    // eslint-disable-next-line security/detect-object-injection -- name iterates the SESSION_KEY_ENV_VARS constant
    const other = hexKey(env[name]);
    if (other && other.equals(key)) throw new GrantRefused('misconfigured', `${GRANT_KEY_ENV} must not be the same key as ${name}`);
  }
  return key;
}

/** The separate registration grants are issued to. */
export interface GrantRegistration {
  tenantId: string;
  clientId: string;
  clientSecret: string;
}

/**
 * The grant registration's settings. Refused when it is the registration
 * people sign in through: that one carries every delegated scope this server
 * uses, write and send included, and a grant must carry `Mail.Read` alone.
 */
export function grantRegistration(env: NodeJS.ProcessEnv = process.env): GrantRegistration {
  const tenantId = (env.AZURE_TENANT_ID ?? '').trim();
  // eslint-disable-next-line security/detect-object-injection -- constant name
  const clientId = (env[GRANT_CLIENT_ID_ENV] ?? '').trim();
  // eslint-disable-next-line security/detect-object-injection -- constant name
  const clientSecret = (env[GRANT_CLIENT_SECRET_ENV] ?? '').trim();
  if (!tenantId || !clientId || !clientSecret) {
    throw new GrantRefused('misconfigured', `AZURE_TENANT_ID, ${GRANT_CLIENT_ID_ENV} and ${GRANT_CLIENT_SECRET_ENV} are required`);
  }
  if (clientId.toLowerCase() === (env.AZURE_CLIENT_ID ?? '').trim().toLowerCase()) {
    throw new GrantRefused('misconfigured', `${GRANT_CLIENT_ID_ENV} must be a separate registration, not the one people sign in through`);
  }
  return { tenantId, clientId, clientSecret };
}

/**
 * How many days of mail the index may hold. The deployment chooses; there is
 * no default, because the right length depends on how fast its sync can keep
 * the window checked.
 */
export function mailWindowDays(env: NodeJS.ProcessEnv = process.env): number {
  // eslint-disable-next-line security/detect-object-injection -- constant name
  const raw = (env[MAIL_WINDOW_DAYS_ENV] ?? '').trim();
  const days = /^\d{1,4}$/.test(raw) ? Number(raw) : NaN;
  if (!Number.isInteger(days) || days < 1 || days > 3650) {
    throw new GrantRefused('misconfigured', `${MAIL_WINDOW_DAYS_ENV} must be a whole number of days from 1 to 3650`);
  }
  return days;
}

/** Sync operations one grant may run in a UTC day. */
export function dailyOperationCap(env: NodeJS.ProcessEnv = process.env): number {
  // eslint-disable-next-line security/detect-object-injection -- constant name
  const raw = (env[DAILY_OPERATIONS_ENV] ?? '').trim();
  if (!raw) return DEFAULT_DAILY_OPERATIONS;
  const n = /^\d{1,7}$/.test(raw) ? Number(raw) : NaN;
  if (!Number.isInteger(n) || n < 1) throw new GrantRefused('misconfigured', `${DAILY_OPERATIONS_ENV} must be a positive whole number`);
  return n;
}

/**
 * Refuse unless this process is the sync copy and holds neither session store
 * key. Every use of a grant passes through here first, so code in the
 * answering copy, which holds both keys and answers requests, can't open one.
 */
export function assertSyncCopy(env: NodeJS.ProcessEnv = process.env): void {
  let mode: string;
  try {
    mode = resolveRunMode(env);
  } catch (err) {
    if (err instanceof RunModeError) throw new GrantRefused('not-sync-copy', 'the run mode is not recognised');
    throw err;
  }
  if (mode !== 'sync') throw new GrantRefused('not-sync-copy', 'grants are used only by the sync copy');
  for (const name of SESSION_KEY_ENV_VARS) {
    // eslint-disable-next-line security/detect-object-injection -- name iterates the SESSION_KEY_ENV_VARS constant
    if ((env[name] ?? '').trim()) throw new GrantRefused('session-key-present', `the sync copy must not hold ${name}`);
  }
}

/** The tenant a grant row is kept under. */
export function grantTenant(tenantId?: string): string {
  const t = (tenantId || process.env.AZURE_TENANT_ID || '').trim();
  if (!t) throw new GrantRefused('misconfigured', 'no tenant id');
  return t;
}
