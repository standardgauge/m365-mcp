import { indexGrantsEnabled } from '../indexGrants/config.js';
import type { SystemCredential } from './systems.js';

/**
 * The webhook other systems call when they change something the index holds
 * (docs/index-changes.md). Off by default, and on only together with index
 * grants: with grants off there is nothing to check, rebuild or stop.
 */
export const INDEX_CHANGES_ENV = 'MCP_INDEX_CHANGES_ENABLED';
/** Accepted calls from one system in an hour above which the operator is alerted. */
export const VOLUME_ALERT_ENV = 'MCP_INDEX_CHANGES_ALERT_PER_HOUR';
/** Extra audiences an Entra token for this server may carry, comma separated. */
export const EXTRA_AUDIENCES_ENV = 'MCP_INDEX_CHANGES_AUDIENCES';
/**
 * Lets an administrator issue Entra credentials. Off until the operator has
 * confirmed no revision from before reservations is still running
 * (docs/index-changes.md, "Turning on Entra credentials"): such a revision
 * writes a credential with no reservation, which the reservation can't fence.
 */
export const ENTRA_ISSUE_ENV = 'MCP_INDEX_CHANGES_ENTRA_ISSUE';

export const DEFAULT_VOLUME_ALERT_PER_HOUR = 60;

/** The three things a system may ask. */
export const CHANGE_ACTIONS = ['check', 'rebuild', 'stop'] as const;
export type ChangeAction = (typeof CHANGE_ACTIONS)[number];

export function isChangeAction(v: unknown): v is ChangeAction {
  return typeof v === 'string' && (CHANGE_ACTIONS as readonly string[]).includes(v);
}

/** Most targets one call may name: mailboxes and sites for any action, items for `check`. */
export const MAX_TARGETS = 200;
/** Most mailboxes and sites one `rebuild` or `stop` may name: each is a clear of its own. */
export const MAX_CLEAR_TARGETS = 20;
/** Largest request body taken, in bytes. */
export const MAX_BODY_BYTES = 256 * 1024;

/** A signed request's timestamp may be this far from the server's clock, either way. */
export const SIGNATURE_WINDOW_MS = 5 * 60_000;
/** Longest a signing secret may be issued for, and what it gets when none is asked. */
export const MAX_SECRET_DAYS = 365;
export const DEFAULT_SECRET_DAYS = 90;

/** True when both MCP_INDEX_GRANTS_ENABLED and MCP_INDEX_CHANGES_ENABLED are `true`. Read on every call. */
export function indexChangesEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  // eslint-disable-next-line security/detect-object-injection -- INDEX_CHANGES_ENV is a constant
  return indexGrantsEnabled(env) && (env[INDEX_CHANGES_ENV] ?? '').trim().toLowerCase() === 'true';
}

/** True when MCP_INDEX_CHANGES_ENTRA_ISSUE is `true`. Read on every issue. */
export function entraIssueEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  // eslint-disable-next-line security/detect-object-injection -- ENTRA_ISSUE_ENV is a constant
  return (env[ENTRA_ISSUE_ENV] ?? '').trim().toLowerCase() === 'true';
}

export function volumeAlertPerHour(env: NodeJS.ProcessEnv = process.env): number {
  // eslint-disable-next-line security/detect-object-injection -- VOLUME_ALERT_ENV is a constant
  const raw = (env[VOLUME_ALERT_ENV] ?? '').trim();
  const n = Number(raw);
  return raw !== '' && Number.isSafeInteger(n) && n >= 1 ? n : DEFAULT_VOLUME_ALERT_PER_HOUR;
}

/**
 * The audiences an Entra token for this server may carry: its own client id,
 * that id as an `api://` URI, and any listed in MCP_INDEX_CHANGES_AUDIENCES.
 */
export function acceptedAudiences(env: NodeJS.ProcessEnv = process.env): string[] {
  const out: string[] = [];
  const own = (env.AZURE_CLIENT_ID ?? '').trim();
  if (own) out.push(own, `api://${own}`);
  // eslint-disable-next-line security/detect-object-injection -- EXTRA_AUDIENCES_ENV is a constant
  for (const a of (env[EXTRA_AUDIENCES_ENV] ?? '').split(',')) if (a.trim()) out.push(a.trim());
  return out;
}

/** Why a webhook call was refused. Each maps to one HTTP status in the route. */
export type ChangeRefusal =
  | 'unauthenticated'
  | 'secret_expired'
  | 'replayed'
  | 'action_not_allowed'
  | 'outside_limits'
  | 'invalid_request'
  | 'request_id_reused'
  | 'rebuild_cap'
  | 'not_found'
  | 'unavailable';

export class ChangeRefused extends Error {
  /**
   * The credential the request proved before it was refused, when it proved
   * one: the audit row names it (docs/index-changes.md, "Unusual volume").
   */
  readonly system: SystemCredential | null;

  constructor(readonly code: ChangeRefusal, detail: string, system: SystemCredential | null = null) {
    super(detail);
    this.system = system;
    this.name = 'ChangeRefused';
  }
}
