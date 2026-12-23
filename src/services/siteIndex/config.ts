/**
 * Chosen sites: shared SharePoint sites an administrator picks for an outside
 * retrieval index, read by the sync copy with its own managed identity
 * (docs/index-sites.md).
 *
 * Off unless a deployment turns it on. With it off nothing in
 * services/siteIndex runs: no table, no token request, no Graph or Azure call,
 * the console route answers 404, and every entry point refuses with
 * `disabled`.
 *
 * The identity holds Graph's `Sites.Selected` application permission and the
 * read role on each chosen site, granted one site at a time by an
 * administrator with their own sign-in (scripts/site-identity.js). It is the
 * one application permission anywhere in this server's deployment, and it sits
 * only on the sync copy, which answers nobody.
 */

import { resolveRunMode, RunModeError } from '../runMode.js';
import { SESSION_KEY_ENV_VARS } from '../indexGrants/config.js';

export const SITE_INDEX_ENV = 'MCP_SITE_INDEX_ENABLED';
/** The client id of the sync copy's own identity. The template sets it on the sync app. */
export const SYNC_IDENTITY_CLIENT_ID_ENV = 'SYNC_IDENTITY_CLIENT_ID';
/** The same identity's object (principal) id, which the alert rules must name. */
export const SYNC_IDENTITY_PRINCIPAL_ID_ENV = 'MCP_SYNC_IDENTITY_PRINCIPAL_ID';
export const TRIPWIRE_SITE_ENV = 'MCP_SITE_TRIPWIRE_SITE_ID';
export const TRIPWIRE_MAILBOX_ENV = 'MCP_SITE_TRIPWIRE_MAILBOX_USER_ID';
export const TRIPWIRE_ONEDRIVE_ENV = 'MCP_SITE_TRIPWIRE_ONEDRIVE_USER_ID';
export const ALERT_RULE_ENTRA_ENV = 'MCP_SITE_ALERT_RULE_ENTRA';
export const ALERT_RULE_EXCHANGE_ENV = 'MCP_SITE_ALERT_RULE_EXCHANGE';
export const LABEL_PROOF_SITE_ENV = 'MCP_SITE_LABEL_PROOF_SITE_ID';
export const LABEL_PROOF_DRIVE_ENV = 'MCP_SITE_LABEL_PROOF_DRIVE_ID';
export const LABEL_PROOF_WORD_ENV = 'MCP_SITE_LABEL_PROOF_WORD_ITEM_ID';
export const LABEL_PROOF_PDF_ENV = 'MCP_SITE_LABEL_PROOF_PDF_ITEM_ID';
export const LABEL_PROOF_LABEL_ENV = 'MCP_SITE_LABEL_PROOF_LABEL_ID';
export const LABEL_PROOF_PUBLISHED_ENV = 'MCP_SITE_LABEL_PROOF_PUBLISHED_AT';

/**
 * The deny-list subject the site identity's reads are judged as. No person or
 * key has this id, so only the deployment default and the administrator's
 * global lists apply to a chosen site: nobody's personal rules widen or narrow
 * what the index holds for everyone.
 */
export const SITE_DENY_SUBJECT = 'site-identity';

/** How long a sync cycle may run after its tripwire before it must run again. */
export const CYCLE_MS = 60 * 60 * 1000;

/** How recently each alert rule must have fired on a test event. */
export const ALERT_FRESHNESS_DAYS = 30;

/** A label must be published this long before the proof files were stored. */
export const LABEL_SETTLE_MS = 24 * 60 * 60 * 1000;

/** True when MCP_SITE_INDEX_ENABLED is `true`. Read on every call, so turning it off takes effect at once. */
export function siteIndexEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  // eslint-disable-next-line security/detect-object-injection -- SITE_INDEX_ENV is a constant
  return (env[SITE_INDEX_ENV] ?? '').trim().toLowerCase() === 'true';
}

/**
 * Why a chosen-site operation was refused. Every refusal is whole: nothing is
 * read.
 *
 *  - `disabled`: chosen sites are off on this instance.
 *  - `not-sync-copy`: only the sync copy reads a chosen site.
 *  - `session-key-present`: this process holds a session store key.
 *  - `misconfigured`: a setting is missing or malformed.
 *  - `tripped`: the tripwire opened something set aside, and every read is
 *    stopped until an administrator clears it.
 *  - `tripwire-unavailable`: the tripwire couldn't run, so the cycle doesn't.
 *  - `alerts-not-live`: a permission alert rule is missing, off, doesn't name
 *    the identity, or hasn't fired on a test event recently.
 *  - `label-proof-missing`: a label is blocked and label support hasn't been
 *    proved by reading a known label back from a Word file and a PDF.
 *  - `cycle-ended`: the cycle's tripwire is too old; start a new cycle.
 *  - `site-not-chosen`: the site isn't on the chosen list, or its lifetime
 *    ran out.
 *  - `opt-in-mismatch`: the site is chosen under another opt-in number than
 *    the one the index named.
 *  - `suspended`: an administrator has suspended the sync copy (the switch in
 *    the stop record), or the newest switch row can't be read and so counts
 *    as suspended. The chosen row is kept; reads resume on Resume.
 *  - `held`: a clear covering the site, or the whole firm, is waiting for the
 *    index to record it (the hold in the stop record), or a hold row can't be
 *    read and so covers everything.
 *  - `site-not-granted`: the site is chosen but Graph refuses it to the
 *    identity: an administrator hasn't granted it yet.
 *  - `site-not-allowed`: the site isn't on the allow-list.
 *  - `drive-refused`: the drive isn't one of the site's own.
 *  - `write-refused`: a write was attempted.
 *  - `path-refused`: something other than the chosen site's files was asked for.
 *  - `audit-unavailable`: the audit row couldn't be written.
 *  - `record-unavailable`: the chosen list, the stop record's switch and holds
 *    or the tripwire record couldn't be read.
 */
export type SiteRefusal =
  | 'disabled'
  | 'not-sync-copy'
  | 'session-key-present'
  | 'misconfigured'
  | 'tripped'
  | 'tripwire-unavailable'
  | 'alerts-not-live'
  | 'label-proof-missing'
  | 'cycle-ended'
  | 'site-not-chosen'
  | 'opt-in-mismatch'
  | 'suspended'
  | 'held'
  | 'site-not-granted'
  | 'site-not-allowed'
  | 'drive-refused'
  | 'write-refused'
  | 'path-refused'
  | 'audit-unavailable'
  | 'record-unavailable';

export class SiteRefused extends Error {
  constructor(readonly reason: SiteRefusal, detail: string) {
    super(`Chosen site refused (${reason}): ${detail}`);
    this.name = 'SiteRefused';
  }
}

/**
 * Refuse with `disabled` unless chosen sites are on. Every exported function
 * that reaches storage, Graph or Azure calls this first.
 */
export function requireSiteIndexEnabled(env: NodeJS.ProcessEnv = process.env): void {
  if (!siteIndexEnabled(env)) throw new SiteRefused('disabled', 'chosen sites are off on this instance');
}

/** Refuse unless this process is the sync copy and holds neither session store key. */
export function assertSiteSyncCopy(env: NodeJS.ProcessEnv = process.env): void {
  let mode: string;
  try {
    mode = resolveRunMode(env);
  } catch (err) {
    if (err instanceof RunModeError) throw new SiteRefused('not-sync-copy', 'the run mode is not recognised');
    throw err;
  }
  if (mode !== 'sync') throw new SiteRefused('not-sync-copy', 'chosen sites are read only by the sync copy');
  for (const name of SESSION_KEY_ENV_VARS) {
    // eslint-disable-next-line security/detect-object-injection -- name iterates the SESSION_KEY_ENV_VARS constant
    if ((env[name] ?? '').trim()) throw new SiteRefused('session-key-present', `the sync copy must not hold ${name}`);
  }
}

function setting(env: NodeJS.ProcessEnv, name: string): string {
  // eslint-disable-next-line security/detect-object-injection -- callers pass one of this module's constant names
  const value = (env[name] ?? '').trim();
  if (!value) throw new SiteRefused('misconfigured', `${name} is required`);
  return value;
}

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

function guidSetting(env: NodeJS.ProcessEnv, name: string): string {
  const value = setting(env, name);
  if (!GUID_RE.test(value)) throw new SiteRefused('misconfigured', `${name} must be a GUID`);
  return value.toLowerCase();
}

/** The sync copy's identity: the client id it asks for tokens with, and the object id the alerts name. */
export function syncIdentity(env: NodeJS.ProcessEnv = process.env): { clientId: string; principalId: string } {
  return { clientId: guidSetting(env, SYNC_IDENTITY_CLIENT_ID_ENV), principalId: guidSetting(env, SYNC_IDENTITY_PRINCIPAL_ID_ENV) };
}

/** The three things set aside and never granted. */
export interface TripwireTargets {
  siteId: string;
  mailboxUserId: string;
  oneDriveUserId: string;
}

export function tripwireTargets(env: NodeJS.ProcessEnv = process.env): TripwireTargets {
  return {
    siteId: setting(env, TRIPWIRE_SITE_ENV),
    mailboxUserId: guidSetting(env, TRIPWIRE_MAILBOX_ENV),
    oneDriveUserId: guidSetting(env, TRIPWIRE_ONEDRIVE_ENV),
  };
}

const ALERT_RULE_RE = /^\/subscriptions\/([0-9a-f-]{36})\/resourceGroups\/([A-Za-z0-9._()-]{1,90})\/providers\/Microsoft\.Insights\/scheduledQueryRules\/([A-Za-z0-9._-]{1,260})$/i;

export interface AlertRuleRef {
  /** `entra` watches Entra's audit log, `exchange` Exchange's admin audit log. */
  plane: 'entra' | 'exchange';
  resourceId: string;
  subscriptionId: string;
  resourceGroup: string;
}

function alertRule(env: NodeJS.ProcessEnv, name: string, plane: AlertRuleRef['plane']): AlertRuleRef {
  const value = setting(env, name);
  const m = ALERT_RULE_RE.exec(value);
  if (!m) throw new SiteRefused('misconfigured', `${name} must be the resource id of a Log Analytics scheduled query rule`);
  return { plane, resourceId: value, subscriptionId: m[1].toLowerCase(), resourceGroup: m[2] };
}

/**
 * The two permission alert rules: one on each place a permission can be
 * granted. They must be two rules. One rule named twice would pass the gate
 * for both planes while watching only one of them, so the same resource id
 * (Resource Manager ids are case-insensitive) is a misconfiguration.
 */
export function alertRules(env: NodeJS.ProcessEnv = process.env): AlertRuleRef[] {
  const entra = alertRule(env, ALERT_RULE_ENTRA_ENV, 'entra');
  const exchange = alertRule(env, ALERT_RULE_EXCHANGE_ENV, 'exchange');
  if (entra.resourceId.toLowerCase() === exchange.resourceId.toLowerCase()) {
    throw new SiteRefused('misconfigured', `${ALERT_RULE_ENTRA_ENV} and ${ALERT_RULE_EXCHANGE_ENV} must name two different rules`);
  }
  return [entra, exchange];
}

/** The files that prove label support, and the label they carry. */
export interface LabelProofSettings {
  siteId: string;
  driveId: string;
  wordItemId: string;
  pdfItemId: string;
  labelId: string;
  publishedAtMs: number;
}

/** The label proof's settings, or null when none of them is set. Half a proof is a misconfiguration. */
export function labelProofSettings(env: NodeJS.ProcessEnv = process.env): LabelProofSettings | null {
  const names = [LABEL_PROOF_SITE_ENV, LABEL_PROOF_DRIVE_ENV, LABEL_PROOF_WORD_ENV, LABEL_PROOF_PDF_ENV, LABEL_PROOF_LABEL_ENV, LABEL_PROOF_PUBLISHED_ENV];
  // eslint-disable-next-line security/detect-object-injection -- n iterates a constant list
  if (names.every((n) => !(env[n] ?? '').trim())) return null;
  const published = Date.parse(setting(env, LABEL_PROOF_PUBLISHED_ENV));
  if (!Number.isFinite(published)) throw new SiteRefused('misconfigured', `${LABEL_PROOF_PUBLISHED_ENV} must be a date and time`);
  return {
    siteId: setting(env, LABEL_PROOF_SITE_ENV),
    driveId: setting(env, LABEL_PROOF_DRIVE_ENV),
    wordItemId: setting(env, LABEL_PROOF_WORD_ENV),
    pdfItemId: setting(env, LABEL_PROOF_PDF_ENV),
    labelId: guidSetting(env, LABEL_PROOF_LABEL_ENV),
    publishedAtMs: published,
  };
}

/** The tenant chosen-site rows are kept under. */
export function siteTenant(tenantId?: string): string {
  const t = (tenantId || process.env.AZURE_TENANT_ID || '').trim();
  if (!t) throw new SiteRefused('misconfigured', 'no tenant id');
  return t;
}
