/**
 * The permission alerts, checked rather than assumed.
 *
 * A grant the tripwire can't see, one more site, or mail access scoped to
 * leave the set-aside mailbox out, has to be caught where it is made. Two
 * places can make one: Entra (an app role assignment, or a delegated grant on
 * the grant registration) and Exchange (RBAC for Applications, which never
 * touches Entra). Each gets an alert rule in the firm's Log Analytics
 * workspace (docs/index-sites.md, "The permission alerts").
 *
 * Before every cycle the sync copy reads both rules through Azure Resource
 * Manager with its own identity, which holds Monitoring Reader on the rules'
 * resource group and nothing else there. Each rule must:
 *
 *   - exist and be enabled;
 *   - watch its own plane: every query in it reads from that plane's table
 *     (AuditLogs for Entra, OfficeActivity for Exchange) and never mentions
 *     the other plane's table, so one rule can't stand in for both;
 *   - name the identity's object id, and the grant registration's client id
 *     when this deployment has one, in its query;
 *   - have fired within the last ALERT_FRESHNESS_DAYS days. A test event
 *     proves it at setup, and again with each monthly audit, so a rule that
 *     stops firing fails here instead of passing quietly.
 *
 * Any rule that fails, or can't be read, stops the cycle.
 */

import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from '../managedIdentity.js';
import { GRANT_CLIENT_ID_ENV } from '../indexGrants/config.js';
import { ALERT_FRESHNESS_DAYS, SiteRefused, type AlertRuleRef } from './config.js';

const ARM_ORIGIN = 'https://management.azure.com';
const ARM_SCOPE = 'https://management.azure.com/.default';
const RULE_API_VERSION = '2023-12-01';
const ALERTS_API_VERSION = '2019-05-05-preview';
const DAY_MS = 24 * 60 * 60 * 1000;

/** GET a Resource Manager URL with the identity's token. Replaced in tests. */
export type ArmGet = (url: string) => Promise<{ status: number; json: unknown }>;

const credentials = new Map<string, CachedTokenCredential>();

function defaultArmGet(clientId: string): ArmGet {
  let credential = credentials.get(clientId);
  if (!credential) {
    credential = new CachedTokenCredential(new ContainerAppManagedIdentityCredential(clientId));
    credentials.set(clientId, credential);
  }
  const held = credential;
  return async (url) => {
    const token = (await held.getToken(ARM_SCOPE)).token;
    const res = await fetch(url, { headers: { Authorization: `Bearer ${token}` } });
    let json: unknown = null;
    try {
      json = await res.json();
    } catch {
      json = null;
    }
    return { status: res.status, json };
  };
}

let override: ArmGet | null = null;

/** Test hook: answer Resource Manager reads with `fn`. No argument restores the real client. */
export function setArmGetForTests(fn?: ArmGet): void {
  override = fn ?? null;
}

export interface AlertRuleStatus {
  plane: AlertRuleRef['plane'];
  live: boolean;
  /** Why it isn't live. A reason, never a query. */
  problem?: string;
}

// eslint-disable-next-line @typescript-eslint/no-explicit-any
type Json = any;

/** The Log Analytics table each plane's audit events land in, and the other plane's table, which its rule must not read. */
const PLANE_TABLES = {
  entra: { table: 'AuditLogs', other: 'OfficeActivity', otherRe: /\bOfficeActivity\b/ },
  exchange: { table: 'OfficeActivity', other: 'AuditLogs', otherRe: /\bAuditLogs\b/ },
} as const;

/** The table a KQL query starts from, after any leading `//` comments, or null when it doesn't start with one. */
export function querySource(query: string): string | null {
  const lines = query.split('\n');
  const first = lines.findIndex((l) => l.trim() !== '' && !l.trim().startsWith('//'));
  if (first < 0) return null;
  const m = /^\s*([A-Za-z_]\w*)\s*(?:\||$)/.exec(lines.slice(first).join('\n'));
  return m ? m[1] : null;
}

/** Why the rule's queries don't prove it watches `plane`, or null when they do. */
function planeProblem(criteria: Json, plane: AlertRuleRef['plane']): string | null {
  const { table, other, otherRe } = plane === 'entra' ? PLANE_TABLES.entra : PLANE_TABLES.exchange;
  const conditions: Json[] = Array.isArray(criteria?.allOf) ? criteria.allOf : [];
  if (conditions.length === 0) return 'the rule has no query';
  for (const c of conditions) {
    const query = c?.query;
    if (typeof query !== 'string') return 'the rule has a condition with no query';
    if (querySource(query) !== table) return `the rule's query does not read from ${table}`;
    if (otherRe.test(query)) return `the rule's query also reads ${other}; each plane needs its own rule`;
  }
  return null;
}

async function checkRule(get: ArmGet, rule: AlertRuleRef, names: readonly string[], now: number): Promise<AlertRuleStatus> {
  const fail = (problem: string): AlertRuleStatus => ({ plane: rule.plane, live: false, problem });
  let res: { status: number; json: Json };
  try {
    res = await get(`${ARM_ORIGIN}${rule.resourceId}?api-version=${RULE_API_VERSION}`);
  } catch {
    return fail('the rule could not be read');
  }
  if (res.status === 404) return fail('the rule does not exist');
  if (res.status !== 200) return fail(`the rule could not be read (${res.status})`);
  const props = res.json?.properties;
  if (props?.enabled !== true) return fail('the rule is not enabled');
  const wrongPlane = planeProblem(props?.criteria, rule.plane);
  if (wrongPlane) return fail(wrongPlane);
  const criteria = JSON.stringify(props?.criteria ?? {}).toLowerCase();
  for (const name of names) {
    if (!criteria.includes(name.toLowerCase())) return fail('the rule\'s query does not name every identity it must watch');
  }

  const alertsUrl = `${ARM_ORIGIN}/subscriptions/${rule.subscriptionId}/providers/Microsoft.AlertsManagement/alerts`
    + `?api-version=${ALERTS_API_VERSION}&alertRule=${encodeURIComponent(rule.resourceId)}&timeRange=30d`;
  let fired: { status: number; json: Json };
  try {
    fired = await get(alertsUrl);
  } catch {
    return fail('the rule\'s alerts could not be read');
  }
  if (fired.status !== 200) return fail(`the rule's alerts could not be read (${fired.status})`);
  const since = now - ALERT_FRESHNESS_DAYS * DAY_MS;
  const alerts: Json[] = Array.isArray(fired.json?.value) ? fired.json.value : [];
  const recent = alerts.some((a) => {
    const e = a?.properties?.essentials;
    const ruleId = typeof e?.alertRule === 'string' ? e.alertRule.toLowerCase() : '';
    const started = Date.parse(e?.startDateTime ?? '');
    return ruleId === rule.resourceId.toLowerCase() && Number.isFinite(started) && started >= since && started <= now + DAY_MS;
  });
  if (!recent) return fail(`the rule has not fired in the last ${ALERT_FRESHNESS_DAYS} days; run its test event`);
  return { plane: rule.plane, live: true };
}

/** The status of each rule, without acting on it. */
export async function alertRuleStatus(input: {
  clientId: string;
  principalId: string;
  rules: readonly AlertRuleRef[];
  now: number;
  env?: NodeJS.ProcessEnv;
}): Promise<AlertRuleStatus[]> {
  const env = input.env ?? process.env;
  const get = override ?? defaultArmGet(input.clientId);
  // eslint-disable-next-line security/detect-object-injection -- GRANT_CLIENT_ID_ENV is a constant
  const grantClientId = (env[GRANT_CLIENT_ID_ENV] ?? '').trim();
  const names = grantClientId ? [input.principalId, grantClientId] : [input.principalId];
  return Promise.all(input.rules.map((r) => checkRule(get, r, names, input.now)));
}

/** Refuse with `alerts-not-live` unless both rules are live. */
export async function assertAlertsLive(input: Parameters<typeof alertRuleStatus>[0]): Promise<void> {
  const statuses = await alertRuleStatus(input);
  const down = statuses.filter((s) => !s.live);
  if (down.length === 0) return;
  const detail = down.map((s) => `${s.plane}: ${s.problem}`).join('; ');
  console.error(`[siteIndex] ALERT permission alerts not live (${detail}). No chosen site is read until both are.`);
  throw new SiteRefused('alerts-not-live', detail);
}
