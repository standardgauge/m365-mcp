#!/usr/bin/env node
/**
 * site-identity.js: grant, remove and audit the sync copy's access to chosen
 * sites, run by an administrator with their own sign-in
 * (docs/site-identity-script.md).
 *
 * The sync copy can't prove its own reach: site grants are kept on the sites,
 * not in its token, and Microsoft says not to read that token anyway. So this
 * runs outside it, as a person, and asks Graph directly.
 *
 *   M365_ADMIN_GRAPH_TOKEN=... node scripts/site-identity.js <command> [options]
 *
 * Commands:
 *
 *   assign-role --identity <clientId>
 *       Give the identity Graph's Sites.Selected application permission. If it
 *       already has it, take it off and put it back, which is the test event
 *       for the Entra alert rule.
 *   grant --identity <clientId> --site <siteId> --chosen <file>
 *       Grant the identity the read role on one site. Refused unless the site
 *       is on the chosen list and its pick hasn't expired.
 *   remove --identity <clientId> --site <siteId>
 *       Remove every permission the identity holds on one site.
 *   remove-all --identity <clientId>
 *       Remove the identity's permissions from every site the sign-in can
 *       list. For incident response.
 *   audit --identity <clientId> --chosen <file> --exchange <file>
 *         [--grant-registration <clientId>]
 *       Compare everything the identity holds with what was chosen. Exits 1 on
 *       any difference, and on anything it couldn't check.
 *
 * `--chosen` is the console's chosen list: the JSON the search index console's
 * administrator view (GET /api/manage/index/admin)
 * returns, with each pick's expiresAt. An expired pick counts as not chosen:
 * grant refuses it and audit reports its grant as an extra site. `--exchange` is
 * the JSON the PowerShell step in the doc writes from Exchange Online.
 *
 * The token is the administrator's own delegated Graph token, with
 * Sites.FullControl.All, Application.Read.All and
 * DelegatedPermissionGrant.Read.All (and AppRoleAssignment.ReadWrite.All for
 * assign-role). It is read from the environment, never from a file or an
 * argument, and never printed.
 */

'use strict';

const fs = require('fs');

const GRAPH = 'https://graph.microsoft.com/v1.0';
const GRAPH_APP_ID = '00000003-0000-0000-c000-000000000000';
const SITES_SELECTED = 'Sites.Selected';
/** Delegated scopes the grant registration may hold. Anything else is a finding. */
const GRANT_REGISTRATION_SCOPES = new Set(['mail.read', 'openid', 'profile', 'email', 'offline_access']);
const EXCHANGE_MAX_AGE_MS = 24 * 60 * 60 * 1000;
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

class ScriptError extends Error {}

/** Most pages one collection read follows before it gives up and fails. */
const MAX_PAGES = 1000;

function isRecord(v) {
  return v !== null && typeof v === 'object' && !Array.isArray(v);
}

/** A Graph URL's decoded path, which a collection's next links keep. */
function pathOf(url) {
  try {
    return decodeURIComponent(new URL(url).pathname);
  } catch {
    return null;
  }
}

/** A small Graph client over `fetchImpl`, with the token held in the closure. */
function createGraph(token, fetchImpl = fetch) {
  async function call(method, path, body) {
    const url = path.startsWith('https://') ? path : `${GRAPH}${path}`;
    if (!url.startsWith(`${GRAPH}/`)) throw new ScriptError('refusing a URL that is not Graph v1.0');
    const res = await fetchImpl(url, {
      method,
      headers: { Authorization: `Bearer ${token}`, ...(body ? { 'Content-Type': 'application/json' } : {}) },
      body: body ? JSON.stringify(body) : undefined,
    });
    let json = null;
    if (res.status !== 204) {
      try { json = await res.json(); } catch { json = null; }
    }
    if (res.status >= 400) {
      const err = new ScriptError(`${method} ${path.split('?')[0]} failed: ${res.status}${json?.error?.code ? ` ${json.error.code}` : ''}`);
      err.status = res.status;
      throw err;
    }
    return json;
  }
  return {
    get: (path) => call('GET', path),
    post: (path, body) => call('POST', path, body),
    del: (path) => call('DELETE', path),
    /**
     * Every row of a Graph collection. A collection is complete only when a
     * page arrives without `@odata.nextLink` (https://learn.microsoft.com/en-us/graph/paging),
     * so anything that can't prove that throws instead of returning what it
     * has: a page without a `value` list or with a row that isn't a record, a
     * next link that isn't a string, leaves the collection or repeats one
     * already read, and a walk that runs out of pages.
     */
    async getAll(path) {
      const out = [];
      const collection = pathOf(`${GRAPH}${path}`);
      const seen = new Set();
      let next = path;
      for (let page = 0; page < MAX_PAGES; page++) {
        seen.add(next);
        const json = await call('GET', next);
        const what = `GET ${path.split('?')[0]}`;
        if (!Array.isArray(json?.value)) throw new ScriptError(`${what}: page ${page + 1} has no value list; the collection can't be read in full`);
        if (!json.value.every(isRecord)) throw new ScriptError(`${what}: page ${page + 1} has a row that isn't a record`);
        out.push(...json.value);
        const link = json['@odata.nextLink'];
        if (link === undefined || link === null) return out;
        if (typeof link !== 'string' || !link.startsWith(`${GRAPH}/`)) throw new ScriptError(`${what}: page ${page + 1} has a next link that isn't Graph v1.0`);
        if (pathOf(link) !== collection) throw new ScriptError(`${what}: page ${page + 1}'s next link leaves the collection`);
        if (seen.has(link)) throw new ScriptError(`${what}: page ${page + 1}'s next link repeats a page already read`);
        next = link;
      }
      throw new ScriptError(`GET ${path.split('?')[0]}: still paging after ${MAX_PAGES} pages; the collection can't be read in full`);
    },
  };
}

function enc(id) {
  return encodeURIComponent(id);
}

function guid(value, name) {
  if (typeof value !== 'string' || !GUID_RE.test(value)) throw new ScriptError(`${name} must be a GUID`);
  return value.toLowerCase();
}

/**
 * The chosen list, from the console's JSON: `[{ siteId, expiresAt }]`, where
 * `expiresAt` is null for a pick that lasts always. Every row must carry its
 * lifetime. A bare list of site ids is refused: it can't say a pick has
 * expired, and dropping that is how an expired site's grant would pass.
 */
function parseChosen(text) {
  let json;
  try {
    json = JSON.parse(text);
  } catch {
    throw new ScriptError('the chosen list must be the JSON the search index console\'s administrator view returns');
  }
  const list = Array.isArray(json) ? json : json?.sites;
  if (!Array.isArray(list)) throw new ScriptError('the chosen list has no sites array');
  const rows = new Map();
  for (const row of list) {
    const siteId = row?.siteId;
    if (typeof siteId !== 'string' || !siteId) throw new ScriptError('a chosen-list row has no siteId; pass the console\'s JSON, which carries each pick\'s lifetime');
    if (!Object.prototype.hasOwnProperty.call(row, 'expiresAt')) throw new ScriptError(`chosen site ${siteId} has no expiresAt; pass the console's JSON, which carries each pick's lifetime`);
    let expiresAt = null;
    if (row.expiresAt !== null) {
      expiresAt = typeof row.expiresAt === 'string' ? Date.parse(row.expiresAt) : NaN;
      if (!Number.isFinite(expiresAt)) throw new ScriptError(`chosen site ${siteId} has an expiresAt that isn't a time`);
    }
    if (rows.has(siteId)) throw new ScriptError(`chosen site ${siteId} is listed twice`);
    rows.set(siteId, { siteId, expiresAt });
  }
  return [...rows.values()];
}

/** Whether a chosen row's lifetime has run out at `now`. */
function expired(row, now) {
  return row.expiresAt !== null && now >= row.expiresAt;
}

function when(ms) {
  return new Date(ms).toISOString();
}

/** Whether a site permission names this application. */
function namesApp(permission, appId) {
  const want = appId.toLowerCase();
  const identities = [
    ...(Array.isArray(permission?.grantedToIdentitiesV2) ? permission.grantedToIdentitiesV2 : []),
    ...(Array.isArray(permission?.grantedToIdentities) ? permission.grantedToIdentities : []),
    permission?.grantedToV2,
    permission?.grantedTo,
  ];
  return identities.some((i) => typeof i?.application?.id === 'string' && i.application.id.toLowerCase() === want);
}

async function servicePrincipal(graph, appId) {
  try {
    return await graph.get(`/servicePrincipals(appId='${enc(appId)}')?$select=id,appId,displayName,appRoles`);
  } catch (err) {
    if (err.status === 404) return null;
    throw err;
  }
}

async function graphSitesSelected(graph) {
  const sp = await servicePrincipal(graph, GRAPH_APP_ID);
  const role = (sp?.appRoles ?? []).find((r) => r.value === SITES_SELECTED);
  if (!sp || !role) throw new ScriptError('Microsoft Graph\'s Sites.Selected role could not be found');
  return { graphSp: sp, role };
}

async function requireIdentity(graph, appId) {
  const sp = await servicePrincipal(graph, appId);
  if (!sp) throw new ScriptError('the identity has no service principal in this tenant');
  return sp;
}

// ── Commands ──

async function assignRole(graph, { identity }) {
  const sp = await requireIdentity(graph, identity);
  const { graphSp, role } = await graphSitesSelected(graph);
  const assignments = await graph.getAll(`/servicePrincipals/${enc(sp.id)}/appRoleAssignments`);
  const existing = assignments.filter((a) => a.resourceId === graphSp.id && a.appRoleId === role.id);
  for (const a of existing) await graph.del(`/servicePrincipals/${enc(sp.id)}/appRoleAssignments/${enc(a.id)}`);
  await graph.post(`/servicePrincipals/${enc(sp.id)}/appRoleAssignments`, { principalId: sp.id, resourceId: graphSp.id, appRoleId: role.id });
  return [existing.length ? 'Sites.Selected taken off and put back (the Entra alert rule should fire)' : 'Sites.Selected assigned'];
}

function isReadOnly(p) {
  return Array.isArray(p.roles) && p.roles.length === 1 && p.roles[0] === 'read';
}

async function grant(graph, { identity, site, chosen, now = Date.now() }) {
  const row = chosen.find((c) => c.siteId === site);
  if (!row) throw new ScriptError('the site is not on the chosen list; choose it in the console first');
  if (expired(row, now)) throw new ScriptError(`the site's pick expired at ${when(row.expiresAt)}; choose it again in the console first`);
  const sp = await requireIdentity(graph, identity);
  const existing = (await graph.getAll(`/sites/${enc(site)}/permissions`)).filter((p) => namesApp(p, identity));
  // Already granted only when the identity holds exactly one permission here and
  // it is read alone. A read beside a write or wider grant is not "already
  // granted read": the identity can do more than read, so it is refused.
  if (existing.length === 1 && isReadOnly(existing[0])) return ['already granted read'];
  if (existing.length) throw new ScriptError('the identity already holds a role other than read on this site; remove it first');
  await graph.post(`/sites/${enc(site)}/permissions`, {
    roles: ['read'],
    grantedToIdentities: [{ application: { id: identity, displayName: sp.displayName ?? 'sync identity' } }],
  });
  return ['granted read'];
}

async function removeFromSite(graph, identity, site) {
  const mine = (await graph.getAll(`/sites/${enc(site)}/permissions`)).filter((p) => namesApp(p, identity));
  for (const p of mine) await graph.del(`/sites/${enc(site)}/permissions/${enc(p.id)}`);
  return mine.length;
}

async function remove(graph, { identity, site }) {
  const n = await removeFromSite(graph, identity, site);
  return [n ? `removed ${n} permission(s)` : 'held no permission on the site'];
}

/** Every site the administrator's sign-in can list, by id. */
async function listSites(graph) {
  const sites = await graph.getAll('/sites?search=*&$select=id,webUrl,displayName&$top=200');
  return [...new Set(sites.map((s) => s.id).filter(Boolean))];
}

async function removeAll(graph, { identity }) {
  const lines = [];
  let failed = 0;
  for (const site of await listSites(graph)) {
    try {
      const n = await removeFromSite(graph, identity, site);
      if (n) lines.push(`${site}: removed ${n} permission(s)`);
    } catch (err) {
      failed++;
      lines.push(`${site}: could not be checked (${err.message})`);
    }
  }
  lines.push(failed ? `${failed} site(s) could not be checked; remove the identity's access to them by hand, or delete the identity` : 'done');
  return lines;
}

function parseExchange(text, appIds, now) {
  const json = JSON.parse(text);
  const findings = [];
  const generated = Date.parse(json?.generatedAt ?? '');
  if (!Number.isFinite(generated) || now - generated > EXCHANGE_MAX_AGE_MS || generated - now > EXCHANGE_MAX_AGE_MS) {
    findings.push('exchange: the inventory is missing its time or more than a day old; run the PowerShell step again');
  }
  // A collection that is missing or isn't a list of records means the
  // inventory didn't look, not that it found nothing: it fails the audit.
  const list = (name, ok) => {
    const value = json?.[name];
    if (!Array.isArray(value)) {
      findings.push(`exchange: the inventory has no ${name} list; run the PowerShell step again`);
      return [];
    }
    const bad = value.filter((v) => !ok(v)).length;
    if (bad) findings.push(`exchange: ${bad} malformed entr${bad === 1 ? 'y' : 'ies'} in ${name}; run the PowerShell step again`);
    return value.filter(ok);
  };
  const str = (v) => typeof v === 'string' && v !== '';
  const checkedAppIds = list('checkedAppIds', str);
  const servicePrincipals = list('servicePrincipals', (v) => isRecord(v) && (str(v.AppId) || str(v.appId)));
  const roleAssignments = list('roleAssignments', (v) => isRecord(v) && (str(v.Role) || str(v.role)));
  const checked = new Set(checkedAppIds.map((s) => s.toLowerCase()));
  for (const id of appIds) if (!checked.has(id)) findings.push(`exchange: the inventory doesn't cover ${id}`);
  for (const sp of servicePrincipals) {
    findings.push(`exchange: service principal registered for ${str(sp.AppId) ? sp.AppId : sp.appId}; none is expected`);
  }
  for (const ra of roleAssignments) {
    findings.push(`exchange: management role assignment ${str(ra.Role) ? ra.Role : ra.role} (${str(ra.Name) ? ra.Name : str(ra.name) ? ra.name : '?'}); none is expected`);
  }
  return findings;
}

async function appPermissionFindings(graph, label, sp, graphSp, allowedRoleId) {
  const findings = [];
  const roleName = (a) => {
    if (a.resourceId === graphSp.id) return (graphSp.appRoles ?? []).find((r) => r.id === a.appRoleId)?.value ?? a.appRoleId;
    return a.appRoleId;
  };
  const assignments = await graph.getAll(`/servicePrincipals/${enc(sp.id)}/appRoleAssignments`);
  let hasAllowed = false;
  for (const a of assignments) {
    if (allowedRoleId && a.resourceId === graphSp.id && a.appRoleId === allowedRoleId) hasAllowed = true;
    else findings.push(`${label}: extra permission ${a.resourceDisplayName ?? a.resourceId} ${roleName(a)}`);
  }
  if (allowedRoleId && !hasAllowed) findings.push(`${label}: does not hold Sites.Selected`);
  return { findings, grants: await graph.getAll(`/oauth2PermissionGrants?$filter=clientId eq '${enc(sp.id)}'`) };
}

async function audit(graph, { identity, chosen, exchangeText, grantRegistration, now = Date.now() }) {
  const findings = [];
  const notes = [];
  const { graphSp, role } = await graphSitesSelected(graph);

  // The identity's app roles and delegated grants.
  const sp = await requireIdentity(graph, identity);
  const mine = await appPermissionFindings(graph, 'identity', sp, graphSp, role.id);
  findings.push(...mine.findings);
  for (const g of mine.grants) findings.push(`identity: extra delegated grant ${g.scope ?? ''}`.trim());
  notes.push(`identity holds ${mine.findings.length === 0 ? 'only Sites.Selected' : 'more than Sites.Selected'}`);

  // The grant registration: delegated Mail.Read and nothing else.
  const appIds = [identity];
  if (grantRegistration) {
    appIds.push(grantRegistration);
    const reg = await servicePrincipal(graph, grantRegistration);
    if (!reg) {
      notes.push('grant registration has no service principal yet; nothing granted');
    } else {
      const r = await appPermissionFindings(graph, 'grant registration', reg, graphSp, null);
      findings.push(...r.findings);
      let mailRead = false;
      for (const g of r.grants) {
        const scopes = String(g.scope ?? '').split(/\s+/).filter(Boolean);
        if (g.resourceId !== graphSp.id) { findings.push(`grant registration: delegated grant on a resource other than Microsoft Graph (${g.resourceId})`); continue; }
        for (const s of scopes) {
          if (s.toLowerCase() === 'mail.read') mailRead = true;
          else if (!GRANT_REGISTRATION_SCOPES.has(s.toLowerCase())) findings.push(`grant registration: extra delegated permission ${s}`);
        }
      }
      if (r.grants.length && !mailRead) notes.push('grant registration has delegated grants without Mail.Read');
    }
  }

  // Exchange: no service principal and no role assignment for either.
  if (exchangeText === undefined) findings.push('exchange: not inventoried; run the PowerShell step and pass --exchange');
  else findings.push(...parseExchange(exchangeText, appIds, now));

  // Sites: every grant on every site the sign-in can list, against the chosen
  // list. A pick whose lifetime has run out chooses nothing: a grant left on it
  // is an extra site.
  const active = chosen.filter((c) => !expired(c, now));
  const lapsed = new Map(chosen.filter((c) => expired(c, now)).map((c) => [c.siteId, c.expiresAt]));
  const chosenSet = new Set(active.map((c) => c.siteId));
  const sites = [...new Set([...chosen.map((c) => c.siteId), ...(await listSites(graph))])];
  for (const site of sites) {
    let perms;
    try {
      perms = (await graph.getAll(`/sites/${enc(site)}/permissions`)).filter((p) => namesApp(p, identity));
    } catch (err) {
      findings.push(`site ${site}: grants could not be read (${err.message})`);
      continue;
    }
    if (chosenSet.has(site)) {
      if (perms.length === 0) findings.push(`site ${site}: chosen but not granted`);
      for (const p of perms) {
        const roles = Array.isArray(p.roles) ? p.roles : [];
        if (!(roles.length === 1 && roles[0] === 'read')) findings.push(`site ${site}: holds ${roles.join(', ') || 'no role'}, expected read only`);
      }
    } else if (perms.length > 0) {
      findings.push(lapsed.has(site)
        ? `extra site ${site}: granted but its pick expired at ${when(lapsed.get(site))}`
        : `extra site ${site}: granted but not chosen`);
    }
  }
  notes.push(`checked ${sites.length} site(s), ${active.length} chosen${lapsed.size ? `, ${lapsed.size} expired` : ''}`);
  return { findings, notes };
}

// ── CLI ──

function parseArgs(argv) {
  const [command, ...rest] = argv;
  const opts = {};
  for (let i = 0; i < rest.length; i++) {
    const a = rest[i];
    if (!a.startsWith('--')) throw new ScriptError(`unexpected argument ${a}`);
    const v = rest[i + 1];
    if (v === undefined || v.startsWith('--')) throw new ScriptError(`${a} needs a value`);
    opts[a.slice(2)] = v;
    i++;
  }
  return { command, opts };
}

async function main(argv = process.argv.slice(2), env = process.env, fetchImpl = fetch, out = console.log) {
  const { command, opts } = parseArgs(argv);
  const token = (env.M365_ADMIN_GRAPH_TOKEN ?? '').trim();
  if (!token) throw new ScriptError('set M365_ADMIN_GRAPH_TOKEN to your own Graph token (docs/site-identity-script.md)');
  const graph = createGraph(token, fetchImpl);
  const identity = guid(opts.identity, '--identity');
  const chosen = () => {
    if (!opts.chosen) throw new ScriptError('--chosen is required');
    return parseChosen(fs.readFileSync(opts.chosen, 'utf8'));
  };
  const site = () => {
    if (!opts.site) throw new ScriptError('--site is required');
    return opts.site;
  };
  let lines;
  switch (command) {
    case 'assign-role': lines = await assignRole(graph, { identity }); break;
    case 'grant': lines = await grant(graph, { identity, site: site(), chosen: chosen() }); break;
    case 'remove': lines = await remove(graph, { identity, site: site() }); break;
    case 'remove-all': lines = await removeAll(graph, { identity }); break;
    case 'audit': {
      const result = await audit(graph, {
        identity,
        chosen: chosen(),
        exchangeText: opts.exchange ? fs.readFileSync(opts.exchange, 'utf8') : undefined,
        grantRegistration: opts['grant-registration'] ? guid(opts['grant-registration'], '--grant-registration') : undefined,
      });
      for (const n of result.notes) out(n);
      for (const f of result.findings) out(`FAIL ${f}`);
      out(result.findings.length ? `audit failed: ${result.findings.length} difference(s)` : 'audit passed');
      return result.findings.length ? 1 : 0;
    }
    default: throw new ScriptError('commands: assign-role, grant, remove, remove-all, audit');
  }
  for (const l of lines) out(l);
  return 0;
}

if (require.main === module) {
  main().then((code) => { process.exitCode = code; }, (err) => {
    console.error(err instanceof ScriptError ? `error: ${err.message}` : err);
    process.exitCode = 2;
  });
}

module.exports = { createGraph, parseChosen, namesApp, parseExchange, assignRole, grant, remove, removeAll, audit, main, ScriptError };
