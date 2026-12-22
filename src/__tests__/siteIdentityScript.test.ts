/**
 * scripts/site-identity.js: the administrator's grant, remove and audit of the
 * sync copy's site identity, run against a fake Graph.
 *
 * What these tests hold:
 *  - the audit passes on exactly what was chosen, and fails on an extra Graph
 *    permission, an extra delegated grant, an extra site, a chosen site that
 *    isn't granted, a site role wider than read, anything Exchange holds for
 *    either app, a stale Exchange inventory, and a grant registration with
 *    more than Mail.Read;
 *  - grant refuses a site that isn't on the chosen list, or whose pick has
 *    expired, and the audit reports an expired pick's grant as an extra site;
 *  - grant counts the site as already granted only when the identity holds
 *    exactly one read-only permission there; a read beside a wider grant is
 *    refused;
 *  - the chosen list must carry each pick's lifetime: a bare list of site ids
 *    is refused;
 *  - remove and remove-all take the identity off sites and leave other apps'
 *    grants alone;
 *  - the token comes only from the environment and is never printed;
 *  - a collection read returns every page or throws, so a present but empty
 *    next link fails the audit and remove-all rather than end the list.
 */
import { mkdtempSync, writeFileSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';
import type { AdminView } from '../services/indexConsole/consoleService.js';

const script = require('../../scripts/site-identity.js') as {
  createGraph: (token: string, fetchImpl: typeof fetch) => unknown;
  audit: (graph: unknown, opts: Record<string, unknown>) => Promise<{ findings: string[]; notes: string[] }>;
  grant: (graph: unknown, opts: Record<string, unknown>) => Promise<string[]>;
  remove: (graph: unknown, opts: Record<string, unknown>) => Promise<string[]>;
  removeAll: (graph: unknown, opts: Record<string, unknown>) => Promise<string[]>;
  assignRole: (graph: unknown, opts: Record<string, unknown>) => Promise<string[]>;
  parseChosen: (text: string) => Array<{ siteId: string; expiresAt: number | null }>;
  main: (argv: string[], env: NodeJS.ProcessEnv, fetchImpl: typeof fetch, out: (l: string) => void) => Promise<number>;
  ScriptError: new (message: string) => Error;
};

const IDENTITY = '0a0a0a0a-0000-0000-0000-000000000001';
const IDENTITY_SP = 'sp-identity';
const GRANT_REG = '0c0c0c0c-0000-0000-0000-000000000003';
const GRANT_REG_SP = 'sp-grant';
const OTHER_APP = '0f0f0f0f-0000-0000-0000-00000000000f';
const GRAPH_SP = 'sp-graph';
const SITES_SELECTED = 'role-sites-selected';
const MAIL_READ_ALL = 'role-mail-read';
const SITE_A = 'fabrikam.sharepoint.com,aaaa,1111';
const SITE_B = 'fabrikam.sharepoint.com,bbbb,2222';
const SITE_C = 'fabrikam.sharepoint.com,cccc,3333';
const NOW = Date.parse('2026-12-20T12:00:00Z');
const TOKEN = 'admin-token-secret-value';

/** Chosen-list rows that last always, as parseChosen returns them. */
function picks(...ids: string[]) {
  return ids.map((siteId) => ({ siteId, expiresAt: null as number | null }));
}

interface Perm { id: string; roles: string[]; appId: string }

interface World {
  appRoles: Map<string, Array<{ id: string; resourceId: string; appRoleId: string; resourceDisplayName: string }>>;
  delegated: Map<string, Array<{ resourceId: string; scope: string }>>;
  sites: Map<string, Perm[]>;
  requests: Array<{ method: string; url: string; auth: string; body?: unknown }>;
  nextId: number;
  /** Answers a GET before the default world does, when a test pages a collection. */
  intercept?: (path: string, u: URL) => Response | undefined;
}

let world: World;

function reset(): void {
  world = {
    appRoles: new Map([
      [IDENTITY_SP, [{ id: 'a1', resourceId: GRAPH_SP, appRoleId: SITES_SELECTED, resourceDisplayName: 'Microsoft Graph' }]],
      [GRANT_REG_SP, []],
    ]),
    delegated: new Map([[IDENTITY_SP, []], [GRANT_REG_SP, [{ resourceId: GRAPH_SP, scope: 'openid offline_access Mail.Read' }]]]),
    sites: new Map([
      [SITE_A, [{ id: 'p-a', roles: ['read'], appId: IDENTITY }, { id: 'p-a2', roles: ['write'], appId: OTHER_APP }]],
      [SITE_B, [{ id: 'p-b', roles: ['read'], appId: IDENTITY }]],
      [SITE_C, [{ id: 'p-c', roles: ['read'], appId: OTHER_APP }]],
    ]),
    requests: [],
    nextId: 1,
  };
}

function reply(status: number, json?: unknown): Response {
  return { status, json: () => Promise.resolve(json ?? {}) } as Response;
}

const fakeFetch = (async (input: string | URL, init: RequestInit = {}) => {
  const url = String(input);
  const method = init.method ?? 'GET';
  const auth = String((init.headers as Record<string, string>)?.Authorization ?? '');
  const body = typeof init.body === 'string' ? JSON.parse(init.body) as unknown : undefined;
  world.requests.push({ method, url, auth, body });
  const u = new URL(url);
  const path = decodeURIComponent(u.pathname.replace(/^\/v1\.0/, ''));
  const intercepted = method === 'GET' ? world.intercept?.(path, u) : undefined;
  if (intercepted) return intercepted;

  let m = /^\/servicePrincipals\(appId='([^']+)'\)$/.exec(path);
  if (m) {
    if (m[1] === '00000003-0000-0000-c000-000000000000') {
      return reply(200, { id: GRAPH_SP, appRoles: [{ id: SITES_SELECTED, value: 'Sites.Selected' }, { id: MAIL_READ_ALL, value: 'Mail.Read' }] });
    }
    if (m[1] === IDENTITY) return reply(200, { id: IDENTITY_SP, appId: IDENTITY, displayName: 'mcp-sync' });
    if (m[1] === GRANT_REG) return reply(200, { id: GRANT_REG_SP, appId: GRANT_REG, displayName: 'mcp-index-grants' });
    return reply(404, { error: { code: 'Request_ResourceNotFound' } });
  }
  m = /^\/servicePrincipals\/([^/]+)\/appRoleAssignments(?:\/([^/]+))?$/.exec(path);
  if (m) {
    const list = world.appRoles.get(m[1]) ?? [];
    if (method === 'GET') return reply(200, { value: list });
    if (method === 'DELETE') { world.appRoles.set(m[1], list.filter((a) => a.id !== m![2])); return reply(204); }
    if (method === 'POST') {
      const b = body as { resourceId: string; appRoleId: string };
      list.push({ id: `a${world.nextId++}`, resourceId: b.resourceId, appRoleId: b.appRoleId, resourceDisplayName: 'Microsoft Graph' });
      world.appRoles.set(m[1], list);
      return reply(201, {});
    }
  }
  if (path === '/oauth2PermissionGrants') {
    const client = /clientId eq '([^']+)'/.exec(u.searchParams.get('$filter') ?? '')?.[1] ?? '';
    return reply(200, { value: world.delegated.get(client) ?? [] });
  }
  if (path === '/sites' && u.searchParams.get('search') === '*') {
    return reply(200, { value: [...world.sites.keys()].map((id) => ({ id })) });
  }
  m = /^\/sites\/([^/]+)\/permissions(?:\/([^/]+))?$/.exec(path);
  if (m) {
    const perms = world.sites.get(m[1]);
    if (!perms) return reply(404, { error: { code: 'itemNotFound' } });
    if (method === 'GET') {
      return reply(200, { value: perms.map((p) => ({ id: p.id, roles: p.roles, grantedToIdentitiesV2: [{ application: { id: p.appId } }] })) });
    }
    if (method === 'DELETE') { world.sites.set(m[1], perms.filter((p) => p.id !== m![2])); return reply(204); }
    if (method === 'POST') {
      const b = body as { roles: string[]; grantedToIdentities: Array<{ application: { id: string } }> };
      perms.push({ id: `p${world.nextId++}`, roles: b.roles, appId: b.grantedToIdentities[0].application.id });
      return reply(201, {});
    }
  }
  return reply(500, { error: { code: `unexpected ${method} ${path}` } });
}) as typeof fetch;

function exchange(over: Record<string, unknown> = {}): string {
  return JSON.stringify({ generatedAt: new Date(NOW - 60_000).toISOString(), checkedAppIds: [IDENTITY, GRANT_REG], servicePrincipals: [], roleAssignments: [], ...over });
}

function graph() {
  return script.createGraph(TOKEN, fakeFetch);
}

function run(over: Record<string, unknown> = {}) {
  return script.audit(graph(), { identity: IDENTITY, chosen: picks(SITE_A, SITE_B), exchangeText: exchange(), grantRegistration: GRANT_REG, now: NOW, ...over });
}

beforeEach(reset);

describe('audit', () => {
  it('passes on exactly what was chosen', async () => {
    const result = await run();
    expect(result.findings).toEqual([]);
  });

  it('reports an extra Graph permission on the identity', async () => {
    world.appRoles.get(IDENTITY_SP)!.push({ id: 'a2', resourceId: GRAPH_SP, appRoleId: MAIL_READ_ALL, resourceDisplayName: 'Microsoft Graph' });
    expect((await run()).findings).toEqual(['identity: extra permission Microsoft Graph Mail.Read']);
  });

  it('reports an identity that has lost Sites.Selected', async () => {
    world.appRoles.set(IDENTITY_SP, []);
    expect((await run()).findings).toEqual(['identity: does not hold Sites.Selected']);
  });

  it('reports a delegated grant on the identity', async () => {
    world.delegated.set(IDENTITY_SP, [{ resourceId: GRAPH_SP, scope: 'Files.Read.All' }]);
    expect((await run()).findings).toEqual(['identity: extra delegated grant Files.Read.All']);
  });

  it('reports an extra site: granted but not chosen', async () => {
    world.sites.get(SITE_C)!.push({ id: 'p-c2', roles: ['read'], appId: IDENTITY });
    expect((await run()).findings).toEqual([`extra site ${SITE_C}: granted but not chosen`]);
  });

  it('reports a site removed from the chosen list whose grant is still on the identity', async () => {
    expect((await run({ chosen: picks(SITE_A) })).findings).toEqual([`extra site ${SITE_B}: granted but not chosen`]);
  });

  it('reports an expired pick whose grant is still on the identity as an extra site', async () => {
    const chosen = [{ siteId: SITE_A, expiresAt: null }, { siteId: SITE_B, expiresAt: NOW - 1000 }];
    const result = await run({ chosen });
    expect(result.findings).toEqual([`extra site ${SITE_B}: granted but its pick expired at ${new Date(NOW - 1000).toISOString()}`]);
    expect(result.notes).toContain('checked 3 site(s), 1 chosen, 1 expired');
  });

  it('expires a pick at its expiresAt, not after', async () => {
    expect((await run({ chosen: [...picks(SITE_A), { siteId: SITE_B, expiresAt: NOW }] })).findings).toHaveLength(1);
    expect((await run({ chosen: [...picks(SITE_A), { siteId: SITE_B, expiresAt: NOW + 1 }] })).findings).toEqual([]);
  });

  it('passes an expired pick once its grant is removed', async () => {
    world.sites.set(SITE_B, []);
    expect((await run({ chosen: [...picks(SITE_A), { siteId: SITE_B, expiresAt: NOW - 1000 }] })).findings).toEqual([]);
  });

  it('reports a chosen site that isn\'t granted, and a role wider than read', async () => {
    world.sites.set(SITE_B, []);
    world.sites.get(SITE_A)![0].roles = ['write'];
    expect((await run()).findings.sort()).toEqual([`site ${SITE_A}: holds write, expected read only`, `site ${SITE_B}: chosen but not granted`].sort());
  });

  it('reports a site whose grants it couldn\'t read: an audit that couldn\'t look doesn\'t pass', async () => {
    const chosen = picks(SITE_A, SITE_B, 'fabrikam.sharepoint.com,gone,0000');
    const findings = (await run({ chosen })).findings;
    expect(findings).toHaveLength(1);
    expect(findings[0]).toMatch(/^site fabrikam\.sharepoint\.com,gone,0000: grants could not be read/);
  });

  it('reports anything Exchange holds for either app', async () => {
    const findings = (await run({ exchangeText: exchange({
      servicePrincipals: [{ AppId: IDENTITY, ObjectId: 'x' }],
      roleAssignments: [{ Name: 'Application Mail.Read-x', Role: 'Application Mail.Read' }],
    }) })).findings;
    expect(findings).toEqual([
      `exchange: service principal registered for ${IDENTITY}; none is expected`,
      'exchange: management role assignment Application Mail.Read (Application Mail.Read-x); none is expected',
    ]);
  });

  it('fails without an Exchange inventory, with a stale one, and with one that doesn\'t cover both apps', async () => {
    expect((await run({ exchangeText: undefined })).findings).toEqual(['exchange: not inventoried; run the PowerShell step and pass --exchange']);
    expect((await run({ exchangeText: exchange({ generatedAt: new Date(NOW - 2 * 24 * 3600_000).toISOString() }) })).findings[0]).toMatch(/more than a day old/);
    expect((await run({ exchangeText: exchange({ checkedAppIds: [IDENTITY] }) })).findings).toEqual([`exchange: the inventory doesn't cover ${GRANT_REG}`]);
  });

  it('fails a fresh inventory that only names the apps: missing collections are not empty ones', async () => {
    const text = JSON.stringify({ generatedAt: new Date(NOW - 60_000).toISOString(), checkedAppIds: [IDENTITY, GRANT_REG] });
    const result = await run({ exchangeText: text });
    expect(result.findings).toEqual([
      'exchange: the inventory has no servicePrincipals list; run the PowerShell step again',
      'exchange: the inventory has no roleAssignments list; run the PowerShell step again',
    ]);
  });

  it('fails an inventory whose collections are not lists', async () => {
    for (const value of [null, {}, 'none', 0]) {
      expect((await run({ exchangeText: exchange({ servicePrincipals: value }) })).findings)
        .toEqual(['exchange: the inventory has no servicePrincipals list; run the PowerShell step again']);
      expect((await run({ exchangeText: exchange({ roleAssignments: value }) })).findings)
        .toEqual(['exchange: the inventory has no roleAssignments list; run the PowerShell step again']);
    }
    expect((await run({ exchangeText: exchange({ checkedAppIds: IDENTITY }) })).findings).toEqual([
      'exchange: the inventory has no checkedAppIds list; run the PowerShell step again',
      `exchange: the inventory doesn't cover ${IDENTITY}`,
      `exchange: the inventory doesn't cover ${GRANT_REG}`,
    ]);
  });

  it('fails an inventory with malformed entries, and still reports the well-formed ones', async () => {
    const findings = (await run({ exchangeText: exchange({
      servicePrincipals: [null, 'x', [], { ObjectId: 'x' }, { AppId: IDENTITY }],
      roleAssignments: [{}, { Name: 'n' }, 7],
      checkedAppIds: [IDENTITY, GRANT_REG, 42],
    }) })).findings;
    expect(findings).toEqual([
      'exchange: 1 malformed entry in checkedAppIds; run the PowerShell step again',
      'exchange: 4 malformed entries in servicePrincipals; run the PowerShell step again',
      'exchange: 3 malformed entries in roleAssignments; run the PowerShell step again',
      `exchange: service principal registered for ${IDENTITY}; none is expected`,
    ]);
  });

  it('fails an inventory that is JSON but not an object', async () => {
    for (const text of ['null', '[]']) {
      expect((await run({ exchangeText: text })).findings).toContain('exchange: the inventory has no servicePrincipals list; run the PowerShell step again');
    }
  });

  it('reports a grant registration with more than delegated Mail.Read', async () => {
    world.delegated.set(GRANT_REG_SP, [{ resourceId: GRAPH_SP, scope: 'openid offline_access Mail.Read Mail.Send' }]);
    world.appRoles.set(GRANT_REG_SP, [{ id: 'g1', resourceId: GRAPH_SP, appRoleId: MAIL_READ_ALL, resourceDisplayName: 'Microsoft Graph' }]);
    expect((await run()).findings.sort()).toEqual([
      'grant registration: extra delegated permission Mail.Send',
      'grant registration: extra permission Microsoft Graph Mail.Read',
    ].sort());
  });

  it('only reads', async () => {
    await run();
    expect(world.requests.every((r) => r.method === 'GET')).toBe(true);
  });
});

describe('grant, remove and remove-all', () => {
  it('grant refuses a site that isn\'t on the chosen list, before any request', async () => {
    await expect(script.grant(graph(), { identity: IDENTITY, site: SITE_C, chosen: picks(SITE_A, SITE_B) })).rejects.toThrow(/not on the chosen list/);
    expect(world.requests).toEqual([]);
  });

  it('grant refuses a site whose pick has expired, before any request', async () => {
    world.sites.set(SITE_A, []);
    const chosen = [{ siteId: SITE_A, expiresAt: NOW - 1000 }];
    await expect(script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen, now: NOW })).rejects.toThrow(/pick expired at .*choose it again/);
    expect(world.requests).toEqual([]);
  });

  it('grant gives the read role and nothing more', async () => {
    world.sites.set(SITE_A, []);
    expect(await script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen: picks(SITE_A) })).toEqual(['granted read']);
    const post = world.requests.find((r) => r.method === 'POST')!;
    expect(post.body).toEqual({ roles: ['read'], grantedToIdentities: [{ application: { id: IDENTITY, displayName: 'mcp-sync' } }] });
    expect(await script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen: picks(SITE_A) })).toEqual(['already granted read']);
  });

  it('grant refuses a read held beside a write or wider grant, and grants nothing', async () => {
    for (const other of [['write'], ['owner'], ['fullcontrol'], ['read', 'write']]) {
      reset();
      world.sites.set(SITE_A, [{ id: 'p-r', roles: ['read'], appId: IDENTITY }, { id: 'p-w', roles: other, appId: IDENTITY }]);
      await expect(script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen: picks(SITE_A) })).rejects.toThrow(/role other than read/);
      expect(world.requests.some((r) => r.method !== 'GET')).toBe(false);
    }
  });

  it('grant refuses a single permission that carries read and a wider role, and two read grants', async () => {
    world.sites.set(SITE_A, [{ id: 'p-rw', roles: ['read', 'write'], appId: IDENTITY }]);
    await expect(script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen: picks(SITE_A) })).rejects.toThrow(/role other than read/);
    world.sites.set(SITE_A, [{ id: 'p-r1', roles: ['read'], appId: IDENTITY }, { id: 'p-r2', roles: ['read'], appId: IDENTITY }]);
    await expect(script.grant(graph(), { identity: IDENTITY, site: SITE_A, chosen: picks(SITE_A) })).rejects.toThrow(/role other than read/);
    expect(world.requests.some((r) => r.method !== 'GET')).toBe(false);
  });

  it('remove takes the identity off one site and leaves other apps\' grants', async () => {
    await script.remove(graph(), { identity: IDENTITY, site: SITE_A });
    expect(world.sites.get(SITE_A)!.map((p) => p.appId)).toEqual([OTHER_APP]);
    expect(world.sites.get(SITE_B)!.map((p) => p.appId)).toEqual([IDENTITY]);
  });

  it('remove-all takes the identity off every site', async () => {
    await script.removeAll(graph(), { identity: IDENTITY });
    for (const perms of world.sites.values()) expect(perms.some((p) => p.appId === IDENTITY)).toBe(false);
    expect(world.sites.get(SITE_C)!.map((p) => p.appId)).toEqual([OTHER_APP]);
  });

  it('assign-role puts Sites.Selected on, and takes it off and back on as the alert test event', async () => {
    world.appRoles.set(IDENTITY_SP, []);
    expect(await script.assignRole(graph(), { identity: IDENTITY })).toEqual(['Sites.Selected assigned']);
    expect(await script.assignRole(graph(), { identity: IDENTITY })).toEqual(['Sites.Selected taken off and put back (the Entra alert rule should fire)']);
    expect(world.appRoles.get(IDENTITY_SP)!.map((a) => a.appRoleId)).toEqual([SITES_SELECTED]);
  });
});

describe('Graph collections are read in full or not at all', () => {
  const G = 'https://graph.microsoft.com/v1.0';
  const getAll = (path: string) => (graph() as { getAll: (p: string) => Promise<unknown[]> }).getAll(path);
  /** Pages of `/things` by `$skiptoken` ('' for the first). */
  function pages(map: Record<string, unknown>): void {
    world.intercept = (path, u) => (path === '/things' ? reply(200, map[u.searchParams.get('$skiptoken') ?? '']) : undefined);
  }
  const link = (t: string) => `${G}/things?$skiptoken=${t}`;

  it('follows every next link to the end', async () => {
    pages({ '': { value: [{ id: 1 }], '@odata.nextLink': link('2') }, '2': { value: [{ id: 2 }], '@odata.nextLink': link('3') }, '3': { value: [{ id: 3 }] } });
    expect(await getAll('/things')).toEqual([{ id: 1 }, { id: 2 }, { id: 3 }]);
  });

  it.each([
    ['a page without a value list', { '': { '@odata.context': 'x' } }, /no value list/],
    ['a later page without a value list', { '': { value: [], '@odata.nextLink': link('2') }, '2': {} }, /page 2 has no value list/],
    ['a value that is not a list', { '': { value: { id: 1 } } }, /no value list/],
    ['a row that is not a record', { '': { value: [{ id: 1 }, null] } }, /isn't a record/],
    ['a next link that is not a string', { '': { value: [], '@odata.nextLink': 7 } }, /isn't Graph v1\.0/],
    ['a next link off Graph v1.0', { '': { value: [], '@odata.nextLink': 'https://graph.microsoft.com/beta/things?$skiptoken=2' } }, /isn't Graph v1\.0/],
    ['a next link that leaves the collection', { '': { value: [], '@odata.nextLink': `${G}/other?$skiptoken=2` } }, /leaves the collection/],
    ['a next link that repeats a page', { '': { value: [], '@odata.nextLink': link('2') }, '2': { value: [], '@odata.nextLink': link('2') } }, /repeats a page/],
  ])('throws on %s', async (_name, map, message) => {
    pages(map);
    await expect(getAll('/things')).rejects.toThrow(message);
  });

  it('throws when it runs out of pages, rather than return what it has', async () => {
    world.intercept = (path, u) => {
      if (path !== '/things') return undefined;
      const n = Number(u.searchParams.get('$skiptoken') ?? '0');
      return reply(200, { value: [{ id: n }], '@odata.nextLink': link(String(n + 1)) });
    };
    await expect(getAll('/things')).rejects.toThrow(/still paging after 1000 pages/);
    expect(world.requests).toHaveLength(1000);
  });

  it('audit fails when the site list can\'t be read in full', async () => {
    world.intercept = (path, u) => (path === '/sites' && u.searchParams.get('search') === '*' ? reply(200, { '@odata.context': 'x' }) : undefined);
    await expect(run()).rejects.toThrow(/no value list/);
  });

  it('audit reports a site whose grants can\'t be read in full', async () => {
    world.intercept = (path) => (path === `/sites/${SITE_C}/permissions` ? reply(200, { value: [], '@odata.nextLink': `${G}/sites/${SITE_C}/permissions` }) : undefined);
    const findings = (await run()).findings;
    expect(findings).toHaveLength(1);
    expect(findings[0]).toMatch(new RegExp(`^site ${SITE_C.replace(/[.,]/g, '\\$&')}: grants could not be read .*next link`));
  });

  it('audit and remove-all reach a site listed on a later page', async () => {
    world.intercept = (path, u) => {
      if (path !== '/sites' || u.searchParams.get('search') !== '*') return undefined;
      if (u.searchParams.get('$skiptoken') === '2') return reply(200, { value: [{ id: SITE_C }] });
      return reply(200, { value: [{ id: SITE_A }, { id: SITE_B }], '@odata.nextLink': `${G}/sites?search=*&$skiptoken=2` });
    };
    world.sites.get(SITE_C)!.push({ id: 'p-c2', roles: ['read'], appId: IDENTITY });
    expect((await run()).findings).toEqual([`extra site ${SITE_C}: granted but not chosen`]);
    const lines = await script.removeAll(graph(), { identity: IDENTITY });
    expect(lines.at(-1)).toBe('done');
    expect(world.sites.get(SITE_C)!.map((p) => p.appId)).toEqual([OTHER_APP]);
  });

  it('remove-all doesn\'t say done when the site list can\'t be read in full', async () => {
    world.intercept = (path, u) => (path === '/sites' && u.searchParams.get('search') === '*'
      ? reply(200, { value: [{ id: SITE_A }], '@odata.nextLink': `${G}/sites?search=*&$skiptoken=2` })
      : undefined);
    await expect(script.removeAll(graph(), { identity: IDENTITY })).rejects.toThrow(/repeats a page/);
  });

  it('remove-all reports a site whose grants can\'t be read in full, and doesn\'t say done', async () => {
    world.intercept = (path) => (path === `/sites/${SITE_B}/permissions` ? reply(200, { value: 'none' }) : undefined);
    const lines = await script.removeAll(graph(), { identity: IDENTITY });
    expect(lines).toContain(`${SITE_B}: could not be checked (GET /sites/${encodeURIComponent(SITE_B)}/permissions: page 1 has no value list; the collection can't be read in full)`);
    expect(lines.at(-1)).toMatch(/1 site\(s\) could not be checked/);
  });
});

describe('a present next link must lead somewhere', () => {
  const G = 'https://graph.microsoft.com/v1.0';
  const getAll = (path: string) => (graph() as { getAll: (p: string) => Promise<unknown[]> }).getAll(path);
  const link = (t: string) => `${G}/things?$skiptoken=${t}`;
  function pages(map: Record<string, unknown>): void {
    world.intercept = (path, u) => (path === '/things' ? reply(200, map[u.searchParams.get('$skiptoken') ?? '']) : undefined);
  }
  /** The site listing answers with `body` on its first page. */
  function listing(body: unknown): void {
    world.intercept = (path, u) => (path === '/sites' && u.searchParams.get('search') === '*' ? reply(200, body) : undefined);
  }

  it.each([['empty', ''], ['whitespace-only', '  \t ']])('refuses a %s next link, first page or later', async (_name, blank) => {
    pages({ '': { value: [{ id: 1 }], '@odata.nextLink': blank } });
    await expect(getAll('/things')).rejects.toThrow(/page 1 has a next link that isn't Graph v1\.0/);
    pages({ '': { value: [{ id: 1 }], '@odata.nextLink': link('2') }, '2': { value: [{ id: 2 }], '@odata.nextLink': blank } });
    await expect(getAll('/things')).rejects.toThrow(/page 2 has a next link that isn't Graph v1\.0/);
  });

  it('ends the list on a null next link', async () => {
    pages({ '': { value: [{ id: 1 }], '@odata.nextLink': link('2') }, '2': { value: [{ id: 2 }], '@odata.nextLink': null } });
    expect(await getAll('/things')).toEqual([{ id: 1 }, { id: 2 }]);
  });

  it('reads exactly the page budget when the last page ends the list', async () => {
    world.intercept = (path, u) => {
      if (path !== '/things') return undefined;
      const n = Number(u.searchParams.get('$skiptoken') ?? '0');
      return reply(200, n === 999 ? { value: [{ id: n }] } : { value: [], '@odata.nextLink': link(String(n + 1)) });
    };
    expect(await getAll('/things')).toEqual([{ id: 999 }]);
    expect(world.requests).toHaveLength(1000);
  });

  it('the audit fails, never passes, on a site listing with an empty next link', async () => {
    listing({ value: [{ id: SITE_A }, { id: SITE_B }], '@odata.nextLink': '' });
    await expect(run()).rejects.toThrow(script.ScriptError);
  });

  it('remove-all fails, never says done, on a site listing with an empty next link', async () => {
    listing({ value: [{ id: SITE_A }, { id: SITE_B }], '@odata.nextLink': '' });
    await expect(script.removeAll(graph(), { identity: IDENTITY })).rejects.toThrow(script.ScriptError);
  });

  it('the audit reports a site whose permissions carry an empty next link', async () => {
    world.intercept = (path) => (path === `/sites/${SITE_C}/permissions` ? reply(200, { value: [], '@odata.nextLink': '' }) : undefined);
    expect((await run()).findings).toEqual([`site ${SITE_C}: grants could not be read (GET /sites/${encodeURIComponent(SITE_C)}/permissions: page 1 has a next link that isn't Graph v1.0)`]);
  });

  it('remove-all counts a site whose permissions carry an empty next link as not checked', async () => {
    world.intercept = (path) => (path === `/sites/${SITE_B}/permissions` ? reply(200, { value: [], '@odata.nextLink': '' }) : undefined);
    const lines = await script.removeAll(graph(), { identity: IDENTITY });
    expect(lines).not.toContain('done');
    expect(lines.at(-1)).toMatch(/^1 site\(s\) could not be checked/);
  });

  it('from the command line, an empty next link on the site listing prints neither verdict', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'site-identity-'));
    const chosenPath = join(dir, 'chosen.json');
    writeFileSync(chosenPath, JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: null }, { siteId: SITE_B, expiresAt: null }] }));
    const exchangePath = join(dir, 'exchange.json');
    writeFileSync(exchangePath, exchange());
    listing({ value: [{ id: SITE_A }, { id: SITE_B }], '@odata.nextLink': '' });
    const lines: string[] = [];
    const env = { M365_ADMIN_GRAPH_TOKEN: TOKEN };
    await expect(script.main(['audit', '--identity', IDENTITY, '--chosen', chosenPath, '--exchange', exchangePath, '--grant-registration', GRANT_REG], env, fakeFetch, (l) => lines.push(l))).rejects.toThrow(/isn't Graph v1\.0/);
    await expect(script.main(['remove-all', '--identity', IDENTITY], env, fakeFetch, (l) => lines.push(l))).rejects.toThrow(/isn't Graph v1\.0/);
    expect(lines).not.toContain('audit passed');
    expect(lines).not.toContain('done');
  });
});

describe('the command line', () => {
  it('reads the search index console\'s administrator view with each pick\'s lifetime', () => {
    const expiresAt = '2027-01-19T12:00:00.000Z';
    const site = { reminderAt: null, lastSuccess: null, lastError: null, coverage: null, firstPass: null, indexLoading: false };
    // Typed as the console's own view (consoleService.adminView), so a change to its shape fails here.
    const sites: AdminView['sites'] = [
      { siteId: SITE_A, name: 'A', lifetime: '30d', expiresAt, expired: false, ...site },
      { siteId: SITE_B, name: 'B', lifetime: 'always', expiresAt: null, expired: false, ...site },
    ];
    const body = { indexAvailable: true, mailboxes: [], sites, pickable: [], signals: [], clears: [] };
    const rows = [{ siteId: SITE_A, expiresAt: Date.parse(expiresAt) }, { siteId: SITE_B, expiresAt: null }];
    expect(script.parseChosen(JSON.stringify(body))).toEqual(rows);
    expect(script.parseChosen(JSON.stringify(body.sites))).toEqual(rows);
  });

  it('refuses a chosen list that drops a pick\'s lifetime', () => {
    expect(() => script.parseChosen(JSON.stringify([SITE_A]))).toThrow(/no siteId/);
    expect(() => script.parseChosen(`${SITE_A}\n${SITE_B}\n`)).toThrow(/administrator view/);
    expect(() => script.parseChosen(JSON.stringify({ sites: [{ siteId: SITE_A }] }))).toThrow(/has no expiresAt/);
    expect(() => script.parseChosen(JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: 'soon' }] }))).toThrow(/isn't a time/);
    expect(() => script.parseChosen(JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: 1 }] }))).toThrow(/isn't a time/);
    expect(() => script.parseChosen(JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: null }, { siteId: SITE_A, expiresAt: null }] }))).toThrow(/listed twice/);
  });

  it('grant from the command line refuses an expired pick in the console\'s JSON', async () => {
    world.sites.set(SITE_A, []);
    const dir = mkdtempSync(join(tmpdir(), 'site-identity-'));
    writeFileSync(join(dir, 'chosen.json'), JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: new Date(Date.now() - 60_000).toISOString() }] }));
    await expect(script.main(
      ['grant', '--identity', IDENTITY, '--site', SITE_A, '--chosen', join(dir, 'chosen.json')],
      { M365_ADMIN_GRAPH_TOKEN: TOKEN },
      fakeFetch,
      () => undefined,
    )).rejects.toThrow(/pick expired/);
    expect(world.requests).toEqual([]);
  });

  it('exits 1 on a difference, never prints the token, and sends it only to Graph', async () => {
    world.sites.get(SITE_C)!.push({ id: 'p-c2', roles: ['read'], appId: IDENTITY });
    const dir = mkdtempSync(join(tmpdir(), 'site-identity-'));
    writeFileSync(join(dir, 'chosen.json'), JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: null }, { siteId: SITE_B, expiresAt: null }] }));
    writeFileSync(join(dir, 'exchange.json'), JSON.stringify({ generatedAt: new Date().toISOString(), checkedAppIds: [IDENTITY], servicePrincipals: [], roleAssignments: [] }));
    const out: string[] = [];
    const code = await script.main(
      ['audit', '--identity', IDENTITY, '--chosen', join(dir, 'chosen.json'), '--exchange', join(dir, 'exchange.json')],
      { M365_ADMIN_GRAPH_TOKEN: TOKEN },
      fakeFetch,
      (l) => out.push(l),
    );
    expect(code).toBe(1);
    expect(out).toContain(`FAIL extra site ${SITE_C}: granted but not chosen`);
    expect(out.join('\n')).not.toContain(TOKEN);
    expect(world.requests.every((r) => r.url.startsWith('https://graph.microsoft.com/v1.0/') && r.auth === `Bearer ${TOKEN}`)).toBe(true);
  });

  it('exits 1 on an Exchange inventory that only names the apps', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'site-identity-'));
    writeFileSync(join(dir, 'chosen.json'), JSON.stringify({ sites: [{ siteId: SITE_A, expiresAt: null }, { siteId: SITE_B, expiresAt: null }] }));
    writeFileSync(join(dir, 'exchange.json'), JSON.stringify({ generatedAt: new Date().toISOString(), checkedAppIds: [IDENTITY] }));
    const out: string[] = [];
    const code = await script.main(
      ['audit', '--identity', IDENTITY, '--chosen', join(dir, 'chosen.json'), '--exchange', join(dir, 'exchange.json')],
      { M365_ADMIN_GRAPH_TOKEN: TOKEN },
      fakeFetch,
      (l) => out.push(l),
    );
    expect(code).toBe(1);
    expect(out).not.toContain('audit passed');
    expect(out).toContain('FAIL exchange: the inventory has no servicePrincipals list; run the PowerShell step again');
    expect(out).toContain('FAIL exchange: the inventory has no roleAssignments list; run the PowerShell step again');
  });

  it('refuses to run without the token in the environment', async () => {
    await expect(script.main(['audit', '--identity', IDENTITY], {}, fakeFetch, () => undefined)).rejects.toThrow(/M365_ADMIN_GRAPH_TOKEN/);
    expect(world.requests).toEqual([]);
  });
});
