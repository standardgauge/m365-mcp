import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { authenticateConsoleRequest, authorizeAdmin, ADMIN_REQUIRED } from '../../services/authMiddleware.js';
import { withSecurity } from '../../services/securityHeaders.js';
import { indexGrantsEnabled } from '../../services/indexGrants/config.js';
import {
  adminAgreeSite,
  adminClear,
  adminClearView,
  adminEndAll,
  adminShowSiteScreen,
  adminSuspend,
  adminView,
  parseAdminTarget,
} from '../../services/indexConsole/consoleService.js';
import { jsonBody, NOT_FOUND, refusalResponse } from '../../services/indexConsole/http.js';
import { adminIssueSystem, adminRevokeSystem, adminSystemsView } from '../../services/indexChanges/admin.js';
import { indexChangesEnabled } from '../../services/indexChanges/config.js';

/**
 * The administrator's side of the search index console (docs/index-console.md).
 *
 *   GET  /api/manage/index/admin                     sites, mailboxes (age and error only), signals, clears, the switch
 *   POST /api/manage/index/admin/site-screen         { siteId, kind: 'site_added' | 'renewal' } shows the screen for a site
 *   POST /api/manage/index/admin/sites               { screenId, lifetime, acknowledged: true } adds or renews it
 *   POST /api/manage/index/admin/clear               { target, kind: 'stop' | 'rebuild' } clears a person, a site or the firm
 *   GET  /api/manage/index/admin/clears/{requestId}  one clear, with its counts
 *   POST /api/manage/index/admin/suspend             { suspended: boolean } suspends or resumes the sync copy
 *   POST /api/manage/index/admin/end-all             { confirm: true } ends every grant and every site
 *   GET  /api/manage/index/admin/systems             the webhook's credentials, and partitions the rebuild cap holds
 *   POST /api/manage/index/admin/systems             { name, limits, auth } issues a credential
 *   POST /api/manage/index/admin/systems/{systemId}/revoke   revokes one
 *
 * Global Administrator only, through the console session. Every route
 * answers 404 while MCP_INDEX_GRANTS_ENABLED is off, and the three systems
 * routes also while MCP_INDEX_CHANGES_ENABLED is (docs/index-changes.md).
 */

const NO_STORE = { 'Cache-Control': 'no-store' };

async function handle(
  request: HttpRequest,
  context: InvocationContext,
  operation: string,
  run: (auth: NonNullable<Awaited<ReturnType<typeof authenticateConsoleRequest>>>) => Promise<HttpResponseInit>,
): Promise<HttpResponseInit> {
  if (!indexGrantsEnabled()) return NOT_FOUND;
  try {
    const auth = await authenticateConsoleRequest(request);
    if (!auth) return { status: 401, jsonBody: { error: 'Authentication required' } };
    if (!(await authorizeAdmin(auth, operation, 'tenant'))) return { status: 403, jsonBody: { error: ADMIN_REQUIRED } };
    return await run(auth);
  } catch (err) {
    const refused = refusalResponse(err);
    if (refused) return refused;
    context.error('manageIndex error:', err instanceof Error ? err.message : String(err));
    return { status: 500, jsonBody: { error: 'The index console could not answer' } };
  }
}

async function view(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'admin.index.read', async (auth) => ({ status: 200, jsonBody: await adminView(auth.session), headers: NO_STORE }));
}

async function siteScreen(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'policy.index.site_screen', async (auth) => {
    const body = await jsonBody(request);
    const kind = body.kind === 'renewal' ? 'renewal' : 'site_added';
    return { status: 200, jsonBody: await adminShowSiteScreen(auth.session, body.siteId, kind), headers: NO_STORE };
  });
}

async function sites(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'policy.index.site_add', async (auth) => {
    const body = await jsonBody(request);
    if (typeof body.screenId !== 'string') return { status: 400, jsonBody: { error: 'screenId is required' } };
    return { status: 200, jsonBody: await adminAgreeSite(auth.session, body.screenId, body.lifetime, body.acknowledged), headers: NO_STORE };
  });
}

async function clear(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'policy.index.clear', async (auth) => {
    const body = await jsonBody(request);
    const target = parseAdminTarget(body.target);
    if (!target) return { status: 400, jsonBody: { error: 'target must be a mailbox (owner), a site (site) or the firm' } };
    if (body.kind !== 'stop' && body.kind !== 'rebuild') return { status: 400, jsonBody: { error: 'kind must be stop or rebuild' } };
    return { status: 202, jsonBody: await adminClear(auth.session, target, body.kind), headers: NO_STORE };
  });
}

async function clearStatus(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'admin.index.read', async (auth) => {
    const v = await adminClearView(auth.session, request.params.requestId ?? '');
    return v ? { status: 200, jsonBody: v, headers: NO_STORE } : { status: 404, jsonBody: { error: 'No such clear' } };
  });
}

async function suspend(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'policy.index.suspend', async (auth) => {
    const body = await jsonBody(request);
    if (typeof body.suspended !== 'boolean') return { status: 400, jsonBody: { error: 'suspended must be true or false' } };
    await adminSuspend(auth.session, body.suspended);
    return { status: 200, jsonBody: { ok: true, suspended: body.suspended } };
  });
}

async function endAll(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, 'policy.index.end_all', async (auth) => {
    const body = await jsonBody(request);
    if (body.confirm !== true) return { status: 400, jsonBody: { error: 'Body must be { "confirm": true }' } };
    return { status: 202, jsonBody: await adminEndAll(auth.session), headers: NO_STORE };
  });
}

async function systems(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!indexChangesEnabled()) return NOT_FOUND;
  return handle(request, context, 'admin.index.read', async (auth) => ({ status: 200, jsonBody: await adminSystemsView(auth.session), headers: NO_STORE }));
}

async function issue(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!indexChangesEnabled()) return NOT_FOUND;
  return handle(request, context, 'policy.index.system_issue', async (auth) => {
    const issued = await adminIssueSystem(auth.session, await jsonBody(request));
    if (!issued) {
      return { status: 400, jsonBody: { error: 'A credential needs a name, actions, mailboxes (any or a list) and sites, and either an Entra object id not already issued or a secret of 1 to 365 days' } };
    }
    return { status: 201, jsonBody: issued, headers: NO_STORE };
  });
}

async function revoke(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!indexChangesEnabled()) return NOT_FOUND;
  return handle(request, context, 'policy.index.system_revoke', async (auth) => {
    const ok = await adminRevokeSystem(auth.session, request.params.systemId ?? '');
    return ok ? { status: 200, jsonBody: { ok: true } } : { status: 404, jsonBody: { error: 'No such credential' } };
  });
}

app.http('manageIndex', { methods: ['GET'], authLevel: 'anonymous', route: 'api/manage/index/admin', handler: withSecurity(view) });
app.http('manageIndexSiteScreen', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/site-screen', handler: withSecurity(siteScreen) });
app.http('manageIndexSites', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/sites', handler: withSecurity(sites) });
app.http('manageIndexClear', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/clear', handler: withSecurity(clear) });
app.http('manageIndexClearStatus', { methods: ['GET'], authLevel: 'anonymous', route: 'api/manage/index/admin/clears/{requestId}', handler: withSecurity(clearStatus) });
app.http('manageIndexSuspend', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/suspend', handler: withSecurity(suspend) });
app.http('manageIndexEndAll', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/end-all', handler: withSecurity(endAll) });
app.http('manageIndexSystems', { methods: ['GET'], authLevel: 'anonymous', route: 'api/manage/index/admin/systems', handler: withSecurity(systems) });
app.http('manageIndexSystemIssue', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/systems', handler: withSecurity(issue) });
app.http('manageIndexSystemRevoke', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/admin/systems/{systemId}/revoke', handler: withSecurity(revoke) });
