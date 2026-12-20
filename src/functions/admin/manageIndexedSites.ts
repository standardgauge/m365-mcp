import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { CHOSEN_SITE_NOTICE, chooseSite, listChosenSites, removeChosenSite } from '../../services/siteIndex/chosenSites.js';
import { siteIndexEnabled, SiteRefused } from '../../services/siteIndex/config.js';
import { GRANT_LIFETIMES, DEFAULT_GRANT_LIFETIME } from '../../services/indexGrants/config.js';
import { getTenantId } from '../../services/tokenCache.js';
import { authenticateConsoleRequest, authorizeAdmin } from '../../services/authMiddleware.js';
import { auditActor, auditSnapshot, logAccess } from '../../services/auditLog.js';
import { withSecurity } from '../../services/securityHeaders.js';

/**
 * The chosen sites for the retrieval index (docs/index-sites.md). With chosen
 * sites off this answers 404, the same as a route that doesn't exist, and the
 * console shows nothing for it.
 *
 * Picking a site needs a Global Administrator and the confirmation that
 * everything in the site will be indexed. It grants nothing: the identity
 * reads a site only once an administrator also grants it with their own
 * sign-in (docs/site-identity-script.md).
 */
async function manageIndexedSites(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!siteIndexEnabled()) return { status: 404 };
  try {
    const auth = await authenticateConsoleRequest(request);
    if (!auth) return { status: 401, jsonBody: { error: 'Authentication required' } };
    const operation = request.method === 'GET' ? 'policy.indexed_sites.read' : 'policy.indexed_sites.set';
    const isAdmin = await authorizeAdmin(auth, operation, 'tenant');
    if (!isAdmin) return { status: 403, jsonBody: { error: 'Global Administrator role required' } };
    const tenantId = await getTenantId(auth.userId);

    if (request.method === 'GET') {
      const sites = await listChosenSites(tenantId);
      return { status: 200, jsonBody: { enabled: true, notice: CHOSEN_SITE_NOTICE, lifetimes: GRANT_LIFETIMES, defaultLifetime: DEFAULT_GRANT_LIFETIME, sites } };
    }

    if (request.method === 'DELETE') {
      const siteId = request.query.get('siteId') ?? '';
      if (!siteId) return { status: 400, jsonBody: { error: 'Missing siteId' } };
      const removed = await removeChosenSite(siteId, tenantId);
      logAccess({ ...auditActor(auth.session), operation, resource: `site:${siteId}`, result: 'allowed', reason: 'removed from the chosen list', source: 'http' });
      return { status: 200, jsonBody: { ok: true, removed } };
    }

    const body = (await request.json().catch(() => ({}))) as { siteId?: unknown; lifetime?: unknown; acknowledgeEverythingIndexed?: unknown };
    const site = await chooseSite({
      tenantId,
      siteId: typeof body.siteId === 'string' ? body.siteId : '',
      lifetime: body.lifetime,
      acknowledged: body.acknowledgeEverythingIndexed,
      chosenBy: auth.session.email ?? auth.userId,
    });
    logAccess({ ...auditActor(auth.session), operation, resource: `site:${site.siteId}`, result: 'allowed', reason: 'chosen for the index; everything in it is indexed', source: 'http', after: auditSnapshot(site) });
    return { status: 200, jsonBody: { ok: true, site } };
  } catch (err: unknown) {
    if (err instanceof SiteRefused) {
      const status = err.reason === 'record-unavailable' ? 503 : 400;
      return { status, jsonBody: { error: err.message, reason: err.reason } };
    }
    const message = err instanceof Error ? err.message : String(err);
    context.error('manageIndexedSites error:', message);
    return { status: 500, jsonBody: { error: 'The chosen sites could not be changed' } };
  }
}

app.http('manageIndexedSites', {
  methods: ['GET', 'POST', 'DELETE'],
  authLevel: 'anonymous',
  route: 'api/manage/indexed-sites',
  handler: withSecurity(manageIndexedSites),
});
