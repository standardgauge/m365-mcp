import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { confirmSettings, getSettingsIntegrity } from '../../services/settingsIntegrity.js';
import { getTenantId } from '../../services/tokenCache.js';
import { authenticateConsoleRequest, authorizeAdmin } from '../../services/authMiddleware.js';
import { auditActor, auditSnapshot, logAccess } from '../../services/auditLog.js';
import { withSecurity } from '../../services/securityHeaders.js';

/**
 * Admin endpoint for settings integrity (services/settingsIntegrity.ts).
 *
 * GET  /api/manage/settings-integrity
 *   Returns { status: 'ok' | 'missing', missing: [{ id, table, label }], configuredAt, confirmedBy }.
 *   While status is 'missing', every Microsoft 365 call for the tenant is refused.
 *
 * POST /api/manage/settings-integrity
 *   Body: { confirm: true }
 *   The administrator has restored the settings, or accepts that the lost
 *   ones stay empty. Every row still missing is written with its default value
 *   and calls are allowed again. Audited with the rows that were missing.
 *
 * Global Administrator only, for both. Not behind the policy wrapper, so it
 * keeps working while the refusal is on.
 */
async function manageSettingsIntegrity(
  request: HttpRequest,
  context: InvocationContext,
): Promise<HttpResponseInit> {
  try {
    const auth = await authenticateConsoleRequest(request);
    if (!auth) {
      return { status: 401, jsonBody: { error: 'Authentication required' } };
    }

    const isAdmin = await authorizeAdmin(
      auth,
      request.method === 'GET' ? 'admin.settings_integrity.read' : 'policy.settings.confirm',
    );
    if (!isAdmin) {
      return { status: 403, jsonBody: { error: 'Global Administrator role required' } };
    }

    const tenantId = await getTenantId(auth.userId);

    if (request.method === 'GET') {
      const integrity = await getSettingsIntegrity(tenantId);
      return { status: 200, jsonBody: integrity, headers: { 'Cache-Control': 'no-store' } };
    }

    const body = (await request.json().catch(() => ({}))) as { confirm?: unknown };
    if (body.confirm !== true) {
      return { status: 400, jsonBody: { error: 'Body must be { "confirm": true }' } };
    }

    const result = await confirmSettings(tenantId, auth.userId);
    logAccess({
      ...auditActor(auth.session),
      operation: 'policy.settings.confirm',
      resource: 'tenant',
      result: 'allowed',
      source: 'http',
      before: auditSnapshot({ missing: result.missing.map((m) => m.id) }),
      after: auditSnapshot({ missing: [] }),
    });
    console.log(
      `[audit] settings-confirmed admin=${auth.userId} tenant=${tenantId} restoredDefaults=${result.missing.map((m) => m.id).join(',') || 'none'}`,
    );
    return { status: 200, jsonBody: result };
  } catch (err: unknown) {
    const message = err instanceof Error ? err.message : String(err);
    context.error('manageSettingsIntegrity error:', message);
    return { status: 500, jsonBody: { error: 'Settings could not be read or written' } };
  }
}

app.http('manageSettingsIntegrity', {
  methods: ['GET', 'POST'],
  authLevel: 'anonymous',
  route: 'api/manage/settings-integrity',
  handler: withSecurity(manageSettingsIntegrity),
});
