import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { withSecurity } from '../../services/securityHeaders.js';
import { logAccess } from '../../services/auditLog.js';
import { withRateLimit } from '../../services/rateLimit.js';
import { authenticateSystem } from '../../services/indexChanges/auth.js';
import type { SystemCredential } from '../../services/indexChanges/systems.js';
import { parseChangeCall, takeChange, viewChange, type ChangeView } from '../../services/indexChanges/changes.js';
import { ChangeRefused, indexChangesEnabled, MAX_BODY_BYTES, type ChangeRefusal } from '../../services/indexChanges/config.js';

/**
 * The webhook other systems call when they change something the index holds
 * (docs/index-changes.md).
 *
 *   POST /api/index/changes               { requestId, action, targets } checks, rebuilds or stops
 *   GET  /api/index/changes/{changeId}    one call, with its counts
 *
 * Only a system's own credential reaches these routes: an Entra app-only
 * token or a signed request (indexChanges/auth.ts). No session, agent key or
 * console cookie is taken, and no other route takes these credentials. Both
 * routes answer 404 unless MCP_INDEX_GRANTS_ENABLED and
 * MCP_INDEX_CHANGES_ENABLED are both on, as if they didn't exist.
 *
 * Both answer anyone, so both sit behind the `index-changes` per-address
 * limiter (rateLimit.ts), one window for the two, counted only while the
 * webhook is on. A refusal is audited only once a credential is proved:
 * `unauthenticated` writes nothing, as for any anonymous request (threat
 * model row 8.2), or anyone could fill the audit table and Log Analytics.
 */

const NOT_FOUND: HttpResponseInit = { status: 404, jsonBody: { error: 'Not found' } };
const NO_STORE = { 'Cache-Control': 'no-store' };

const STATUS = new Map<ChangeRefusal, number>([
  ['unauthenticated', 401],
  ['secret_expired', 401],
  ['replayed', 409],
  ['action_not_allowed', 403],
  ['outside_limits', 403],
  ['invalid_request', 400],
  ['request_id_reused', 409],
  ['rebuild_cap', 429],
  ['not_found', 404],
  ['unavailable', 503],
]);

function refused(err: ChangeRefused): HttpResponseInit {
  return { status: STATUS.get(err.code) ?? 500, jsonBody: { error: err.code, message: err.message }, headers: NO_STORE };
}

/**
 * The answer to a call, by its state. A rebuild or stop succeeds only once
 * the index has written every entry; a rebuild joined to a later slot is
 * 202, which isn't success; anything still waiting for the index, and a
 * check whose asks aren't all kept, is an error the caller retries with the
 * same request id.
 */
function answer(view: ChangeView): HttpResponseInit {
  switch (view.state) {
    case 'rebuild_cap':
      return { status: 429, jsonBody: { error: 'rebuild_cap', ...view }, headers: NO_STORE };
    case 'not_cleared_yet':
    case 'not_queued_yet':
      return { status: 503, jsonBody: { error: view.state, ...view }, headers: { ...NO_STORE, 'Retry-After': '60' } };
    case 'joined':
    case 'queued':
    case 'sent':
      return { status: 202, jsonBody: view, headers: NO_STORE };
    default:
      return { status: 200, jsonBody: view, headers: NO_STORE };
  }
}

async function readBody(request: HttpRequest): Promise<Buffer | null> {
  const declared = Number(request.headers.get('content-length'));
  if (Number.isFinite(declared) && declared > MAX_BODY_BYTES) return null;
  const body = Buffer.from(await request.arrayBuffer());
  return body.length > MAX_BODY_BYTES ? null : body;
}

function pathOf(request: HttpRequest): string {
  return new URL(request.url).pathname;
}

/**
 * Records a refused call once the request has proved a credential, whether
 * the refusal came after authentication or from inside it (an expired
 * secret, a replayed nonce, a nonce that couldn't be kept), `unavailable`
 * included. The row names that system. Before a credential is proved there
 * is no identity to name and nothing is written, `unavailable` included, as
 * for any anonymous request (threat model row 8.2). `unauthenticated` writes
 * nothing even when the signature matched: a stale timestamp is what a
 * captured request looks like when anyone sends it again. Audit writes fail
 * open, so a store that is down still answers the caller.
 */
function auditRefusal(err: ChangeRefused, operation: string, authenticated: SystemCredential | null, resource = 'index changes'): void {
  const system = authenticated ?? err.system;
  if (!system || err.code === 'unauthenticated') return;
  try {
    logAccess({
      tenantId: process.env.AZURE_TENANT_ID ?? '',
      userId: system.systemId,
      userEmail: '',
      operation,
      resource,
      result: 'denied',
      reason: `${err.code}, system ${system.name}`,
      source: 'http',
    });
  } catch {
    // The refusal still goes back to the caller.
  }
}

async function post(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!indexChangesEnabled()) return NOT_FOUND;
  let system: SystemCredential | null = null;
  try {
    const body = await readBody(request);
    if (body === null) return { status: 413, jsonBody: { error: 'invalid_request', message: 'the body is too large' }, headers: NO_STORE };
    ({ system } = await authenticateSystem({ method: 'POST', path: pathOf(request), headers: request.headers, body }));
    let parsed: unknown;
    try {
      parsed = JSON.parse(body.toString('utf8')) as unknown;
    } catch {
      throw new ChangeRefused('invalid_request', 'the body is not JSON');
    }
    return answer(await takeChange(system, parseChangeCall(parsed)));
  } catch (err) {
    if (err instanceof ChangeRefused) {
      auditRefusal(err, 'index.change', system);
      return refused(err);
    }
    context.error('index changes error:', err instanceof Error ? err.message : String(err));
    auditRefusal(new ChangeRefused('unavailable', 'unexpected error'), 'index.change', system);
    return { status: 503, jsonBody: { error: 'unavailable', message: 'the call could not be taken; try again' }, headers: NO_STORE };
  }
}

async function get(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  if (!indexChangesEnabled()) return NOT_FOUND;
  const changeId = request.params.changeId ?? '';
  let system: SystemCredential | null = null;
  try {
    ({ system } = await authenticateSystem({ method: 'GET', path: pathOf(request), headers: request.headers, body: Buffer.alloc(0) }));
    const view = await viewChange(system, changeId);
    logAccess({
      tenantId: process.env.AZURE_TENANT_ID ?? '',
      userId: system.systemId,
      userEmail: '',
      operation: 'index.change_status',
      resource: `change ${changeId}`,
      result: 'allowed',
      reason: `request ${view.requestId}, system ${system.name}`,
      source: 'http',
    });
    return { status: 200, jsonBody: view, headers: NO_STORE };
  } catch (err) {
    const resource = `change ${changeId}`.slice(0, 200);
    if (err instanceof ChangeRefused) {
      auditRefusal(err, 'index.change_status', system, resource);
      return refused(err);
    }
    context.error('index changes error:', err instanceof Error ? err.message : String(err));
    auditRefusal(new ChangeRefused('unavailable', 'unexpected error'), 'index.change_status', system, resource);
    return { status: 503, jsonBody: { error: 'unavailable', message: 'the call could not be read; try again' }, headers: NO_STORE };
  }
}

app.http('indexChanges', { methods: ['POST'], authLevel: 'anonymous', route: 'api/index/changes', handler: withSecurity(withRateLimit('index-changes', post, indexChangesEnabled)) });
app.http('indexChangesStatus', { methods: ['GET'], authLevel: 'anonymous', route: 'api/index/changes/{changeId}', handler: withSecurity(withRateLimit('index-changes', get, indexChangesEnabled)) });
