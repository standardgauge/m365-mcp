import { app, HttpRequest, HttpResponseInit, InvocationContext } from '@azure/functions';
import { authenticateConsoleRequest } from '../../services/authMiddleware.js';
import { withSecurity } from '../../services/securityHeaders.js';
import { resolveFrontendUrl } from '../../services/frontendUrl.js';
import { indexGrantsEnabled } from '../../services/indexGrants/config.js';
import {
  personAgree,
  personClear,
  personClearView,
  personShowScreen,
  personStartConsent,
  personView,
} from '../../services/indexConsole/consoleService.js';
import { jsonBody, NOT_FOUND, refusalResponse } from '../../services/indexConsole/http.js';
import { startIndexConsole } from '../../services/indexConsole/retryLoop.js';

/**
 * A person's own page for the search index (docs/index-console.md).
 *
 *   GET  /api/manage/index/me                     their mailbox: grant, age, coverage, errors, clears, reads today
 *   POST /api/manage/index/me/screen              { kind: 'opt_in' | 'renewal' } shows the opt-in screen
 *   POST /api/manage/index/me/consent             { screenId, lifetime } returns the consent URL
 *   POST /api/manage/index/me/agree               { screenId, code } sends the opt-in and records the grant
 *   POST /api/manage/index/me/clear               { kind: 'stop' | 'rebuild' } clears their mailbox
 *   GET  /api/manage/index/me/clears/{requestId}  one of their clears, with its counts
 *   GET  /api/index/consent/callback               where Entra returns them after consenting
 *
 * Console session only: an agent key or an installed client's session is
 * refused (authenticateConsoleRequest). Every route answers 404 while
 * MCP_INDEX_GRANTS_ENABLED is off, as if it didn't exist.
 */

startIndexConsole();

const NO_STORE = { 'Cache-Control': 'no-store' };

async function handle(request: HttpRequest, context: InvocationContext, run: (auth: NonNullable<Awaited<ReturnType<typeof authenticateConsoleRequest>>>) => Promise<HttpResponseInit>): Promise<HttpResponseInit> {
  if (!indexGrantsEnabled()) return NOT_FOUND;
  try {
    const auth = await authenticateConsoleRequest(request);
    if (!auth) return { status: 401, jsonBody: { error: 'Authentication required' } };
    return await run(auth);
  } catch (err) {
    const refused = refusalResponse(err);
    if (refused) return refused;
    context.error('index console error:', err instanceof Error ? err.message : String(err));
    return { status: 500, jsonBody: { error: 'The index console could not answer' } };
  }
}

async function me(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => ({ status: 200, jsonBody: await personView(auth.session), headers: NO_STORE }));
}

async function screen(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => {
    const body = await jsonBody(request);
    if (body.kind !== 'opt_in' && body.kind !== 'renewal') return { status: 400, jsonBody: { error: 'kind must be opt_in or renewal' } };
    return { status: 200, jsonBody: await personShowScreen(auth.session, body.kind), headers: NO_STORE };
  });
}

async function consent(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => {
    const body = await jsonBody(request);
    if (typeof body.screenId !== 'string') return { status: 400, jsonBody: { error: 'screenId is required' } };
    const result = await personStartConsent(auth.session, body.screenId, body.lifetime);
    return { status: 'held' in result ? 409 : 200, jsonBody: result, headers: NO_STORE };
  });
}

async function agree(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => {
    const body = await jsonBody(request);
    if (typeof body.screenId !== 'string' || typeof body.code !== 'string' || body.code.length > 4096) {
      return { status: 400, jsonBody: { error: 'screenId and code are required' } };
    }
    const result = await personAgree(auth.session, body.screenId, body.code);
    return { status: 200, jsonBody: result, headers: NO_STORE };
  });
}

async function clear(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => {
    const body = await jsonBody(request);
    if (body.kind !== 'stop' && body.kind !== 'rebuild') return { status: 400, jsonBody: { error: 'kind must be stop or rebuild' } };
    return { status: 202, jsonBody: await personClear(auth.session, body.kind), headers: NO_STORE };
  });
}

async function clearStatus(request: HttpRequest, context: InvocationContext): Promise<HttpResponseInit> {
  return handle(request, context, async (auth) => {
    const view = await personClearView(auth.session, request.params.requestId ?? '');
    return view ? { status: 200, jsonBody: view, headers: NO_STORE } : { status: 404, jsonBody: { error: 'No such clear' } };
  });
}

/**
 * Entra sends the person back here after they consent. The redirect carries
 * no console cookie it can be trusted with (it comes from another site), so
 * this route decides nothing: it hands the code and the screen id to the
 * console in the URL fragment, which the browser never sends to a server, and
 * the console posts them to /agree under the person's own console session.
 * The code is single use and bound to the screen's PKCE verifier, which only
 * this server holds.
 */
async function callback(request: HttpRequest): Promise<HttpResponseInit> {
  if (!indexGrantsEnabled()) return NOT_FOUND;
  const q = request.query;
  const fragment = new URLSearchParams();
  const state = q.get('state') ?? '';
  if (/^[A-Za-z0-9_-]{16,64}$/.test(state)) fragment.set('screen', state);
  const code = q.get('code');
  if (code && code.length <= 4096) fragment.set('code', code);
  const error = q.get('error');
  if (error) fragment.set('error', /^[a-z_]{1,64}$/.test(error) ? error : 'consent_failed');
  const base = resolveFrontendUrl().replace(/#.*$/, '');
  return { status: 302, headers: { Location: `${base}#index-consent&${fragment.toString()}`, 'Cache-Control': 'no-store', 'Referrer-Policy': 'no-referrer' } };
}

app.http('indexConsoleMe', { methods: ['GET'], authLevel: 'anonymous', route: 'api/manage/index/me', handler: withSecurity(me) });
app.http('indexConsoleScreen', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/me/screen', handler: withSecurity(screen) });
app.http('indexConsoleConsent', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/me/consent', handler: withSecurity(consent) });
app.http('indexConsoleAgree', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/me/agree', handler: withSecurity(agree) });
app.http('indexConsoleClear', { methods: ['POST'], authLevel: 'anonymous', route: 'api/manage/index/me/clear', handler: withSecurity(clear) });
app.http('indexConsoleClearStatus', { methods: ['GET'], authLevel: 'anonymous', route: 'api/manage/index/me/clears/{requestId}', handler: withSecurity(clearStatus) });
app.http('indexConsentCallback', { methods: ['GET'], authLevel: 'anonymous', route: 'api/index/consent/callback', handler: withSecurity(callback) });
