import { GrantRefused, grantRegistration, indexGrantsEnabled, GRANT_REDIRECT_URI_ENV, type GrantRegistration } from './config.js';

/**
 * The separate app registration a grant is issued to.
 *
 * It carries delegated `Mail.Read` and nothing else, so a token issued to it
 * can read the person's mail and can't send, write, move or delete, whatever
 * code holds it. That limit is Entra's, not this server's. This module adds a
 * second check of its own: every token response is refused unless the scopes
 * it names are `Mail.Read` plus the sign-in scopes, so a registration that has
 * been consented more than it should fails closed instead of being used.
 *
 * Tokens are requested from Entra's v2 token endpoint directly rather than
 * through MSAL, so no MSAL cache is shared with the registration people sign
 * in through, and the refresh token is in this module's hands to store in the
 * grant store (grantStore.ts) and nowhere else.
 */

const GRAPH = 'https://graph.microsoft.com/';
/** The scope requested for a grant. offline_access returns the refresh token. */
export const GRANT_SCOPE = `openid offline_access ${GRAPH}Mail.Read`;
/** What a token for a grant may carry, lower-cased, without the Graph prefix. */
const ALLOWED_SCOPES: ReadonlySet<string> = new Set(['mail.read', 'openid', 'profile', 'email', 'offline_access']);

type TokenFetch = (url: string, body: URLSearchParams) => Promise<{ status: number; json: unknown }>;

const defaultFetch: TokenFetch = async (url, body) => {
  const res = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/x-www-form-urlencoded' }, body, signal: AbortSignal.timeout(15_000) });
  let json: unknown = null;
  try {
    json = await res.json();
  } catch {
    json = null;
  }
  return { status: res.status, json };
};

let tokenFetch: TokenFetch = defaultFetch;

/** Test hook: answer token requests from `fn`. No argument restores the network. */
export function setGrantTokenFetchForTests(fn?: TokenFetch): void {
  tokenFetch = fn ?? defaultFetch;
}

function tokenUrl(reg: GrantRegistration): string {
  return `https://login.microsoftonline.com/${encodeURIComponent(reg.tenantId)}/oauth2/v2.0/token`;
}

function redirectUri(env: NodeJS.ProcessEnv = process.env): string {
  // eslint-disable-next-line security/detect-object-injection -- constant name
  const uri = (env[GRANT_REDIRECT_URI_ENV] ?? '').trim();
  let parsed: URL | null = null;
  try {
    parsed = new URL(uri);
  } catch {
    parsed = null;
  }
  // https, or http on localhost for local development, as Entra itself allows.
  const ok = parsed !== null && (parsed.protocol === 'https:' || (parsed.protocol === 'http:' && parsed.hostname === 'localhost'));
  if (!ok) throw new GrantRefused('misconfigured', `${GRANT_REDIRECT_URI_ENV} must be an https URL`);
  return uri;
}

/**
 * Refuse a token response that names any scope but `Mail.Read` and the
 * sign-in scopes, or doesn't name `Mail.Read`. Returns the scopes as given.
 */
export function checkGrantScopes(scope: unknown): string[] {
  const scopes = typeof scope === 'string' ? scope.split(/\s+/).filter(Boolean) : [];
  const normalised = scopes.map((s) => (s.toLowerCase().startsWith(GRAPH) ? s.slice(GRAPH.length) : s).toLowerCase());
  const extra = normalised.filter((s) => !ALLOWED_SCOPES.has(s));
  if (extra.length) {
    console.error(`[indexGrants] ALERT grant registration issued more than Mail.Read: ${extra.join(' ')}`);
    throw new GrantRefused('scope-refused', 'the grant registration issued a token with more than Mail.Read');
  }
  if (!normalised.includes('mail.read')) throw new GrantRefused('scope-refused', 'the token does not carry Mail.Read');
  return scopes;
}

/** The authorization URL the console sends a person to, to consent to the grant registration. */
export function grantConsentUrl(opts: { state: string; codeChallenge: string; loginHint?: string }): string {
  if (!indexGrantsEnabled()) throw new GrantRefused('disabled', 'index grants are off on this instance');
  if (!/^[A-Za-z0-9_-]{16,256}$/.test(opts.state)) throw new Error('state must be 16 to 256 URL-safe characters');
  if (!/^[A-Za-z0-9_-]{43}$/.test(opts.codeChallenge)) throw new Error('codeChallenge must be an S256 challenge');
  const reg = grantRegistration();
  const url = new URL(`https://login.microsoftonline.com/${encodeURIComponent(reg.tenantId)}/oauth2/v2.0/authorize`);
  url.searchParams.set('client_id', reg.clientId);
  url.searchParams.set('response_type', 'code');
  url.searchParams.set('redirect_uri', redirectUri());
  url.searchParams.set('response_mode', 'query');
  url.searchParams.set('scope', GRANT_SCOPE);
  url.searchParams.set('state', opts.state);
  url.searchParams.set('code_challenge', opts.codeChallenge);
  url.searchParams.set('code_challenge_method', 'S256');
  if (opts.loginHint) url.searchParams.set('login_hint', opts.loginHint);
  return url.toString();
}

/** A consent this module redeemed and checked. Only it can make one; grantStore.createGrant takes nothing else. */
export interface RedeemedConsent {
  readonly tenantId: string;
  readonly ownerId: string;
  readonly scopes: readonly string[];
}

const issued = new WeakMap<RedeemedConsent, string>();

/** The refresh token behind a consent, for the grant store only. Null for anything this module didn't issue. */
export function consentRefreshToken(consent: RedeemedConsent): string | null {
  return issued.get(consent) ?? null;
}

function claims(idToken: unknown): { oid?: unknown; tid?: unknown } {
  if (typeof idToken !== 'string') return {};
  const part = idToken.split('.')[1];
  if (!part) return {};
  try {
    return JSON.parse(Buffer.from(part, 'base64url').toString('utf8')) as { oid?: unknown; tid?: unknown };
  } catch {
    return {};
  }
}

function tokenError(status: number, json: unknown): GrantRefused {
  const code = (json as { error?: unknown } | null)?.error;
  // invalid_grant covers a revoked, expired or reused refresh token, a reset
  // password, and a disabled or deleted account; interaction_required covers
  // consent or Conditional Access the person has to answer. Either way the
  // grant can't be used again without the person.
  if (status === 400 && (code === 'invalid_grant' || code === 'interaction_required' || code === 'consent_required' || code === 'unauthorized_client')) {
    return new GrantRefused('refresh-refused', `Entra refused the grant (${String(code)})`);
  }
  if (status === 400 || status === 401) return new GrantRefused('misconfigured', `Entra refused the grant registration's request (${String(code ?? status)})`);
  return new GrantRefused('try-again', `Entra answered ${status}`);
}

async function post(reg: GrantRegistration, body: URLSearchParams): Promise<Record<string, unknown>> {
  let res: { status: number; json: unknown };
  try {
    res = await tokenFetch(tokenUrl(reg), body);
  } catch (err) {
    throw new GrantRefused('try-again', `Entra could not be reached: ${err instanceof Error ? err.message : String(err)}`);
  }
  if (res.status !== 200 || !res.json || typeof res.json !== 'object') throw tokenError(res.status, res.json);
  return res.json as Record<string, unknown>;
}

/**
 * Redeem the code the consent redirect returned, and check that the person who
 * consented is the person opting in: the ID token's object id and tenant must
 * be theirs. The code was redeemed over TLS with this registration's secret
 * and PKCE verifier, so the ID token came straight from Entra.
 */
export async function redeemGrantConsent(opts: { code: string; codeVerifier: string; expect: { tenantId: string; userId: string } }): Promise<RedeemedConsent> {
  if (!indexGrantsEnabled()) throw new GrantRefused('disabled', 'index grants are off on this instance');
  const reg = grantRegistration();
  const json = await post(reg, new URLSearchParams({
    client_id: reg.clientId,
    client_secret: reg.clientSecret,
    grant_type: 'authorization_code',
    code: opts.code,
    code_verifier: opts.codeVerifier,
    redirect_uri: redirectUri(),
    scope: GRANT_SCOPE,
  }));
  const scopes = checkGrantScopes(json.scope);
  const c = claims(json.id_token);
  if (c.oid !== opts.expect.userId || c.tid !== opts.expect.tenantId) {
    throw new GrantRefused('identity-mismatch', 'consent was given by someone other than the person opting in');
  }
  if (typeof json.refresh_token !== 'string' || !json.refresh_token) throw new GrantRefused('misconfigured', 'Entra returned no refresh token; offline_access was not granted');
  const consent: RedeemedConsent = Object.freeze({ tenantId: opts.expect.tenantId, ownerId: opts.expect.userId, scopes: Object.freeze([...scopes]) });
  issued.set(consent, json.refresh_token);
  return consent;
}

export interface RefreshedGrant {
  accessToken: string;
  /** The refresh token to keep: Entra's new one when it rotated it, else the one used. */
  refreshToken: string;
  scopes: string[];
}

/** Redeem a grant's refresh token for a `Mail.Read` access token. */
export async function refreshGrantToken(refreshToken: string): Promise<RefreshedGrant> {
  const reg = grantRegistration();
  const json = await post(reg, new URLSearchParams({
    client_id: reg.clientId,
    client_secret: reg.clientSecret,
    grant_type: 'refresh_token',
    refresh_token: refreshToken,
    scope: GRANT_SCOPE,
  }));
  const scopes = checkGrantScopes(json.scope);
  if (typeof json.access_token !== 'string' || !json.access_token) throw new GrantRefused('try-again', 'Entra returned no access token');
  const rotated = typeof json.refresh_token === 'string' && json.refresh_token ? json.refresh_token : refreshToken;
  return { accessToken: json.access_token, refreshToken: rotated, scopes };
}
