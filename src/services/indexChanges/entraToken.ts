import { createPublicKey, verify as verifySignature, type JsonWebKey, type KeyObject } from 'crypto';

/**
 * Checks an app-only Entra token a Microsoft workload sends to the webhook
 * (docs/index-changes.md, "Credentials"). Nothing here trusts the token's own
 * header beyond picking a key: the key must be one Entra publishes for the
 * tenant, the algorithm RS256, and every claim below must hold.
 *
 *  - Signed by a key in the tenant's published key set.
 *  - `iss` is the tenant's v1 or v2 issuer, and `tid` the tenant.
 *  - `aud` is one of this server's audiences.
 *  - Not expired, not before its start, both with five minutes' leeway, and
 *    issued for at most 24 hours.
 *  - App-only: no `scp`, and `oid` equals `sub`. A token a person signed in
 *    for is refused, whatever its audience.
 *
 * Answers the token's `oid`, the workload identity's object id, which the
 * caller matches to a credential.
 */

const LEEWAY_S = 300;
const MAX_LIFETIME_S = 24 * 60 * 60;
const KEYS_TTL_MS = 60 * 60_000;
/** An unknown key id fetches the key set again, but at most this often. */
const KEYS_REFETCH_MS = 5 * 60_000;
const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;

export type KeySetFetch = (tenantId: string) => Promise<JsonWebKey[]>;

async function fetchKeys(tenantId: string): Promise<JsonWebKey[]> {
  const res = await fetch(`https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/discovery/v2.0/keys`, { signal: AbortSignal.timeout(10_000), redirect: 'error' });
  if (!res.ok) throw new Error(`key set answered HTTP ${res.status}`);
  const body = (await res.json()) as { keys?: unknown };
  if (!Array.isArray(body.keys)) throw new Error('key set has no keys');
  return body.keys as JsonWebKey[];
}

let keyFetch: KeySetFetch = fetchKeys;
let cache: { tenantId: string; at: number; keys: Map<string, KeyObject> } | null = null;
/**
 * The key-set fetch under way, if any. Every caller that finds the cache
 * stale while it runs waits for it rather than starting its own, so a burst
 * of bearer tokens on a cold cache costs Entra one request, not one each.
 */
let inFlight: { tenantId: string; keys: Promise<Map<string, KeyObject>> } | null = null;

/** Test hook: answer the key set with `fn`. No argument puts back the real fetch. */
export function setKeySetFetchForTests(fn?: KeySetFetch): void {
  keyFetch = fn ?? fetchKeys;
  cache = null;
  inFlight = null;
}

async function fetchKeyMap(tenantId: string, now: number): Promise<Map<string, KeyObject>> {
  const keys = new Map<string, KeyObject>();
  for (const jwk of await keyFetch(tenantId)) {
    const kid = (jwk as { kid?: unknown }).kid;
    if (typeof kid !== 'string' || jwk.kty !== 'RSA') continue;
    try {
      keys.set(kid, createPublicKey({ key: jwk, format: 'jwk' }));
    } catch {
      // A key this build can't read is left out.
    }
  }
  cache = { tenantId, at: now, keys };
  return keys;
}

async function keysFor(tenantId: string, now: number, refetch: boolean): Promise<Map<string, KeyObject>> {
  const fresh = cache && cache.tenantId === tenantId && now - cache.at < (refetch ? KEYS_REFETCH_MS : KEYS_TTL_MS);
  if (fresh && cache) return cache.keys;
  if (inFlight?.tenantId === tenantId) return inFlight.keys;
  const flight = { tenantId, keys: fetchKeyMap(tenantId, now) };
  inFlight = flight;
  try {
    return await flight.keys;
  } finally {
    // A failed fetch is not kept: the next caller after it settles tries again.
    if (inFlight === flight) inFlight = null;
  }
}

function decodePart(part: string): Record<string, unknown> | null {
  try {
    const v = JSON.parse(Buffer.from(part, 'base64url').toString('utf8')) as unknown;
    return typeof v === 'object' && v !== null && !Array.isArray(v) ? (v as Record<string, unknown>) : null;
  } catch {
    return null;
  }
}

/** The token's workload object id when every check passes, otherwise null. Never throws on a bad token. */
export async function verifyAppToken(token: string, opts: { tenantId: string; audiences: readonly string[]; now?: number }): Promise<string | null> {
  const now = opts.now ?? Date.now();
  if (token.length > 16_384 || opts.audiences.length === 0) return null;
  const parts = token.split('.');
  if (parts.length !== 3) return null;
  const header = decodePart(parts[0]);
  const claims = decodePart(parts[1]);
  if (!header || !claims || header.alg !== 'RS256' || typeof header.kid !== 'string') return null;

  let keys: Map<string, KeyObject>;
  try {
    keys = await keysFor(opts.tenantId, now, false);
    if (!keys.has(header.kid)) keys = await keysFor(opts.tenantId, now, true);
  } catch {
    return null;
  }
  const key = keys.get(header.kid);
  if (!key) return null;
  const signed = Buffer.from(`${parts[0]}.${parts[1]}`, 'utf8');
  if (!verifySignature('RSA-SHA256', signed, key, Buffer.from(parts[2], 'base64url'))) return null;

  const t = opts.tenantId.toLowerCase();
  const issuers = [`https://login.microsoftonline.com/${t}/v2.0`, `https://sts.windows.net/${t}/`];
  if (typeof claims.iss !== 'string' || !issuers.includes(claims.iss.toLowerCase())) return null;
  if (typeof claims.tid !== 'string' || claims.tid.toLowerCase() !== t) return null;
  if (typeof claims.aud !== 'string' || !opts.audiences.includes(claims.aud)) return null;
  const s = Math.floor(now / 1000);
  if (typeof claims.exp !== 'number' || claims.exp + LEEWAY_S < s) return null;
  if (typeof claims.nbf === 'number' && claims.nbf - LEEWAY_S > s) return null;
  if (typeof claims.iat !== 'number' || claims.exp - claims.iat > MAX_LIFETIME_S) return null;
  if ('scp' in claims) return null;
  if (typeof claims.oid !== 'string' || !OBJECT_ID.test(claims.oid.toLowerCase()) || claims.oid !== claims.sub) return null;
  return claims.oid.toLowerCase();
}
