import { createHash, createHmac, timingSafeEqual } from 'crypto';
import { getTableClient } from '../storageClient.js';
import { grantTenant } from '../indexGrants/config.js';
import { acceptedAudiences, ChangeRefused, SIGNATURE_WINDOW_MS } from './config.js';
import { verifyAppToken } from './entraToken.js';
import { isSystemId, loadSystem, systemForObjectId, type SystemCredential } from './systems.js';

/**
 * Who is calling the webhook (docs/index-changes.md, "Signing a request").
 *
 * A Microsoft workload sends `Authorization: Bearer <its app-only token>`,
 * checked in entraToken.ts. Anything else signs each request:
 *
 *   X-Index-System:    the credential's id
 *   X-Index-Timestamp: seconds since 1970, UTC
 *   X-Index-Nonce:     16 to 128 of [A-Za-z0-9_-], new for every request
 *   X-Index-Signature: v1=<base64url HMAC-SHA256 of the string below>
 *
 *   v1\n<METHOD>\n<path>\n<timestamp>\n<nonce>\n<hex SHA-256 of the body>
 *
 * The path is the request's own, without the query. The timestamp must be
 * within five minutes of the server's clock, and a nonce is taken once per
 * credential: the same signed request sent again is refused as `replayed`.
 * A caller retrying a call signs it again, with a new nonce and the same
 * request id in the body, which the webhook answers as the same request.
 *
 * Nonces are kept in `IndexChangeNonces` for twice the window and then swept
 * (sweepNonces), so a nonce can't be replayed after its row goes: its
 * timestamp has left the window by then.
 */

const NONCE_TABLE = 'IndexChangeNonces';
const NONCE = /^[A-Za-z0-9_-]{16,128}$/;
const SIGNATURE = /^v1=([A-Za-z0-9_-]{43})$/;
const TIMESTAMP = /^\d{1,12}$/;
/** A nonce row is kept this long, then swept. */
export const NONCE_KEEP_MS = 2 * SIGNATURE_WINDOW_MS;

export interface HeaderSource {
  get(name: string): string | null;
}

export interface AuthenticatedSystem {
  system: SystemCredential;
  via: 'entra' | 'signature';
}

function statusOf(err: unknown): number | undefined {
  return (err as { statusCode?: number } | null)?.statusCode;
}

let nonceTableReady = false;

async function nonceTable() {
  const client = getTableClient(NONCE_TABLE);
  if (!nonceTableReady) {
    try {
      await client.createTable();
    } catch (err) {
      if (statusOf(err) !== 409) throw err;
    }
    nonceTableReady = true;
  }
  return client;
}

export function resetNoncesForTests(): void {
  nonceTableReady = false;
}

/** The string a request's signature covers. Exported for callers' tooling and tests. */
export function signingString(method: string, path: string, timestamp: string, nonce: string, body: Buffer | string): string {
  const digest = createHash('sha256').update(body).digest('hex');
  return `v1\n${method.toUpperCase()}\n${path}\n${timestamp}\n${nonce}\n${digest}`;
}

/** Sign a request the way the webhook checks it. For callers' tooling and tests. */
export function signRequest(secret: string, method: string, path: string, timestamp: string, nonce: string, body: Buffer | string): string {
  return `v1=${createHmac('sha256', secret).update(signingString(method, path, timestamp, nonce, body), 'utf8').digest('base64url')}`;
}

function sameMac(a: string, b: string): boolean {
  const x = Buffer.from(a);
  const y = Buffer.from(b);
  return x.length === y.length && timingSafeEqual(x, y);
}

const UNAUTHENTICATED = (why: string) => new ChangeRefused('unauthenticated', why);

/**
 * Authenticate a webhook request. Throws ChangeRefused: `unauthenticated` for
 * anything that doesn't prove a live credential, `secret_expired` for a
 * signature under a secret past its expiry, `replayed` for a nonce already
 * taken, and `unavailable` when the nonce can't be recorded.
 */
export async function authenticateSystem(
  req: { method: string; path: string; headers: HeaderSource; body: Buffer },
  now: number = Date.now(),
): Promise<AuthenticatedSystem> {
  const tenantId = grantTenant();
  const authorization = req.headers.get('authorization') ?? '';
  const systemHeader = req.headers.get('x-index-system');

  if (authorization !== '') {
    if (systemHeader !== null) throw UNAUTHENTICATED('send a bearer token or a signature, not both');
    const m = /^Bearer ([A-Za-z0-9._-]+)$/.exec(authorization);
    if (!m) throw UNAUTHENTICATED('the Authorization header is not a bearer token');
    const objectId = await verifyAppToken(m[1], { tenantId, audiences: acceptedAudiences(), now });
    if (!objectId) throw UNAUTHENTICATED('the token was not accepted');
    const system = await systemForObjectId(tenantId, objectId);
    if (!system || system.auth.kind !== 'entra') throw UNAUTHENTICATED('no credential for this identity');
    return { system, via: 'entra' };
  }

  const timestamp = req.headers.get('x-index-timestamp') ?? '';
  const nonce = req.headers.get('x-index-nonce') ?? '';
  const signature = req.headers.get('x-index-signature') ?? '';
  if (!isSystemId(systemHeader) || !TIMESTAMP.test(timestamp) || !NONCE.test(nonce) || !SIGNATURE.test(signature)) {
    throw UNAUTHENTICATED('the request is not signed');
  }
  const loaded = await loadSystem(tenantId, systemHeader);
  if (!loaded || loaded.system.auth.kind !== 'secret' || !loaded.secret || loaded.system.revokedAt !== null) throw UNAUTHENTICATED('no such credential');
  const expected = signRequest(loaded.secret, req.method, req.path, timestamp, nonce, req.body);
  if (!sameMac(expected, signature)) throw UNAUTHENTICATED('the signature does not match');
  // The secret is proved from here on: every refusal below carries the
  // credential, so its audit row names the system rather than `system`.
  const proved = loaded.system;
  // Only a request that proves the secret learns that it has expired.
  if (now >= Date.parse(loaded.system.auth.expiresAt)) throw new ChangeRefused('secret_expired', 'the signing secret has expired; ask an administrator for a new credential', proved);
  if (Math.abs(now - Number(timestamp) * 1000) > SIGNATURE_WINDOW_MS) {
    throw new ChangeRefused('unauthenticated', 'the timestamp is more than five minutes from the server\'s clock', proved);
  }

  try {
    await (await nonceTable()).createEntity({ partitionKey: systemHeader, rowKey: nonce, at: new Date(now).toISOString() });
  } catch (err) {
    if (statusOf(err) === 409) throw new ChangeRefused('replayed', 'this signed request was already taken; sign the retry again with a new nonce', proved);
    throw new ChangeRefused('unavailable', 'the request could not be recorded', proved);
  }
  return { system: loaded.system, via: 'signature' };
}

/** Delete nonce rows older than NONCE_KEEP_MS for each credential named. Never throws. */
export async function sweepNonces(systemIds: readonly string[], now: number = Date.now()): Promise<number> {
  let removed = 0;
  try {
    const client = await nonceTable();
    for (const id of systemIds) {
      for await (const e of client.listEntities<{ partitionKey: string; rowKey: string; at?: unknown }>({ queryOptions: { filter: `PartitionKey eq '${id.replace(/'/g, "''")}'` } })) {
        const at = typeof e.at === 'string' ? Date.parse(e.at) : NaN;
        if (Number.isNaN(at) || now - at > NONCE_KEEP_MS) {
          await client.deleteEntity(e.partitionKey, e.rowKey).catch(() => undefined);
          removed++;
        }
      }
    }
  } catch (err) {
    console.error('[indexChanges] nonces could not be swept:', err instanceof Error ? err.message : String(err));
  }
  return removed;
}
