/**
 * The site identity's Graph client, and the guard that keeps it to one chosen
 * site.
 *
 * The raw client holds the sync copy's managed identity token. It never leaves
 * services/siteIndex: everything else gets it only through restrictToSite,
 * which builds nothing that isn't a read of the bound site's own drives:
 *
 *   /sites/{site}                                   the site itself
 *   /sites/{site}/drives                            its drives
 *   /sites/{site}/drives/{drive}[/items/{id}[/content|/listItem]]
 *   /drives/{drive}[/items/{id}[/content|/listItem]]
 *   /drives/{drive}/root/delta                      and Graph's own delta links for it
 *
 * where {drive} must be one of that site's own drives. Requests may only GET.
 * The one exception is `extractSensitivityLabels` on an item, which Graph
 * defines as a POST but which reads the file's labels and changes nothing.
 * Every other write method, `$batch`, another site, another drive, a user, a
 * mailbox, the directory and search are refused before anything is sent.
 *
 * The guard is this server's half. Graph's half is `Sites.Selected`: the
 * identity opens no site that hasn't been granted to it. The tripwire
 * (tripwire.ts) checks that Graph's half still holds.
 */

import { Client } from '@microsoft/microsoft-graph-client';
import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from '../managedIdentity.js';
import { SiteRefused } from './config.js';

export type GraphLike = Pick<Client, 'api'>;

const GRAPH_ORIGIN = 'https://graph.microsoft.com';
const GRAPH_SCOPE = 'https://graph.microsoft.com/.default';

/** Builds the identity's Graph client from its client id. Replaced in tests. */
type SiteGraphFactory = (clientId: string) => GraphLike;

const credentials = new Map<string, CachedTokenCredential>();

const defaultFactory: SiteGraphFactory = (clientId) => {
  let credential = credentials.get(clientId);
  if (!credential) {
    credential = new CachedTokenCredential(new ContainerAppManagedIdentityCredential(clientId));
    credentials.set(clientId, credential);
  }
  const held = credential;
  // The token's own claims are never read: what the identity can open is
  // asked of Graph by the tripwire, not read from a token Microsoft says not
  // to inspect.
  return Client.initWithMiddleware({ authProvider: { getAccessToken: async () => (await held.getToken(GRAPH_SCOPE)).token } });
};

let factory: SiteGraphFactory = defaultFactory;

/** Test hook: build the identity's Graph client with `fn`. No argument restores the real one. */
export function setSiteGraphFactoryForTests(fn?: SiteGraphFactory): void {
  factory = fn ?? defaultFactory;
}

/** The identity's unrestricted client. Only this module's callers inside siteIndex use it. */
export function identityGraph(clientId: string): GraphLike {
  return factory(clientId);
}

const READ_METHODS: ReadonlySet<string> = new Set(['get', 'getStream']);
const WRITE_METHODS: ReadonlySet<string> = new Set(['post', 'put', 'patch', 'update', 'delete', 'del', 'create', 'putStream']);
/** The one POST action allowed: it reads an item's labels and changes nothing. */
const LABEL_ACTION = 'extractSensitivityLabels';

function isDeltaSegment(segment: string): boolean {
  const name = segment.startsWith('microsoft.graph.') ? segment.slice('microsoft.graph.'.length) : segment;
  if (!name.startsWith('delta')) return false;
  const rest = name.slice('delta'.length);
  return rest === '' || (rest.startsWith('(') && rest.endsWith(')'));
}

/** Path segments of a Graph v1.0 request, decoded, or null for anything not on Graph's v1.0 host. */
function segmentsOf(path: string): string[] | null {
  let pathname: string;
  try {
    const u = new URL(path, `${GRAPH_ORIGIN}/v1.0/`);
    if (/^[a-z][a-z0-9+.-]*:/i.test(path)) {
      if (u.origin !== GRAPH_ORIGIN || u.username || u.password || u.port || !u.pathname.startsWith('/v1.0/')) return null;
      pathname = u.pathname.slice('/v1.0'.length);
    } else {
      if (!path.startsWith('/') || path.startsWith('//')) return null;
      if (u.origin !== GRAPH_ORIGIN) return null;
      pathname = u.pathname.replace(/^\/v1\.0(?=\/)/, '');
    }
    const segments = pathname.split('/').filter(Boolean).map((s) => decodeURIComponent(s));
    if (segments.some((s) => s === '.' || s === '..' || s.includes('/') || s.includes('\\') || s.startsWith('$'))) return null;
    return segments;
  } catch {
    return null;
  }
}

type Verdict = { ok: false } | { ok: true; labelAction: boolean };

/**
 * `items/{id}`, `items/{id}/content`, `items/{id}/listItem` (the file's
 * library columns, for tags) or `items/{id}/extractSensitivityLabels`, after a drive.
 */
function itemTail(tail: string[]): Verdict {
  if (tail.length === 0) return { ok: true, labelAction: false };
  if (tail[0] !== 'items' || !tail[1]) return { ok: false };
  if (tail.length === 2) return { ok: true, labelAction: false };
  if (tail.length === 3 && (tail[2] === 'content' || tail[2] === 'listItem')) return { ok: true, labelAction: false };
  if (tail.length === 3 && tail[2] === LABEL_ACTION) return { ok: true, labelAction: true };
  return { ok: false };
}

/** Whether `path` reads the bound site's own files. */
export function sitePathVerdict(path: string, siteId: string, driveIds: ReadonlySet<string>): Verdict {
  const s = segmentsOf(path);
  if (!s) return { ok: false };
  if (s[0] === 'sites') {
    if (s[1] !== siteId) return { ok: false };
    if (s.length === 2) return { ok: true, labelAction: false };
    if (s[2] !== 'drives') return { ok: false };
    if (s.length === 3) return { ok: true, labelAction: false };
    if (!driveIds.has(s[3])) return { ok: false };
    return itemTail(s.slice(4));
  }
  if (s[0] === 'drives') {
    if (!s[1] || !driveIds.has(s[1])) return { ok: false };
    const tail = s.slice(2);
    if (tail.length === 2 && tail[0] === 'root' && isDeltaSegment(tail[1])) return { ok: true, labelAction: false };
    return itemTail(tail);
  }
  return { ok: false };
}

/**
 * Wrap the identity's client so it builds only reads of one site's own drives.
 * `driveIds` are the drives Graph lists for the site; null allows only the
 * site itself and its drive list, for the one call that finds them.
 */
export function restrictToSite(graph: GraphLike, siteId: string, driveIds: ReadonlySet<string> | null): GraphLike {
  const drives = driveIds ?? new Set<string>();
  return {
    api(path: string) {
      const verdict = sitePathVerdict(path, siteId, drives);
      if (!verdict.ok) throw new SiteRefused('path-refused', 'the site identity reads only the chosen site\'s files');
      const request = graph.api(path);
      const proxy: object = new Proxy(request as object, {
        get(target, prop, receiver) {
          if (typeof prop === 'string' && WRITE_METHODS.has(prop) && !(prop === 'post' && verdict.labelAction)) {
            return () => {
              throw new SiteRefused('write-refused', 'the site identity is read-only');
            };
          }
          const value = Reflect.get(target, prop, receiver) as unknown;
          if (typeof value !== 'function') return value;
          return (...args: unknown[]) => {
            if (prop === 'post' && args[0] !== undefined && args[0] !== null) {
              throw new SiteRefused('write-refused', 'the label read sends no body');
            }
            const out = (value as (...a: unknown[]) => unknown).apply(target, args);
            if (out === target) return proxy;
            if (typeof prop === 'string' && !READ_METHODS.has(prop) && prop !== 'post' && out && typeof (out as Promise<unknown>).then === 'function') {
              throw new SiteRefused('write-refused', 'the site identity sends only reads');
            }
            return out;
          };
        },
      });
      return proxy as ReturnType<GraphLike['api']>;
    },
  };
}
