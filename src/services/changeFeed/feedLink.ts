/**
 * What a stored Graph link must look like before the feed follows it.
 *
 * Graph hands back its place in a delta feed as an absolute URL. The feed keeps
 * that URL server-side and never takes one from a caller, but a stored URL is
 * still followed with the grant owner's token, so it is checked every time
 * before it is followed, and again when Graph returns it, before it is stored:
 *
 *  - `https`, Graph's host exactly, no port, no user info, no fragment;
 *  - the v1.0 delta path of the one source the cursor is bound to:
 *    `/me/mailFolders/{folderId}/messages/delta` (or the same under
 *    `/users/{ownerId}`, the grant owner's own object id, which Graph may
 *    write in place of `/me`), or `/drives/{driveId}/root/delta`.
 *
 * Graph writes the same path in more than one shape: a key in a segment
 * (`mailFolders('{id}')`), the function's qualified name
 * (`microsoft.graph.delta`), and a token as a function argument
 * (`delta(token='...')`). Those shapes are accepted; anything else, including
 * another folder, another drive, another mailbox or any other resource, is not.
 *
 * The URL is parsed once and the parsed form is what is followed, so `..`
 * segments and percent-encoded tricks are resolved before the check, not after.
 */

export const GRAPH_HOST = 'graph.microsoft.com';
const API_VERSION = 'v1.0';

export type BoundSource =
  | { kind: 'mailFolder'; ownerId: string; folderIds: readonly string[] }
  | { kind: 'drive'; driveId: string };

/** `delta`, `microsoft.graph.delta`, either followed by `()` or `(token='...')`. */
function isDeltaSegment(seg: string): boolean {
  const lower = seg.toLowerCase();
  const rest = lower.startsWith('microsoft.graph.delta') ? seg.slice('microsoft.graph.delta'.length)
    : lower.startsWith('delta') ? seg.slice('delta'.length) : null;
  if (rest === null) return false;
  return rest === '' || (rest.startsWith('(') && rest.endsWith(')') && rest.indexOf(')') === rest.length - 1);
}

function decodeSegments(pathname: string): string[] | null {
  const raw = pathname.split('/');
  if (raw[0] !== '') return null;
  const out: string[] = [];
  for (const seg of raw.slice(1)) {
    let decoded: string;
    try {
      decoded = decodeURIComponent(seg);
    } catch {
      return null;
    }
    // A separator hidden in an encoded segment would be a second path to Graph.
    if (decoded === '' || /[/\\?#\0]/.test(decoded)) return null;
    out.push(decoded);
  }
  return out;
}

/** `name` or `name('key')` as a segment; returns the key when present. */
function keyedSegment(seg: string, name: string): { ok: boolean; key?: string } {
  const open = seg.indexOf("('");
  if (open === -1) return { ok: seg.toLowerCase() === name.toLowerCase() };
  if (seg.slice(0, open).toLowerCase() !== name.toLowerCase() || !seg.endsWith("')")) return { ok: false };
  const key = seg.slice(open + 2, -2);
  return key === '' || key.includes("'") ? { ok: false } : { ok: true, key };
}

/** True when `segs` from `i` is `name/{id}` or `name('{id}')` with an accepted id. */
function matchKeyed(segs: string[], i: number, name: string, accept: (id: string) => boolean): number {
  // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
  const seg = segs[i];
  if (seg === undefined) return -1;
  const k = keyedSegment(seg, name);
  if (!k.ok) return -1;
  if (k.key !== undefined) return accept(k.key) ? i + 1 : -1;
  const id = segs[i + 1];
  return id !== undefined && accept(id) ? i + 2 : -1;
}

function literal(segs: string[], i: number, name: string): number {
  // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
  return segs[i]?.toLowerCase() === name.toLowerCase() ? i + 1 : -1;
}

function endsWithDelta(segs: string[], i: number): boolean {
  // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
  return i === segs.length - 1 && isDeltaSegment(segs[i]);
}

function pathMatches(segs: string[], bound: BoundSource): boolean {
  if (segs[0] !== API_VERSION) return false;
  if (bound.kind === 'drive') {
    let i = matchKeyed(segs, 1, 'drives', (id) => id === bound.driveId);
    if (i < 0) return false;
    i = literal(segs, i, 'root');
    return i >= 0 && endsWithDelta(segs, i);
  }
  let i: number;
  if (segs[1]?.toLowerCase() === 'me') i = 2;
  else i = matchKeyed(segs, 1, 'users', (id) => id.toLowerCase() === bound.ownerId.toLowerCase());
  if (i < 0) return false;
  i = matchKeyed(segs, i, 'mailFolders', (id) => bound.folderIds.includes(id));
  if (i < 0) return false;
  i = literal(segs, i, 'messages');
  return i >= 0 && endsWithDelta(segs, i);
}

/**
 * The link in the form it will be followed, when it is a delta link for
 * `bound` on Graph's host; null otherwise.
 */
export function checkFeedLink(link: unknown, bound: BoundSource): string | null {
  if (typeof link !== 'string' || link.length === 0 || link.length > 8192) return null;
  let url: URL;
  try {
    url = new URL(link);
  } catch {
    return null;
  }
  if (url.protocol !== 'https:' || url.hostname !== GRAPH_HOST || url.port !== '') return null;
  if (url.username !== '' || url.password !== '' || url.hash !== '') return null;
  const segs = decodeSegments(url.pathname);
  if (!segs || !pathMatches(segs, bound)) return null;
  return url.toString();
}

/** The first page of a source's delta feed, as an absolute link. */
export function initialFeedLink(bound: BoundSource, select: string): string {
  const path = bound.kind === 'drive'
    ? `/drives/${encodeURIComponent(bound.driveId)}/root/delta`
    : `/me/mailFolders/${encodeURIComponent(bound.folderIds[0])}/messages/delta`;
  return `https://${GRAPH_HOST}/${API_VERSION}${path}?$select=${encodeURIComponent(select)}`;
}
