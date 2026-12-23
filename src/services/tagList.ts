/**
 * The tag list for search_by_meaning (docs/search-by-meaning-tags.md).
 *
 * A firm can keep a SharePoint list of the deals, clients and subjects its
 * people ask about: a name, other names for the same thing, a type, a one-line
 * description and a number. The names stay in that list. The index stores
 * only numbers, so a name never leaves Microsoft 365 except to be matched.
 *
 * The list is read two ways, and Microsoft 365 decides what each one sees:
 *
 *   - As the person asking, with their own sign-in, for a question. Graph
 *     returns only the entries they can open, so a name on an entry they
 *     can't open is never matched, never filtered by and never mentioned.
 *     Nothing tells the caller that such a name exists.
 *   - As the sync copy, with its own identity, for the index. That read has
 *     to be whole: a list read in part is never sent, so a failed read can't
 *     look like entries deleted.
 *
 * The sync copy describes each version of the list to the index by keyed
 * digests (describeListUpdate), because a plain hash of a short deal name can
 * be guessed by hashing candidates. The key is held by this server only.
 *
 * Off by default. With SEARCH_BY_MEANING_TAGS_ENABLED unset nothing here runs
 * and search_by_meaning's schema doesn't change.
 */

import { createHmac } from 'node:crypto';
import type { Client } from '@microsoft/microsoft-graph-client';
import { encodeGraphId } from './opaqueId.js';

type GraphLike = Pick<Client, 'api'>;

/** Column internal names on the list. The name is the list's own Title column. */
export const TAG_COLUMNS = {
  name: 'Title',
  otherNames: 'OtherNames',
  type: 'TagType',
  description: 'TagDescription',
  number: 'TagNumber',
} as const;

/** Most entries read. A longer list is unreadable: fifty good entries do more than five hundred. */
export const MAX_TAG_ENTRIES = 5000;
/** Longest name or other name, in characters. */
export const MAX_TAG_NAME_CHARS = 256;
/** Longest type, in characters. */
export const MAX_TAG_TYPE_CHARS = 64;
/** Longest description, in characters. */
export const MAX_TAG_DESCRIPTION_CHARS = 1024;
/** Longest raw other-names field, in characters, checked as Graph sent it, before it is trimmed or split. */
export const MAX_OTHER_NAMES_CHARS = 8192;
/** Most other names on one entry, counted once each. */
export const MAX_OTHER_NAMES = 50;
/**
 * Most characters one read keeps, across every entry's name, other names, type and
 * description. Past it the read stops without fetching more pages: the per-field limits alone
 * would let 5,000 entries keep some 70 million characters.
 */
export const MAX_TAG_LIST_CHARS = 4_000_000;
/** Most tag names one question may filter by. */
export const MAX_FILTER_TAGS = 10;
/** A read of the list for a question is given up after this long, and the question goes on without tags. */
export const CALLER_READ_TIMEOUT_MS = 3_000;
/** Entries per Graph page. Small, so a page of rows at their largest is never much held at once before the limits above apply. */
export const TAG_PAGE_SIZE = 200;
/** Most pages followed. Bounds a malformed or cyclic nextLink chain, which empty pages would otherwise never end. */
const MAX_PAGES = Math.ceil(MAX_TAG_ENTRIES / TAG_PAGE_SIZE) + 2;
/** Shortest digest key, in bytes. */
export const MIN_DIGEST_KEY_BYTES = 32;

export interface TagEntry {
  /** The entry's number, which is all the index ever stores. */
  number: number;
  name: string;
  otherNames: string[];
  type: string;
  description: string;
}

export interface TagListLocation {
  siteId: string;
  listId: string;
}

export interface TagSettings {
  /** SEARCH_BY_MEANING_TAGS_ENABLED is `true`. */
  enabled: boolean;
  /** Where the list is, or null when the switch is on and the location isn't set (every read is then unavailable). */
  location: TagListLocation | null;
}

/** The tag settings. Read on every call, so turning tags off takes effect at once. */
export function tagSettings(env: NodeJS.ProcessEnv = process.env): TagSettings {
  const enabled = (env.SEARCH_BY_MEANING_TAGS_ENABLED ?? '').trim().toLowerCase() === 'true';
  if (!enabled) return { enabled: false, location: null };
  const siteId = env.SEARCH_BY_MEANING_TAG_LIST_SITE_ID?.trim();
  const listId = env.SEARCH_BY_MEANING_TAG_LIST_ID?.trim();
  return { enabled: true, location: siteId && listId ? { siteId, listId } : null };
}

/** True when tags are on. The schema of search_by_meaning gains `tags` only then. */
export function tagsEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  return tagSettings(env).enabled;
}

// ── Reading the list ──

/**
 * How a read treats an entry it can't use.
 *
 *   `caller`  For a question. An entry that is malformed, or shares its
 *             number with another the caller can see, is left out.
 *   `whole`   For the sync copy. Any such entry makes the whole list
 *             unreadable, because sending it without the entry would read
 *             as that entry deleted.
 *
 * Either way an entry with no number yet is left out: it has never been on
 * a version the index holds, so leaving it out deletes nothing.
 */
export type ReadMode = 'caller' | 'whole';

/**
 * Which size limit a read passed, so the administrator can see why the sync copy stopped
 * writing. Names a limit only, never an entry.
 */
export type TagListLimit =
  | 'entries' | 'pages' | 'list_chars'
  | 'name_chars' | 'type_chars' | 'description_chars' | 'other_names_chars' | 'other_name_chars' | 'other_names_count';

export type TagListRead =
  | { ok: true; entries: TagEntry[] }
  /** The list couldn't be read, or not in full. Never says which entry, or why, beyond a code and the limit passed. */
  | { ok: false; reason: 'not_configured' | 'not_permitted' | 'read_failed' }
  | { ok: false; reason: 'too_long'; limit: 'entries' | 'pages' | 'list_chars' }
  | { ok: false; reason: 'malformed'; limit?: TagListLimit };

const NOT_CONFIGURED: TagListRead = { ok: false, reason: 'not_configured' };

/** A malformed entry carries the size limit it passed, when that is why. */
type EntryVerdict = { entry: TagEntry } | 'unnumbered' | { malformed: TagListLimit | null };

const MALFORMED: EntryVerdict = { malformed: null };

function textField(v: unknown): string | null {
  if (v === undefined || v === null) return '';
  return typeof v === 'string' ? v.trim() : null;
}

/**
 * Other names: one per line, or separated by semicolons. Empty ones are dropped, repeats
 * counted once. The caller has already bounded the raw field, so the split is bounded too.
 */
function splitOtherNames(v: string): string[] {
  return [...new Set(v.split(/[\r\n;]+/).map((s) => s.trim()).filter((s) => s.length > 0))];
}

function entryChars(e: TagEntry): number {
  return e.name.length + e.type.length + e.description.length + e.otherNames.reduce((n, s) => n + s.length, 0);
}

function parseNumber(v: unknown): number | 'unnumbered' | 'malformed' {
  if (v === undefined || v === null || v === '') return 'unnumbered';
  const n = typeof v === 'number' ? v : typeof v === 'string' && /^\d{1,16}$/.test(v.trim()) ? Number(v.trim()) : NaN;
  return Number.isSafeInteger(n) && n >= 1 ? n : 'malformed';
}

function parseEntry(fields: unknown): EntryVerdict {
  if (typeof fields !== 'object' || fields === null) return MALFORMED;
  const f = fields as Record<string, unknown>;
  const number = parseNumber(f[TAG_COLUMNS.number]);
  if (number === 'unnumbered') return number;
  if (number === 'malformed') return MALFORMED;
  // The raw other-names field is bounded as Graph sent it, before trimming or splitting it.
  const rawOther = f[TAG_COLUMNS.otherNames];
  if (typeof rawOther === 'string' && rawOther.length > MAX_OTHER_NAMES_CHARS) return { malformed: 'other_names_chars' };
  const name = textField(f[TAG_COLUMNS.name]);
  const other = textField(rawOther);
  const type = textField(f[TAG_COLUMNS.type]);
  const description = textField(f[TAG_COLUMNS.description]);
  if (name === null || other === null || type === null || description === null) return MALFORMED;
  if (name.length === 0 || type.length === 0) return MALFORMED;
  if (name.length > MAX_TAG_NAME_CHARS) return { malformed: 'name_chars' };
  if (type.length > MAX_TAG_TYPE_CHARS) return { malformed: 'type_chars' };
  if (description.length > MAX_TAG_DESCRIPTION_CHARS) return { malformed: 'description_chars' };
  const otherNames = splitOtherNames(other);
  if (otherNames.length > MAX_OTHER_NAMES) return { malformed: 'other_names_count' };
  if (otherNames.some((n) => n.length > MAX_TAG_NAME_CHARS)) return { malformed: 'other_name_chars' };
  return { entry: { number, name, otherNames, type, description } };
}

function nextLinkOf(page: unknown): string | null {
  const link = (page as { '@odata.nextLink'?: unknown } | null)?.['@odata.nextLink'];
  return typeof link === 'string' && link.length > 0 ? link : null;
}

/**
 * Read the list with whatever identity `graph` holds. Graph decides which
 * entries come back: for a person, only those they can open.
 */
export async function readTagList(graph: GraphLike, location: TagListLocation | null, mode: ReadMode, signal?: AbortSignal): Promise<TagListRead> {
  if (!location) return NOT_CONFIGURED;
  const verdicts: EntryVerdict[] = [];
  let kept = 0;
  try {
    const select = Object.values(TAG_COLUMNS).join(',');
    let request = graph
      .api(`/sites/${encodeGraphId(location.siteId, 'siteId')}/lists/${encodeGraphId(location.listId, 'listId')}/items`)
      .expand(`fields($select=${select})`)
      .top(TAG_PAGE_SIZE);
    for (let pages = 1; ; pages++) {
      if (pages > MAX_PAGES) return { ok: false, reason: 'too_long', limit: 'pages' };
      const page = (await (signal ? request.option('signal', signal) : request).get()) as { value?: unknown };
      if (!Array.isArray(page?.value)) return { ok: false, reason: 'read_failed' };
      for (const item of page.value) {
        const verdict = parseEntry((item as { fields?: unknown } | null)?.fields);
        verdicts.push(verdict);
        if (verdicts.length > MAX_TAG_ENTRIES) return { ok: false, reason: 'too_long', limit: 'entries' };
        if (typeof verdict === 'object' && 'entry' in verdict) {
          kept += entryChars(verdict.entry);
          if (kept > MAX_TAG_LIST_CHARS) return { ok: false, reason: 'too_long', limit: 'list_chars' };
        }
      }
      const next = nextLinkOf(page);
      if (!next) break;
      // Only Graph's own continuation, on Graph's own host: a link anywhere else ends the read.
      if (!next.startsWith('https://graph.microsoft.com/')) return { ok: false, reason: 'read_failed' };
      request = graph.api(next);
    }
  } catch {
    // Never the error's text: the request names the list, and an answer could echo an entry.
    return { ok: false, reason: 'read_failed' };
  }

  const entries: TagEntry[] = [];
  for (const v of verdicts) {
    if (v === 'unnumbered') continue;
    if ('malformed' in v) {
      if (mode === 'whole') return v.malformed ? { ok: false, reason: 'malformed', limit: v.malformed } : { ok: false, reason: 'malformed' };
      continue;
    }
    entries.push(v.entry);
  }
  const counts = new Map<number, number>();
  for (const e of entries) counts.set(e.number, (counts.get(e.number) ?? 0) + 1);
  const shared = entries.some((e) => (counts.get(e.number) ?? 0) > 1);
  if (shared && mode === 'whole') return { ok: false, reason: 'malformed' };
  const usable = shared ? entries.filter((e) => counts.get(e.number) === 1) : entries;
  return { ok: true, entries: usable.sort((a, b) => a.number - b.number) };
}

// ── Matching names ──

/** A name as matching compares it: case and width folded, runs of space made one, trimmed. */
export function normalizeName(text: string): string {
  return text.normalize('NFKC').toLowerCase().replace(/\s+/gu, ' ').trim();
}

/** Letters and digits only, as words, for finding a name inside a question. */
function wordsOf(text: string): string[] {
  return text.normalize('NFKC').toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
}

function containsRun(haystack: readonly string[], needle: readonly string[]): boolean {
  if (needle.length === 0 || needle.length > haystack.length) return false;
  outer: for (let i = 0; i + needle.length <= haystack.length; i++) {
    for (let j = 0; j < needle.length; j++) {
      // eslint-disable-next-line security/detect-object-injection -- i and j are numeric indexes into local arrays
      if (haystack[i + j] !== needle[j]) continue outer;
    }
    return true;
  }
  return false;
}

function namesOf(e: TagEntry): string[] {
  return [e.name, ...e.otherNames];
}

/**
 * The entries whose name or other name appears in the question, as whole
 * words, ignoring case and punctuation. Only the entries passed in are
 * looked at, which for a question are the ones the person can open.
 */
export function tagsInQuestion(question: string, entries: readonly TagEntry[]): TagEntry[] {
  const words = wordsOf(question);
  return entries.filter((e) => namesOf(e).some((n) => containsRun(words, wordsOf(n))));
}

export interface ResolvedNames {
  /** Entries named, once each, in list order. */
  entries: TagEntry[];
  /** The names given that match no entry passed in, as given. */
  notRecognised: string[];
}

/**
 * Resolve tag names the agent gave against the entries passed in: a name
 * matches an entry when it equals its name or an other name, ignoring case
 * and extra spaces. A name on an entry the person can't open is not among
 * the entries, so it comes back as not recognised, exactly like a name that
 * is on no entry at all.
 */
export function resolveTagNames(names: readonly string[], entries: readonly TagEntry[]): ResolvedNames {
  const byName = new Map<string, TagEntry[]>();
  for (const e of entries) {
    for (const n of new Set(namesOf(e).map(normalizeName))) byName.set(n, [...(byName.get(n) ?? []), e]);
  }
  const picked = new Set<number>();
  const notRecognised: string[] = [];
  for (const given of names) {
    const hits = byName.get(normalizeName(given));
    if (!hits) notRecognised.push(given);
    else for (const e of hits) picked.add(e.number);
  }
  return { entries: entries.filter((e) => picked.has(e.number)), notRecognised };
}

// ── Describing a version to the index ──

/** A version of the list as the index named it: its number and its digest together. */
export interface TagVersion {
  number: number;
  digest: string;
}

/** What the sync copy sends the index when the list has changed. It names no entry. */
export interface ListUpdate {
  digest: string;
  replaces: TagVersion | null;
  entries: Array<{ number: number; type: string; namesDigest: string }>;
}

/** The digest key, SEARCH_BY_MEANING_TAG_DIGEST_KEY as base64, or null when it is unset or shorter than 32 bytes. */
export function tagDigestKey(env: NodeJS.ProcessEnv = process.env): Buffer | null {
  const raw = env.SEARCH_BY_MEANING_TAG_DIGEST_KEY?.trim();
  if (!raw || !/^[A-Za-z0-9+/_-]+={0,2}$/.test(raw)) return null;
  const key = Buffer.from(raw, 'base64');
  return key.length >= MIN_DIGEST_KEY_BYTES ? key : null;
}

function keyedDigest(key: Buffer, label: string, value: unknown): string {
  return createHmac('sha256', key).update(`${label}\n`).update(JSON.stringify(value)).digest('base64url');
}

/**
 * A digest of an entry's name and other names. Matching ignores case and
 * extra spaces, so the digest does too: a change it can't see needs no new
 * pass over the items.
 */
export function namesDigest(entry: TagEntry, key: Buffer): string {
  return keyedDigest(key, 'names', [...new Set(namesOf(entry).map(normalizeName))].sort());
}

/** A digest of the whole list as read. It names the content, not a version. */
export function listDigest(entries: readonly TagEntry[], key: Buffer): string {
  const canonical = [...entries]
    .sort((a, b) => a.number - b.number)
    .map((e) => [e.number, e.name, [...e.otherNames].sort(), e.type, e.description]);
  return keyedDigest(key, 'list', canonical);
}

/**
 * The list update for a list the sync copy read whole: its digest, the
 * version it replaces (the last the index accepted from this server, or null
 * when it never accepted one) and every number on it with its type and names
 * digest. Throws on entries that share a number, which a whole read never
 * returns.
 */
export function describeListUpdate(entries: readonly TagEntry[], key: Buffer, replaces: TagVersion | null): ListUpdate {
  const sorted = [...entries].sort((a, b) => a.number - b.number);
  for (let i = 1; i < sorted.length; i++) {
    // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
    if (sorted[i].number === sorted[i - 1].number) throw new Error('tag list entries share a number');
  }
  return {
    digest: listDigest(sorted, key),
    replaces: replaces ? { number: replaces.number, digest: replaces.digest } : null,
    entries: sorted.map((e) => ({ number: e.number, type: e.type, namesDigest: namesDigest(e, key) })),
  };
}
