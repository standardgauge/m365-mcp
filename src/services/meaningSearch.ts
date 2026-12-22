/**
 * search_by_meaning: find mail and files by what they mean, not only by the
 * words they use (docs/search-by-meaning.md).
 *
 * Off by default. With SEARCH_BY_MEANING_ENABLED unset the tool is not in
 * tools/list, a call to it is an unknown tool, and nothing here runs.
 *
 * One question goes through these steps, all in the same call:
 *
 *   1. Build the partition list from the session: the caller's own mailbox,
 *      when mail is on for them and for this key and the mailbox is enrolled,
 *      and each enrolled site that is on the allow-list, within the key's
 *      sites, and opens for the caller. The caller can narrow the list and
 *      can never name a partition.
 *   2. Count the question against the caller's limits (meaningLimits.ts).
 *   3. With tags on, read the tag list as the caller (tagList.ts): names in
 *      the question move tagged items up, and names the agent gave filter.
 *      Only entries the caller can open are ever matched.
 *   4. Ask the backend for candidates (meaningBackend.ts), and run keyword
 *      search as the caller, side by side.
 *   5. Merge the two lists by rank, with items carrying a filter tag first.
 *   6. Read the best 16 live as the caller (meaningLiveRead.ts). If fewer
 *      than 8 pass, read the next 16, once.
 *   7. Return up to 8, no more than three from one sender, thread or document
 *      in the first pass, each with the passage cut from the live text.
 *
 * Whenever the backend is down, over a limit, slow, or has nothing for this
 * caller, the answer is the keyword answer, read live the same way, with the
 * reason. A hit the live read refuses is never mentioned or counted. When a
 * read was throttled or timed out, the answer says it may be incomplete and
 * gives no number. The question is never logged.
 *
 * eval_search (docs/eval-search.md) is the same path with keyword search left
 * out: steps 4 and 5 ask the backend alone, and when it can't help the answer
 * is empty, with the reason. Tags are used only when the caller asks for them.
 */

import type { Client } from '@microsoft/microsoft-graph-client';
import { GraphError } from '@microsoft/microsoft-graph-client';
import { narrowAllowedSites, type AgentKeyContext, type AgentKeySitePick } from './agentKeys.js';
import { logAccess, auditActor } from './auditLog.js';
import { searchMail, MAX_MATCH_TERMS } from './mailSearch.js';
import { sanitizeKqlPhrase } from './kqlSearch.js';
import { assertOpaqueId, ValidationError } from './opaqueId.js';
import { ToolCallError } from './toolErrors.js';
import { takeQuestion } from './meaningLimits.js';
import { withImmutableIds } from './immutableIds.js';
import {
  FIND_TIMEOUT_MS, MAX_SITES_PER_QUESTION, QUESTION_MAX_CHARS,
  type Candidate, type FindOutcome, type FirstPass, type ForgetItem, type KeywordOnlyReason, type MeaningBackend, type Partition, type PartitionReport,
} from './meaningBackend.js';
import { LIVE_READ_CONCURRENCY, liveReadRule, LiveReader, type LiveItem, type LiveReadCode, type ReadTarget } from './meaningLiveRead.js';
import type { TextChunk } from './meaningLiveRead.js';
import {
  CALLER_READ_TIMEOUT_MS, MAX_FILTER_TAGS, MAX_TAG_NAME_CHARS, readTagList, resolveTagNames, tagsInQuestion,
  type TagListLocation, type TagListRead,
} from './tagList.js';

type GraphLike = Pick<Client, 'api'>;

export { searchByMeaningEnabled, evalSearchEnabled } from './meaningSettings.js';

/** Most results one answer returns. */
export const MAX_RESULTS = 8;
/** Hits read live in one pass. */
export const READ_PASS = 16;
/** Most results from one sender, thread or document in the first pass. */
export const PER_SOURCE_CAP = 3;
/** Live reads running at once. */
const READ_CONCURRENCY = LIVE_READ_CONCURRENCY;
/** Keyword hits taken from each of mail and files. */
const KEYWORD_HITS = 25;
/** How long a site's "opens for this caller" answer is kept. */
export const SITE_OPEN_CACHE_MS = 5 * 60 * 1000;

// ── Enrolment ──

/**
 * What has been put in the index, as this server records it. The grant a
 * person makes for their mail, and the sites an administrator picks, are
 * separate changes; until they land nothing is enrolled, so no partition is
 * ever sent and every answer is by keyword (`nothing_indexed`).
 */
export interface IndexEnrolment {
  /** The person's mailbox has a live index grant and no clear still unfinished. */
  mailboxEnrolled(tenantId: string, userId: string): Promise<boolean>;
  /** Sites in the index for this tenant, with no clear still unfinished. */
  enrolledSites(tenantId: string): Promise<string[]>;
}

const NOTHING_ENROLLED: IndexEnrolment = {
  mailboxEnrolled: async () => false,
  enrolledSites: async () => [],
};

let enrolment: IndexEnrolment = NOTHING_ENROLLED;

/** Install the enrolment record. Null puts back the empty one. */
export function setIndexEnrolment(next: IndexEnrolment | null): void {
  enrolment = next ?? NOTHING_ENROLLED;
}

const siteOpens = new Map<string, { opens: boolean; at: number }>();

/** Test hook. */
export function __resetSiteOpenCacheForTests(): void {
  siteOpens.clear();
}

// ── Arguments ──

export interface MeaningArgs {
  question?: unknown;
  since?: unknown;
  until?: unknown;
  includeMail?: unknown;
  siteIds?: unknown;
  tags?: unknown;
  /** eval_search only: whether to use tags at all. */
  useTags?: unknown;
}

interface Parsed {
  question: string;
  from?: string;
  to?: string;
  includeMail: boolean;
  siteIds: string[] | null;
  /** Tag names the agent gave to filter by. Null when none were given, or tags are off. */
  tags: string[] | null;
}

/** A refusal of the whole call: no answer, and a reason code the caller can act on. */
export class MeaningRefusal extends ToolCallError {
  constructor(readonly code: 'question_empty' | 'question_too_long' | 'too_many_sites' | 'no_service' | 'bad_argument', message: string) {
    super(`Refused (${code}): ${message}`);
    this.name = 'MeaningRefusal';
  }
}

const DATE_ONLY = /^\d{4}-\d{2}-\d{2}$/;

/** An ISO date or date-time as UTC to the second. A bare date is the start of that day, or its end for `until`. */
function parseBound(value: unknown, name: string, endOfDay: boolean): string | undefined {
  if (value === undefined || value === null || value === '') return undefined;
  if (typeof value !== 'string') throw new MeaningRefusal('bad_argument', `${name} must be an ISO-8601 date or date-time.`);
  const text = value.trim();
  const ms = Date.parse(DATE_ONLY.test(text) ? `${text}T${endOfDay ? '23:59:59' : '00:00:00'}Z` : text);
  if (Number.isNaN(ms)) throw new MeaningRefusal('bad_argument', `${name} must be an ISO-8601 date or date-time.`);
  return `${new Date(ms).toISOString().slice(0, 19)}Z`;
}

/** Tag names to filter by. Read only with tags on; with them off `tags` is ignored like any unknown argument. */
function parseTags(value: unknown): string[] | null {
  if (value === undefined || value === null) return null;
  if (!Array.isArray(value) || value.some((t) => typeof t !== 'string' || t.trim() === '' || t.length > MAX_TAG_NAME_CHARS)) {
    throw new MeaningRefusal('bad_argument', `tags must be a list of tag names, each at most ${MAX_TAG_NAME_CHARS} characters.`);
  }
  const names = [...new Set((value as string[]).map((t) => t.trim()))];
  if (names.length > MAX_FILTER_TAGS) throw new MeaningRefusal('bad_argument', `name at most ${MAX_FILTER_TAGS} tags.`);
  return names.length > 0 ? names : null;
}

function parseArgs(args: MeaningArgs, tagsOn: boolean): Parsed {
  if (typeof args.question !== 'string' || args.question.trim() === '') {
    throw new MeaningRefusal('question_empty', 'question is required.');
  }
  const question = args.question.trim();
  if (question.length > QUESTION_MAX_CHARS) {
    throw new MeaningRefusal('question_too_long', `question is longer than ${QUESTION_MAX_CHARS} characters. Ask it more briefly.`);
  }
  const from = parseBound(args.since, 'since', false);
  const to = parseBound(args.until, 'until', true);
  if (from && to && from > to) throw new MeaningRefusal('bad_argument', 'since is after until.');
  if (args.includeMail !== undefined && typeof args.includeMail !== 'boolean') {
    throw new MeaningRefusal('bad_argument', 'includeMail must be true or false.');
  }
  let siteIds: string[] | null = null;
  if (args.siteIds !== undefined) {
    if (!Array.isArray(args.siteIds) || args.siteIds.some((s) => typeof s !== 'string')) {
      throw new MeaningRefusal('bad_argument', 'siteIds must be a list of site ids.');
    }
    siteIds = [...new Set(args.siteIds as string[])];
    for (const id of siteIds) {
      try {
        assertOpaqueId(id, 'siteIds');
      } catch (err) {
        if (err instanceof ValidationError) throw new MeaningRefusal('bad_argument', err.message);
        throw err;
      }
    }
    if (siteIds.length > MAX_SITES_PER_QUESTION) {
      throw new MeaningRefusal('too_many_sites', `name at most ${MAX_SITES_PER_QUESTION} sites in siteIds.`);
    }
  }
  return { question, from, to, includeMail: args.includeMail !== false, siteIds, tags: tagsOn ? parseTags(args.tags) : null };
}

// ── The call ──

/** Which tool is asking. eval_search asks the backend alone, with no keyword search beside it. */
export type MeaningMode = 'search_by_meaning' | 'eval_search';

export interface MeaningContext {
  /** search_by_meaning when not given. */
  mode?: MeaningMode;
  graph: GraphLike;
  tenantId: string;
  session: { tenantId?: string; userId: string; email: string; deviceLabel?: string; agentKey?: AgentKeyContext };
  /** The backend the settings choose, or null when they name none this server knows. */
  backend: MeaningBackend | null;
  /** Mail is on for the tenant, the person and the key. */
  mailAllowed: boolean;
  /** SharePoint is on for the tenant, the person and the key. */
  sitesAllowed: boolean;
  /** The tenant's site allow-list. Empty means every site on the live read path. */
  tenantAllowedSites: AgentKeySitePick[];
  /**
   * Tags, when SEARCH_BY_MEANING_TAGS_ENABLED is on: where the list is, or
   * null when it isn't set, which makes every read unavailable. Undefined
   * when tags are off, and then nothing about tags runs or is said.
   */
  tags?: { location: TagListLocation | null };
  now?: () => number;
}

export interface MeaningResult {
  type: 'message' | 'file';
  messageId?: string;
  subject?: string;
  from?: string | null;
  receivedDateTime?: string;
  webLink?: string | null;
  siteId?: string;
  driveId?: string;
  itemId?: string;
  name?: string;
  lastModifiedDateTime?: string;
  author?: string | null;
  webUrl?: string | null;
  /** The matching passage, cut from the text just read. Null when the item has no text to show. */
  passage: { chunk: number; text: string; changedSinceIndexed?: true } | null;
  foundBy: Array<'meaning' | 'keyword'>;
  /** Only when the question filtered by tags: whether the item carries one. False ones fill out the answer. */
  tagMatch?: boolean;
}

/** The caller's own mailbox as find reported it: its age, with its coverage and first-pass state beside it. */
export interface MailboxReport {
  searched: boolean;
  lastSuccess: string | null;
  /** Searched, and its last success more than STALE_AFTER_MS before the question. */
  stale: boolean;
  /** A whole percent, or null before anything readable was sent or when it wasn't searched. */
  coverage: number | null;
  /** Shown wherever coverage is: the figure means little before the first pass has finished. */
  firstPass: FirstPass;
}

/** A site as find reported it: whether it was searched and its last success, to the hour. Never its coverage. */
export interface SiteReport {
  site: string;
  searched: boolean;
  lastSuccess: string | null;
  /** Searched, and its last success more than STALE_AFTER_MS before the question. */
  stale: boolean;
}

export interface MeaningIndexReport {
  partitionsSearched: number;
  partitionsNotSearched: number;
  oldestSync: string | null;
  /** Only when the caller's mailbox was in the question. */
  mailbox?: MailboxReport;
  /**
   * Each site asked about, in the order asked, as find reported it. Its age
   * and nothing else: a site's coverage goes only to an administrator,
   * through the console.
   */
  sites: SiteReport[];
}

export interface MeaningAnswer {
  results: MeaningResult[];
  count: number;
  /** eval_search answers `meaning`, or `none` when the backend couldn't help. */
  answeredBy: 'meaning_and_keyword' | 'keyword' | 'meaning' | 'none';
  keywordOnlyReason?: KeywordOnlyReason;
  /** eval_search only: why there is no answer by meaning. The answer is then empty. */
  noAnswerReason?: KeywordOnlyReason;
  mayBeIncomplete?: true;
  notes: string[];
  index?: MeaningIndexReport;
  /**
   * Only with tags on, and only names from entries the caller can open:
   * those recognised in the question, those filtered by, and the names given
   * that match no tag the caller can see, as given. A name on an entry the
   * caller can't open is reported exactly like a name on no entry at all.
   */
  tags?: { recognised: string[]; filteredBy: string[]; notRecognised: string[] };
}

/**
 * A note for every reason the index can give. Taking a Record means a reason
 * added to KeywordOnlyReason without a note here fails the type check instead
 * of reaching the caller as an empty note.
 */
function notesByReason(notes: Record<KeywordOnlyReason, string>): ReadonlyMap<KeywordOnlyReason, string> {
  return new Map(Object.entries(notes) as Array<[KeywordOnlyReason, string]>);
}

const KEYWORD_NOTES: ReadonlyMap<KeywordOnlyReason, string> = notesByReason({
  unavailable: 'Meaning search is unavailable right now, so this is a keyword answer.',
  person_limit: 'You have reached the limit on meaning questions for now, so this is a keyword answer.',
  busy: 'Meaning search is busy right now, so this is a keyword answer.',
  deadline: 'Meaning search took too long, so this is a keyword answer.',
  sites_loading: 'Meaning search over sites is not ready yet, so this is a keyword answer. Ask again in a minute or two.',
  nothing_indexed: 'Nothing you can search is in the meaning index yet, so this is a keyword answer.',
});

const NO_ANSWER_NOTES: ReadonlyMap<KeywordOnlyReason, string> = notesByReason({
  unavailable: 'Meaning search is unavailable right now, so there is no answer.',
  person_limit: 'You have reached the limit on meaning questions for now, so there is no answer.',
  busy: 'Meaning search is busy right now, so there is no answer.',
  deadline: 'Meaning search took too long, so there is no answer.',
  sites_loading: 'Meaning search over sites is not ready yet, so there is no answer. Ask again in a minute or two.',
  nothing_indexed: 'Nothing you can search is in the meaning index yet, so there is no answer.',
});

const TAGS_UNAVAILABLE_NOTE = 'Tags could not be read just now, so none were used.';
const TAGS_NOT_RECOGNISED_NOTE = 'Some tag names given match no tag you can see, so they were not used.';
const TAGS_FILLED_NOTE = 'Results with tagMatch false do not carry the tags filtered by. They fill out the answer.';

/** A searched partition whose last success is older than this is named as stale. It is still searched. */
export const STALE_AFTER_MS = 3 * 60 * 60 * 1000;

const STALE_NOTE = 'Some of what was searched last synced more than three hours ago, so recent changes there may be missing.';
const FIRST_PASS_NOTE = 'Your mailbox is still being indexed for the first time, so search by meaning may miss some of it.';

const INCOMPLETE_NOTE = 'Some items could not be checked just now, so this answer may be incomplete. Asking again later may find more.';

/**
 * What the answer says about the partitions find searched, from find's own
 * report and nothing fetched for it. Each site asked about gets its own age;
 * one find didn't report on has no age to give and is left out. Staleness is worked out from the last
 * success as given: a site's is rounded down to the hour, so a site can be
 * named stale up to an hour early, never late. A partition that has never
 * synced has no age to judge and isn't named stale; its null last success
 * says so.
 */
function indexReport(reports: readonly PartitionReport[], asked: readonly Partition[], now: number): MeaningIndexReport {
  const searched = reports.filter((r) => r.searched);
  const times = searched.map((r) => r.lastSuccess).filter((t): t is string => t !== null).sort();
  const stale = (r: PartitionReport): boolean => r.searched && r.lastSuccess !== null && now - Date.parse(r.lastSuccess) > STALE_AFTER_MS;
  const index: MeaningIndexReport = {
    partitionsSearched: searched.length,
    partitionsNotSearched: reports.length - searched.length,
    oldestSync: searched.some((r) => r.lastSuccess === null) ? null : (times[0] ?? null),
    sites: asked.flatMap((p) => {
      if (p.kind !== 'site') return [];
      const r = reports.find((x) => x.partition.kind === 'site' && x.partition.site === p.site);
      return r ? [{ site: p.site, searched: r.searched, lastSuccess: r.lastSuccess, stale: stale(r) }] : [];
    }),
  };
  const own = reports.find((r) => r.partition.kind === 'mailbox');
  if (own) {
    index.mailbox = {
      searched: own.searched,
      lastSuccess: own.lastSuccess,
      stale: stale(own),
      coverage: own.coverage ?? null,
      firstPass: own.firstPass ?? 'running',
    };
  }
  return index;
}

function lower(id: string): string {
  return id.toLowerCase();
}

function graphStatus(err: unknown): number | undefined {
  if (err instanceof GraphError) return err.statusCode;
  const s = (err as { statusCode?: unknown } | null)?.statusCode;
  return typeof s === 'number' ? s : undefined;
}

/** Whether a site opens for this caller, cached for five minutes. A throttled check is not cached. */
async function siteOpensFor(ctx: MeaningContext, siteId: string, now: number): Promise<boolean | 'unknown'> {
  const key = `${ctx.tenantId}:${ctx.session.userId}:${siteId}`;
  const hit = siteOpens.get(key);
  if (hit && now - hit.at < SITE_OPEN_CACHE_MS) return hit.opens;
  try {
    const site = (await ctx.graph.api(`/sites/${siteId}`).select('id').get()) as { id?: string };
    const opens = site?.id === siteId;
    siteOpens.set(key, { opens, at: now });
    return opens;
  } catch (err) {
    const status = graphStatus(err);
    if (status === 403 || status === 404) {
      siteOpens.set(key, { opens: false, at: now });
      return false;
    }
    return 'unknown';
  }
}

async function mapLimit<T, R>(items: readonly T[], limit: number, fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let next = 0;
  await Promise.all(Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into local arrays
      out[i] = await fn(items[i]);
    }
  }));
  return out;
}

/**
 * The partitions for this caller, built from the session alone. A site the
 * check couldn't settle (throttled) is left out and marks the answer
 * incomplete.
 */
async function buildPartitions(ctx: MeaningContext, parsed: Parsed, now: number): Promise<{ partitions: Partition[]; incomplete: boolean }> {
  const partitions: Partition[] = [];
  let incomplete = false;
  if (ctx.mailAllowed && parsed.includeMail && (await enrolment.mailboxEnrolled(ctx.tenantId, ctx.session.userId))) {
    partitions.push({ kind: 'mailbox', owner: lower(ctx.session.userId) });
  }
  if (!ctx.sitesAllowed) return { partitions, incomplete };

  // On the allow-list by id: an empty list allows every site to a person browsing, but never widens the index.
  const allowList = new Set(ctx.tenantAllowedSites.map((s) => s.id));
  const keySites = ctx.session.agentKey?.policy.allowedSites ?? [];
  const keyList = keySites.length > 0 ? new Set(keySites.map((s) => s.id)) : null;
  const named = parsed.siteIds ? new Set(parsed.siteIds) : null;
  const eligible = (await enrolment.enrolledSites(ctx.tenantId)).filter(
    (id) => allowList.has(id) && (!keyList || keyList.has(id)) && (!named || named.has(id)),
  );
  const opens = await mapLimit([...new Set(eligible)], READ_CONCURRENCY, (id) => siteOpensFor(ctx, id, now));
  const sites = eligible.filter((_, i) => {
    // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
    const o = opens[i];
    if (o === 'unknown') incomplete = true;
    return o === true;
  });
  if (sites.length > MAX_SITES_PER_QUESTION) {
    throw new MeaningRefusal('too_many_sites', `this question would search ${sites.length} sites, more than ${MAX_SITES_PER_QUESTION}. Name the sites to search in siteIds.`);
  }
  for (const site of sites) partitions.push({ kind: 'site', site });
  return { partitions, incomplete };
}

// ── Keyword search ──

const STOP_WORDS = new Set([
  'a', 'an', 'and', 'are', 'as', 'at', 'be', 'but', 'by', 'can', 'did', 'do', 'does', 'for', 'from', 'has', 'have', 'how', 'i',
  'if', 'in', 'into', 'is', 'it', 'its', 'me', 'my', 'of', 'on', 'or', 'our', 'so', 'than', 'that', 'the', 'their', 'them',
  'there', 'these', 'they', 'this', 'those', 'to', 'us', 'was', 'we', 'were', 'what', 'when', 'where', 'which', 'who', 'whom',
  'why', 'will', 'with', 'would', 'you', 'your', 'about', 'any', 'all', 'anything', 'everything', 'ever', 'been', 'told', 'said',
]);

/** The question's words, lower case, in order: letters and digits only, without common words. */
export function wordsOf(text: string): string[] {
  return (text.toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? []).filter((w) => w.length > 1 && !STOP_WORDS.has(w));
}

/** At most MAX_MATCH_TERMS distinct words from the question, for keyword search. */
function keywordTerms(question: string): string[] {
  return [...new Set(wordsOf(question))].slice(0, MAX_MATCH_TERMS);
}

interface Hit {
  target: ReadTarget;
  key: string;
}

function targetKey(t: ReadTarget): string {
  return t.type === 'message' ? `m:${t.messageId}` : `f:${t.siteId}/${t.driveId}/${t.itemId}`;
}

async function keywordHits(ctx: MeaningContext, parsed: Parsed, readableSites: ReadonlySet<string> | null): Promise<{ hits: Hit[]; incomplete: boolean }> {
  const terms = keywordTerms(parsed.question);
  if (terms.length === 0) return { hits: [], incomplete: false };
  let incomplete = false;
  const runs: Array<Promise<Hit[]>> = [];

  if (ctx.mailAllowed && parsed.includeMail) {
    runs.push(
      // Immutable ids, the form the index holds, so a message both searches find merges into one item.
      searchMail(withImmutableIds(ctx.graph), { base: '/me', q: terms.join(' '), match: 'any', since: parsed.from, maxResults: KEYWORD_HITS })
        .then((outcome) => outcome.messages
          .filter((m) => typeof m.id === 'string')
          .map((m): Hit => {
            const target: ReadTarget = { type: 'message', messageId: m.id as string };
            return { target, key: targetKey(target) };
          }))
        .catch(() => {
          incomplete = true;
          return [];
        }),
    );
  }

  if (ctx.sitesAllowed) {
    // Each word is its own quoted phrase, so only the ORs between them are KQL.
    const queryString = terms.map((t) => `"${sanitizeKqlPhrase(t).trim()}"`).join(' OR ');
    const body = { requests: [{ entityTypes: ['driveItem'], fields: ['id', 'parentReference'], query: { queryString }, from: 0, size: KEYWORD_HITS }] };
    runs.push(
      (ctx.graph.api('/search/query').post(body) as Promise<{ value?: Array<{ hitsContainers?: Array<{ hits?: Array<{ resource?: { id?: string; parentReference?: { siteId?: string; driveId?: string } } }> }> }> }>)
        .then((result) => {
          const out: Hit[] = [];
          for (const h of result.value?.[0]?.hitsContainers?.[0]?.hits ?? []) {
            const siteId = h.resource?.parentReference?.siteId;
            const driveId = h.resource?.parentReference?.driveId;
            const itemId = h.resource?.id;
            if (!siteId || !driveId || !itemId) continue;
            if (readableSites && !readableSites.has(siteId)) continue;
            const target: ReadTarget = { type: 'file', siteId, driveId, itemId };
            out.push({ target, key: targetKey(target) });
          }
          return out;
        })
        .catch(() => {
          incomplete = true;
          return [];
        }),
    );
  }

  const lists = await Promise.all(runs);
  // Interleave mail and files by rank, so neither crowds out the other.
  const hits: Hit[] = [];
  for (let i = 0; lists.some((l) => i < l.length); i++) {
    // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into local arrays
    for (const l of lists) if (i < l.length) hits.push(l[i]);
  }
  return { hits, incomplete };
}

// ── Merging ──

interface Merged {
  key: string;
  target: ReadTarget;
  index?: Candidate;
  foundBy: Array<'meaning' | 'keyword'>;
  score: number;
}

/** The read target an index candidate names. Mail is read from the caller's own mailbox, a file from its site's drive. */
function candidateTarget(c: Candidate): ReadTarget {
  if (c.partition.kind === 'mailbox') return { type: 'message', messageId: c.itemId };
  const driveId = c.source.kind === 'drive' ? c.source.driveId : '';
  return { type: 'file', siteId: c.partition.site, driveId, itemId: c.itemId };
}

/** Reciprocal rank fusion: an item's score is the sum of 1/(60 + rank) over the lists it is in. */
export function mergeByRank(candidates: readonly Candidate[], keyword: readonly Hit[]): Merged[] {
  const byKey = new Map<string, Merged>();
  let rank = 0;
  for (const c of candidates) {
    const target = candidateTarget(c);
    const key = targetKey(target);
    if (byKey.has(key)) continue; // A later chunk of the same item: the best one is already in.
    rank++;
    byKey.set(key, { key, target, index: c, foundBy: ['meaning'], score: 1 / (60 + rank) });
  }
  keyword.forEach((h, i) => {
    const existing = byKey.get(h.key);
    const score = 1 / (60 + i + 1);
    if (existing) {
      existing.score += score;
      existing.foundBy.push('keyword');
    } else {
      byKey.set(h.key, { key: h.key, target: h.target, foundBy: ['keyword'], score });
    }
  });
  return [...byKey.values()].sort((a, b) => b.score - a.score);
}

// ── Passages ──

/** The chunk sharing most distinct words with the question; the earliest on a tie. */
function closestChunk(chunks: readonly TextChunk[], question: string): TextChunk {
  const wanted = new Set(wordsOf(question));
  let best = chunks[0];
  let bestScore = -1;
  for (const c of chunks) {
    const seen = new Set(wordsOf(c.text));
    let score = 0;
    for (const w of wanted) if (seen.has(w)) score++;
    if (score > bestScore) {
      best = c;
      bestScore = score;
    }
  }
  return best;
}

function passageOf(item: LiveItem, merged: Merged, reports: readonly PartitionReport[], question: string): MeaningResult['passage'] {
  const chunks = item.chunks;
  if (!chunks || chunks.length === 0) return null;
  const c = merged.index;
  if (!c) {
    const k = closestChunk(chunks, question);
    return { chunk: k.number, text: k.text };
  }
  // A file changed after its partition's last sync may cut differently now. Mail bodies don't change.
  const report = reports.find((r) => r.partition.kind === c.partition.kind && (r.partition.kind === 'mailbox' || (c.partition.kind === 'site' && r.partition.site === c.partition.site)));
  const changed = item.type === 'file' && (!report?.lastSuccess || item.lastModifiedDateTime > report.lastSuccess);
  const atNumber = chunks.find((k) => k.number === c.chunk);
  if (atNumber && !changed) return { chunk: atNumber.number, text: atNumber.text };
  const k = closestChunk(chunks, question);
  return { chunk: k.number, text: k.text, changedSinceIndexed: true };
}

function toResult(item: LiveItem, merged: Merged, reports: readonly PartitionReport[], question: string, filtering: boolean): MeaningResult {
  const passage = passageOf(item, merged, reports, question);
  const result: MeaningResult = item.type === 'message'
    ? {
      type: 'message', messageId: item.messageId, subject: item.subject, from: item.from, receivedDateTime: item.receivedDateTime,
      webLink: item.webLink, passage, foundBy: merged.foundBy,
    }
    : {
      type: 'file', siteId: item.siteId, driveId: item.driveId, itemId: item.itemId, name: item.name,
      lastModifiedDateTime: item.lastModifiedDateTime, author: item.author, webUrl: item.webUrl, passage, foundBy: merged.foundBy,
    };
  // Only the index knows an item's tags. A keyword hit is never claimed to carry one.
  if (filtering) result.tagMatch = merged.index?.tagMatch === true;
  return result;
}

/** Items carrying a tag filtered by come first, in merged order; the rest follow and fill out the answer. */
function tagMatchesFirst(merged: readonly Merged[]): Merged[] {
  return [...merged.filter((m) => m.index?.tagMatch === true), ...merged.filter((m) => m.index?.tagMatch !== true)];
}

function itemDate(item: LiveItem): string {
  return item.type === 'message' ? item.receivedDateTime : item.lastModifiedDateTime;
}

/** The groups an item counts against for the per-source cap. */
function groupsOf(item: LiveItem, key: string): string[] {
  if (item.type === 'file') return [`doc:${key}`];
  const out = [`doc:${key}`];
  if (item.from) out.push(`from:${item.from.toLowerCase()}`);
  if (item.conversationId) out.push(`thread:${item.conversationId}`);
  return out;
}

/** Up to MAX_RESULTS, at most PER_SOURCE_CAP per group in the first pass, the rest filled in order. */
function diversify<T extends { item: LiveItem; merged: Merged }>(passed: readonly T[]): T[] {
  const counts = new Map<string, number>();
  const first: T[] = [];
  const held: T[] = [];
  for (const p of passed) {
    const groups = groupsOf(p.item, p.merged.key);
    if (groups.some((g) => (counts.get(g) ?? 0) >= PER_SOURCE_CAP)) {
      held.push(p);
      continue;
    }
    for (const g of groups) counts.set(g, (counts.get(g) ?? 0) + 1);
    first.push(p);
  }
  const chosen = new Set([...first, ...held].slice(0, MAX_RESULTS));
  // Keep the merged order among those chosen.
  return passed.filter((p) => chosen.has(p));
}

function partitionKey(p: Partition): string {
  return p.kind === 'mailbox' ? `mailbox:${p.owner}` : `site:${p.site}`;
}

function resourceOf(t: ReadTarget): string {
  return t.type === 'message' ? `message/${t.messageId}` : `${t.siteId}/${t.driveId}/${t.itemId}`;
}

const TAG_LIST_NOT_PERMITTED: TagListRead = { ok: false, reason: 'not_permitted' };

/**
 * Whether this caller and key may read the tag list: SharePoint open to them,
 * and the list's site in the site allow-list in force (the tenant's, narrowed
 * by the key's picks; empty means every site). The key's services and sites
 * only ever narrow what the person's own sign-in could read.
 */
function tagListPermitted(ctx: MeaningContext, location: TagListLocation | null, allowedSites: AgentKeySitePick[]): boolean {
  if (!ctx.sitesAllowed) return false;
  if (!location) return true;
  return allowedSites.length === 0 || allowedSites.some((s) => s.id === location.siteId);
}

/**
 * eval_search's context: tags only when the caller asks for them with
 * `useTags: true`, and only while the tag settings are on. Asking for tags
 * with them off, or naming tags without asking for them, is refused rather
 * than ignored, so an evaluation never reads a run without tags as one with.
 */
function evalContext(args: MeaningArgs, ctx: MeaningContext): MeaningContext {
  if (args.useTags !== undefined && typeof args.useTags !== 'boolean') {
    throw new MeaningRefusal('bad_argument', 'useTags must be true or false.');
  }
  const useTags = args.useTags === true;
  if (useTags && ctx.tags === undefined) {
    throw new MeaningRefusal('bad_argument', 'tags are off on this server, so useTags must be false.');
  }
  if (!useTags && args.tags !== undefined && args.tags !== null) {
    throw new MeaningRefusal('bad_argument', 'tags are used only with useTags: true.');
  }
  if (useTags) return ctx;
  const { tags: _off, ...rest } = ctx;
  return rest;
}

/**
 * Answer one question. Throws MeaningRefusal for a call it won't answer at
 * all; every other outcome is an answer, by meaning and keyword or by keyword
 * alone with the reason.
 */
export async function searchByMeaning(args: MeaningArgs, callerCtx: MeaningContext): Promise<MeaningAnswer> {
  const mode: MeaningMode = callerCtx.mode ?? 'search_by_meaning';
  const evaluation = mode === 'eval_search';
  const ctx = evaluation ? evalContext(args, callerCtx) : callerCtx;
  const now = (ctx.now ?? Date.now)();
  const parsed = parseArgs(args, ctx.tags !== undefined);
  if (!ctx.mailAllowed && !ctx.sitesAllowed) {
    throw new MeaningRefusal('no_service', `${mode} needs mail or SharePoint, and neither is on for you and this key.`);
  }

  // Sites a keyword hit may come from: the live path's allow-list, narrowed by the key and by the caller.
  const narrowed = narrowAllowedSites(ctx.tenantAllowedSites, ctx.session.agentKey);
  let readableSites: Set<string> | null = narrowed.length > 0 ? new Set(narrowed.map((s) => s.id)) : null;
  if (parsed.siteIds) readableSites = new Set(parsed.siteIds.filter((id) => !readableSites || readableSites.has(id)));

  // The tag list is read as the caller, so Microsoft 365 returns only the entries they can open.
  // It is SharePoint content, so it is read only when SharePoint is open to this caller and key and
  // the list's site is in the sites they may see; otherwise tags are unavailable, as for a failed read.
  const tagListRead = ctx.tags
    ? tagListPermitted(ctx, ctx.tags.location, narrowed)
      ? readTagList(ctx.graph, ctx.tags.location, 'caller', AbortSignal.timeout(CALLER_READ_TIMEOUT_MS))
      : Promise.resolve(TAG_LIST_NOT_PERMITTED)
    : null;
  const [{ partitions, incomplete: partitionsIncomplete }, tagList] = await Promise.all([buildPartitions(ctx, parsed, now), tagListRead]);
  let incomplete = partitionsIncomplete;
  const recognised = tagList?.ok ? tagsInQuestion(parsed.question, tagList.entries) : [];
  const named = tagList?.ok && parsed.tags ? resolveTagNames(parsed.tags, tagList.entries) : { entries: [], notRecognised: [] };
  const filtering = named.entries.length > 0;

  // Ask the backend and keyword search together; each is bounded on its own.
  const meaning = (async (): Promise<FindOutcome> => {
    if (!ctx.backend) return { ok: false, fallback: 'unavailable' };
    if (partitions.length === 0) return { ok: false, fallback: 'nothing_indexed' };
    const verdict = await takeQuestion(ctx.tenantId, ctx.session.userId, now);
    if (verdict === 'limited') return { ok: false, fallback: 'person_limit' };
    if (verdict === 'unavailable') return { ok: false, fallback: 'unavailable' };
    const dates = parsed.from || parsed.to ? { ...(parsed.from ? { from: parsed.from } : {}), ...(parsed.to ? { to: parsed.to } : {}) } : undefined;
    return ctx.backend.find({
      person: lower(ctx.session.userId), question: parsed.question, partitions, dates,
      ...(recognised.length > 0 ? { boostTags: recognised.map((e) => e.number) } : {}),
      ...(filtering ? { filterTags: named.entries.map((e) => e.number) } : {}),
    }, AbortSignal.timeout(FIND_TIMEOUT_MS));
  })();
  const noKeyword = Promise.resolve({ hits: [] as Hit[], incomplete: false });
  const [found, keyword] = await Promise.all([meaning, evaluation ? noKeyword : keywordHits(ctx, parsed, readableSites)]);
  if (!found.ok && 'refusal' in found) {
    throw found.refusal === 'question_too_long'
      ? new MeaningRefusal('question_too_long', `question is longer than ${QUESTION_MAX_CHARS} characters. Ask it more briefly.`)
      : new MeaningRefusal('too_many_sites', `name at most ${MAX_SITES_PER_QUESTION} sites in siteIds.`);
  }
  incomplete ||= keyword.incomplete;

  const candidates = found.ok ? found.candidates : [];
  const reports = found.ok ? found.partitions : [];
  const merged = filtering ? tagMatchesFirst(mergeByRank(candidates, keyword.hits)) : mergeByRank(candidates, keyword.hits);

  // Live reads: the best READ_PASS, then the next READ_PASS once if too few passed.
  const reader = new LiveReader({
    graph: ctx.graph,
    tenantId: ctx.tenantId,
    session: ctx.session,
    mailAllowed: ctx.mailAllowed && parsed.includeMail,
    sitesAllowed: ctx.sitesAllowed,
    readableSites,
  });
  const indexSites = new Set(partitions.filter((p): p is Extract<Partition, { kind: 'site' }> => p.kind === 'site').map((p) => p.site));
  const passed: Array<{ item: LiveItem; merged: Merged }> = [];
  const forgets = new Map<string, { partition: Partition; items: ForgetItem[] }>();
  const inWindow = (item: LiveItem): boolean => {
    const d = itemDate(item);
    return (!parsed.from || d >= parsed.from) && (!parsed.to || d <= parsed.to);
  };

  const readOne = async (m: Merged): Promise<void> => {
    let outcome;
    // An index hit is read only within the partition it came from: a site the index named that isn't in the list is never read.
    if (m.index && m.index.partition.kind === 'site' && !indexSites.has(m.index.partition.site)) {
      outcome = { ok: false as const, code: 'key_or_personal_rule' as LiveReadCode };
    } else {
      outcome = await reader.read(m.target);
    }
    if (outcome.ok) {
      if (inWindow(outcome.item)) passed.push({ item: outcome.item, merged: m });
      return;
    }
    const rule = liveReadRule(outcome.code);
    if (rule.incomplete) incomplete = true;
    logAccess({
      ...auditActor({ ...ctx.session, tenantId: ctx.tenantId }),
      operation: mode,
      resource: resourceOf(m.target),
      result: 'denied',
      reason: `live read refused: ${outcome.code}${m.index ? ' (index hit)' : ''}`,
      source: 'mcp',
    });
    if (rule.forget && m.index) {
      const reason = outcome.code as ForgetItem['reason'];
      // The mail reason only for a mailbox: a site's item is never "not in your own mailbox".
      if (reason === 'not_in_own_mailbox' && m.index.partition.kind !== 'mailbox') return;
      const k = partitionKey(m.index.partition);
      const entry = forgets.get(k) ?? { partition: m.index.partition, items: [] };
      entry.items.push({ source: m.index.source, itemId: m.index.itemId, reason });
      forgets.set(k, entry);
    }
  };

  const order = new Map(merged.map((m, i) => [m.key, i]));
  const first = merged.slice(0, READ_PASS);
  await mapLimit(first, READ_CONCURRENCY, readOne);
  if (passed.length < MAX_RESULTS && merged.length > READ_PASS) {
    await mapLimit(merged.slice(READ_PASS, READ_PASS * 2), READ_CONCURRENCY, readOne);
  }
  passed.sort((a, b) => (order.get(a.merged.key) ?? 0) - (order.get(b.merged.key) ?? 0));

  if (ctx.backend && forgets.size > 0) {
    const backend = ctx.backend;
    await Promise.all([...forgets.values()].map((f) => backend.forget(f.partition, f.items)));
  }

  const results = diversify(passed).map((p) => toResult(p.item, p.merged, reports, parsed.question, filtering));
  const notes: string[] = [];
  const answer: MeaningAnswer = {
    results,
    count: results.length,
    answeredBy: evaluation ? (found.ok ? 'meaning' : 'none') : (found.ok ? 'meaning_and_keyword' : 'keyword'),
    notes,
  };
  if (!found.ok && evaluation) {
    answer.noAnswerReason = found.fallback;
    notes.push(NO_ANSWER_NOTES.get(found.fallback) ?? '');
  } else if (!found.ok) {
    answer.keywordOnlyReason = found.fallback;
    notes.push(KEYWORD_NOTES.get(found.fallback) ?? '');
  } else {
    answer.index = indexReport(reports, partitions, now);
    if (answer.index.mailbox?.stale || answer.index.sites.some((s) => s.stale)) notes.push(STALE_NOTE);
    if (answer.index.mailbox?.searched && answer.index.mailbox.firstPass === 'running') notes.push(FIRST_PASS_NOTE);
  }
  if (tagList) {
    answer.tags = { recognised: recognised.map((e) => e.name), filteredBy: named.entries.map((e) => e.name), notRecognised: named.notRecognised };
    if (!tagList.ok) notes.push(TAGS_UNAVAILABLE_NOTE);
    if (named.notRecognised.length > 0) notes.push(TAGS_NOT_RECOGNISED_NOTE);
    if (filtering && results.some((r) => r.tagMatch === false)) notes.push(TAGS_FILLED_NOTE);
  }
  if (incomplete) {
    answer.mayBeIncomplete = true;
    notes.push(INCOMPLETE_NOTE);
  }
  return answer;
}
