/**
 * Backends for search_by_meaning (docs/search-by-meaning.md).
 *
 * A backend finds candidates and nothing else. It names items; it never
 * returns their text, and nothing it says reaches the caller until this
 * server has read the item again live, as the caller, with every control
 * applied (meaningLiveRead.ts). So a backend can be wrong, stale or
 * compromised without widening what anyone sees.
 *
 * Two backends are named. `index` talks to an outside retrieval index over
 * HTTPS with this app's managed identity. `work_iq` is a place for Microsoft's
 * Work IQ retrieval and is not built: choosing it gives the keyword answer
 * with the reason `unavailable`.
 *
 * The index protocol. Every call is a JSON POST to `{url}/{call}`, carrying
 * the protocol version in `contract` and a bearer token for the index's
 * audience. Two calls are used here: `find` (the question, the partitions
 * this server built, optional dates and tag numbers; answers ranked
 * candidates and a report per partition: its age, and for the asker's own
 * mailbox its coverage and first-pass state) and `forget` (items the live read showed must go, each with
 * its reason). An answer is `{ ok: true, ... }` or a refusal
 * `{ ok: false, refusal: { code, kind } }`. The answer is checked field by
 * field; anything that doesn't fit is treated as the index being unavailable.
 */

import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from './managedIdentity.js';

/**
 * The protocol version this server speaks: the version of the contract kit in
 * src/contract, which a test holds it to. An answer with another major version is refused.
 */
export const INDEX_PROTOCOL_VERSION = '8.0.0';

/** Longest question, in characters. */
export const QUESTION_MAX_CHARS = 1500;
/** Most sites one question may search, besides the caller's own mailbox. */
export const MAX_SITES_PER_QUESTION = 50;
/** Most candidates a backend returns. */
export const MAX_CANDIDATES = 50;
/** A find running longer is abandoned and the answer is by keyword. */
export const FIND_TIMEOUT_MS = 10_000;
/** A forget is best effort and never holds up an answer for longer than this. */
export const FORGET_TIMEOUT_MS = 3_000;
/** Most items in one forget call. */
export const MAX_FORGET_ITEMS = 50;
/**
 * Most bytes of an index answer this server reads, decompressed. A full find
 * answer (MAX_CANDIDATES candidates and a report per partition, every id at
 * its longest) is well under a quarter of it. A longer answer is the index
 * being unavailable, found while the body streams, before any of it is parsed.
 */
export const MAX_INDEX_ANSWER_BYTES = 1024 * 1024;

/** One partition of the index: the caller's own mailbox, or one site. */
export type Partition = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };

/** Where an item sits inside its partition: a mail folder of the mailbox, or a drive of the site. */
export type Placement = { kind: 'mail_folder'; folderId: string } | { kind: 'drive'; driveId: string };

export interface Candidate {
  partition: Partition;
  source: Placement;
  itemId: string;
  /** The chunk the backend matched, numbered as the live read cuts the text. */
  chunk: number;
  /** 1 is best. */
  rank: number;
  /** Only when the find named tags to filter by: whether the item carries one. */
  tagMatch?: boolean;
}

/** Whether a mailbox's first pass through the index has finished. Coverage means little before it has. */
export type FirstPass = 'running' | 'finished';

export interface PartitionReport {
  partition: Partition;
  /** False when the backend skipped it: being cleared, stopped, or never filled. */
  searched: boolean;
  /** The partition's last successful sync, or null. A site's is to the hour. */
  lastSuccess: string | null;
  /**
   * The asker's own mailbox only, never a site: its coverage as a whole
   * percent, null before anything readable was sent or when it wasn't
   * searched. The index gives it on a mailbox and never on a site.
   */
  coverage?: number | null;
  /** On exactly the partitions coverage is on. */
  firstPass?: FirstPass;
}

/** Why the answer is by keyword alone. A code the caller is shown. */
export type KeywordOnlyReason = 'unavailable' | 'person_limit' | 'busy' | 'deadline' | 'sites_loading' | 'nothing_indexed';

export type FindOutcome =
  | { ok: true; candidates: Candidate[]; partitions: PartitionReport[] }
  | { ok: false; fallback: KeywordOnlyReason }
  | { ok: false; refusal: 'question_too_long' | 'too_many_sites' };

export interface FindInput {
  /** The asking person's object id, lower case. */
  person: string;
  question: string;
  partitions: Partition[];
  dates?: { from?: string; to?: string };
  /** Numbers of tags recognised in the question, from entries the person can open. Items carrying one move up. */
  boostTags?: number[];
  /** Numbers of tags the agent named, from entries the person can open. Items carrying one come first. */
  filterTags?: number[];
}

/** The two refusal-table reasons after which the index is told to forget an item. */
export type ForgetReason = 'not_in_own_mailbox' | 'policy_blocked';

export interface ForgetItem {
  source: Placement;
  itemId: string;
  reason: ForgetReason;
}

export interface MeaningBackend {
  readonly name: BackendName;
  find(input: FindInput, signal: AbortSignal): Promise<FindOutcome>;
  /** Best effort. Never throws. */
  forget(partition: Partition, items: ForgetItem[]): Promise<void>;
}

export type BackendName = 'index' | 'work_iq';

/** The backend SEARCH_BY_MEANING_BACKEND names; `index` when unset. Anything else is null, which answers by keyword. */
export function configuredBackendName(): BackendName | null {
  const raw = (process.env.SEARCH_BY_MEANING_BACKEND ?? '').trim().toLowerCase();
  if (raw === '' || raw === 'index') return 'index';
  if (raw === 'work_iq') return 'work_iq';
  return null;
}

// ── The index ──

/**
 * The calls the copy that answers people makes: the two a question uses, and
 * the console's (services/indexConsole/indexCalls.ts).
 */
export type IndexCall = 'find' | 'forget' | 'opt_in' | 'stop' | 'clear' | 'clear_status' | 'status';

/** What carries one call to the index and returns its parsed JSON answer. Throws on any transport failure. */
export type IndexTransport = (call: IndexCall, body: Record<string, unknown>, signal: AbortSignal) => Promise<unknown>;

let credential: CachedTokenCredential | undefined;

/**
 * The transport the settings describe: HTTPS to SEARCH_BY_MEANING_INDEX_URL,
 * with a token for SEARCH_BY_MEANING_INDEX_AUDIENCE from the app's managed
 * identity (SEARCH_BY_MEANING_INDEX_IDENTITY_CLIENT_ID selects a
 * user-assigned one). Null when either required setting is missing.
 */
export function httpsIndexTransport(env: NodeJS.ProcessEnv = process.env): IndexTransport | null {
  const base = env.SEARCH_BY_MEANING_INDEX_URL?.trim();
  const audience = env.SEARCH_BY_MEANING_INDEX_AUDIENCE?.trim();
  if (!base || !audience) return null;
  let url: URL;
  try {
    url = new URL(base);
  } catch {
    return null;
  }
  // The index is reached over a private network, but a token still never travels in clear text.
  if (url.protocol !== 'https:') return null;
  const root = url.toString().replace(/\/+$/, '');
  credential ??= new CachedTokenCredential(new ContainerAppManagedIdentityCredential(env.SEARCH_BY_MEANING_INDEX_IDENTITY_CLIENT_ID?.trim() || undefined));
  const cred = credential;
  return async (call, body, signal) => {
    // The deadline covers the token too: a managed identity endpoint that stalls must not hold up the answer.
    const token = await untilAborted(cred.getToken(`${audience}/.default`), signal);
    const res = await fetch(`${root}/${call}`, {
      method: 'POST',
      headers: { 'content-type': 'application/json', authorization: `Bearer ${token.token}` },
      body: JSON.stringify(body),
      signal,
      redirect: 'error',
    });
    if (!res.ok) {
      await res.body?.cancel().catch(() => undefined);
      throw new Error(`index answered HTTP ${res.status}`);
    }
    return readBoundedJson(res, MAX_INDEX_ANSWER_BYTES);
  };
}

/** The answer is longer than this server reads. */
export class IndexAnswerTooLarge extends Error {}

/**
 * Parse a response's JSON body, reading at most `max` bytes of it. The bytes
 * are counted as they arrive (after fetch has decompressed them), so neither a
 * missing or false content-length nor a chunked body can raise the bound; past
 * it the body is cancelled and nothing is parsed.
 */
export async function readBoundedJson(res: Response, max: number): Promise<unknown> {
  const declared = Number(res.headers.get('content-length'));
  if (Number.isFinite(declared) && declared > max) {
    await res.body?.cancel().catch(() => undefined);
    throw new IndexAnswerTooLarge();
  }
  if (!res.body) throw new Error('index answered with no body');
  const reader = res.body.getReader();
  const parts: Uint8Array[] = [];
  let total = 0;
  for (;;) {
    const { done, value } = await reader.read();
    if (done) break;
    total += value.byteLength;
    if (total > max) {
      await reader.cancel().catch(() => undefined);
      throw new IndexAnswerTooLarge();
    }
    parts.push(value);
  }
  return JSON.parse(Buffer.concat(parts, total).toString('utf8')) as unknown;
}

/**
 * `work`, or a rejection as soon as `signal` aborts. The shared token cache's
 * request can't be cancelled for one caller, so it is raced instead; the next
 * caller still gets the token if it arrives.
 */
export function untilAborted<T>(work: Promise<T>, signal: AbortSignal): Promise<T> {
  if (signal.aborted) return Promise.reject(signal.reason);
  return new Promise<T>((resolve, reject) => {
    const onAbort = (): void => reject(signal.reason);
    signal.addEventListener('abort', onAbort, { once: true });
    work.then(
      (v) => {
        signal.removeEventListener('abort', onAbort);
        resolve(v);
      },
      (err: unknown) => {
        signal.removeEventListener('abort', onAbort);
        reject(err);
      },
    );
  });
}

const HOUR_MS = 60 * 60 * 1000;

const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const TIME_PREFIX = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/;
const TIME_FRACTION = /^\.\d{1,3}$/;

/** UTC, ISO 8601, to the second or the millisecond, ending in Z. */
function isTime(v: unknown): v is string {
  if (typeof v !== 'string' || v.length > 24 || !TIME_PREFIX.test(v) || !v.endsWith('Z')) return false;
  const fraction = v.slice(19, -1);
  return (fraction === '' || TIME_FRACTION.test(fraction)) && !Number.isNaN(Date.parse(v));
}

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}
function isText(v: unknown, max: number): v is string {
  return typeof v === 'string' && v.length > 0 && v.length <= max;
}
function isCount(v: unknown, min = 0): v is number {
  return typeof v === 'number' && Number.isInteger(v) && v >= min;
}

function samePartition(a: Partition, b: Partition): boolean {
  return a.kind === 'mailbox' ? b.kind === 'mailbox' && a.owner === b.owner : b.kind === 'site' && a.site === b.site;
}

function parsePartition(v: unknown): Partition | null {
  if (!isObject(v)) return null;
  if (v.kind === 'mailbox' && typeof v.owner === 'string' && OBJECT_ID.test(v.owner)) return { kind: 'mailbox', owner: v.owner };
  if (v.kind === 'site' && isText(v.site, 512)) return { kind: 'site', site: v.site };
  return null;
}

function parsePlacement(v: unknown, partition: Partition): Placement | null {
  if (!isObject(v)) return null;
  if (partition.kind === 'mailbox' && v.kind === 'mail_folder' && isText(v.folderId, 1024)) return { kind: 'mail_folder', folderId: v.folderId };
  if (partition.kind === 'site' && v.kind === 'drive' && isText(v.driveId, 1024)) return { kind: 'drive', driveId: v.driveId };
  return null;
}

export function majorOf(version: unknown): number | null {
  if (typeof version !== 'string' || version.length > 20) return null;
  const parts = version.split('.');
  if (parts.length !== 3 || !parts.every((p) => /^\d{1,6}$/.test(p))) return null;
  return Number(parts[0]);
}

const OUR_MAJOR = majorOf(INDEX_PROTOCOL_VERSION);

/** What a refusal from the index's find means here. Anything not listed is the index being unavailable. */
const FIND_REFUSALS: ReadonlyMap<string, FindOutcome> = new Map<string, FindOutcome>([
  ['question_too_long', { ok: false, refusal: 'question_too_long' }],
  ['too_many_partitions', { ok: false, refusal: 'too_many_sites' }],
  ['person_limit', { ok: false, fallback: 'person_limit' }],
  ['firm_busy', { ok: false, fallback: 'busy' }],
  ['throttled', { ok: false, fallback: 'busy' }],
  ['deadline', { ok: false, fallback: 'deadline' }],
  ['sites_loading', { ok: false, fallback: 'sites_loading' }],
]);

const UNAVAILABLE: FindOutcome = { ok: false, fallback: 'unavailable' };

/**
 * Read the index's answer to find. A candidate in a partition this server did
 * not send is dropped: the index can only suggest items in partitions built
 * from this caller's own session.
 */
export function readFindAnswer(answer: unknown, sent: readonly Partition[]): FindOutcome {
  if (!isObject(answer) || majorOf(answer.contract) !== OUR_MAJOR) return UNAVAILABLE;
  if (answer.ok === false) {
    const code = isObject(answer.refusal) ? answer.refusal.code : undefined;
    return (typeof code === 'string' && FIND_REFUSALS.get(code)) || UNAVAILABLE;
  }
  if (answer.ok !== true || !Array.isArray(answer.candidates) || !Array.isArray(answer.partitions)) return UNAVAILABLE;
  if (answer.candidates.length > MAX_CANDIDATES) return UNAVAILABLE;

  const candidates: Candidate[] = [];
  for (const raw of answer.candidates) {
    if (!isObject(raw)) return UNAVAILABLE;
    const partition = parsePartition(raw.partition);
    if (!partition) return UNAVAILABLE;
    const source = parsePlacement(raw.source, partition);
    if (!source || !isText(raw.itemId, 1024) || !isCount(raw.chunk) || !isCount(raw.rank, 1)) return UNAVAILABLE;
    if (raw.tagMatch !== undefined && typeof raw.tagMatch !== 'boolean') return UNAVAILABLE;
    if (!sent.some((p) => samePartition(p, partition))) continue;
    const candidate: Candidate = { partition, source, itemId: raw.itemId, chunk: raw.chunk, rank: raw.rank };
    if (typeof raw.tagMatch === 'boolean') candidate.tagMatch = raw.tagMatch;
    candidates.push(candidate);
  }
  candidates.sort((a, b) => a.rank - b.rank);

  const partitions: PartitionReport[] = [];
  for (const raw of answer.partitions) {
    if (!isObject(raw)) return UNAVAILABLE;
    const partition = parsePartition(raw.partition);
    if (!partition || typeof raw.searched !== 'boolean') return UNAVAILABLE;
    if (raw.lastSuccess !== null && !isTime(raw.lastSuccess)) return UNAVAILABLE;
    const lastSuccess = raw.lastSuccess as string | null;
    // Since 7.0.0 a mailbox carries its coverage and first-pass state and a site never does,
    // and a site's last success is to the hour. A report that breaks either is not the contract.
    if (partition.kind === 'mailbox') {
      if (!('coverage' in raw) || !(raw.coverage === null || (isCount(raw.coverage) && raw.coverage <= 100))) return UNAVAILABLE;
      if (raw.firstPass !== 'running' && raw.firstPass !== 'finished') return UNAVAILABLE;
    } else {
      if ('coverage' in raw || 'firstPass' in raw) return UNAVAILABLE;
      if (lastSuccess !== null && Date.parse(lastSuccess) % HOUR_MS !== 0) return UNAVAILABLE;
    }
    if (!sent.some((p) => samePartition(p, partition))) continue;
    const report: PartitionReport = { partition, searched: raw.searched, lastSuccess };
    if (partition.kind === 'mailbox') {
      report.coverage = raw.coverage as number | null;
      report.firstPass = raw.firstPass as FirstPass;
    }
    partitions.push(report);
  }
  return { ok: true, candidates, partitions };
}

export class IndexBackend implements MeaningBackend {
  readonly name = 'index' as const;

  constructor(private readonly transport: IndexTransport | null) {}

  async find(input: FindInput, signal: AbortSignal): Promise<FindOutcome> {
    if (!this.transport) return UNAVAILABLE;
    const body: Record<string, unknown> = {
      contract: INDEX_PROTOCOL_VERSION,
      person: input.person,
      question: input.question,
      partitions: input.partitions,
    };
    if (input.dates && (input.dates.from || input.dates.to)) body.dates = { ...input.dates };
    if (input.boostTags && input.boostTags.length > 0) body.boostTags = [...input.boostTags];
    if (input.filterTags && input.filterTags.length > 0) body.filterTags = [...input.filterTags];
    let answer: unknown;
    try {
      answer = await this.transport('find', body, signal);
    } catch {
      // Never the error's text: it may echo the request, and the request holds the question.
      return signal.aborted ? { ok: false, fallback: 'deadline' } : UNAVAILABLE;
    }
    return readFindAnswer(answer, input.partitions);
  }

  async forget(partition: Partition, items: ForgetItem[]): Promise<void> {
    if (!this.transport || items.length === 0) return;
    // One deadline for the whole forget, every batch and the token included.
    const signal = AbortSignal.timeout(FORGET_TIMEOUT_MS);
    for (let i = 0; i < items.length && !signal.aborted; i += MAX_FORGET_ITEMS) {
      const batch = items.slice(i, i + MAX_FORGET_ITEMS);
      try {
        await this.transport('forget', { contract: INDEX_PROTOCOL_VERSION, partition, items: batch }, signal);
      } catch (err) {
        // The index's own deadline removes what it isn't told about, so a lost forget costs time, not safety.
        console.warn('[searchByMeaning] forget did not reach the index:', err instanceof Error ? err.name : 'error');
      }
    }
  }
}

/** The place for Microsoft's Work IQ retrieval. Not built: every question is answered by keyword. */
export class WorkIqBackend implements MeaningBackend {
  readonly name = 'work_iq' as const;

  async find(): Promise<FindOutcome> {
    return UNAVAILABLE;
  }

  async forget(): Promise<void> {
    // Work IQ keeps no copy on this server's behalf, so there is nothing to tell it.
  }
}

/** The backend the settings choose, or null when SEARCH_BY_MEANING_BACKEND names none this server knows. */
export function configuredBackend(): MeaningBackend | null {
  const name = configuredBackendName();
  if (name === 'index') return new IndexBackend(httpsIndexTransport());
  if (name === 'work_iq') return new WorkIqBackend();
  return null;
}

/** Test hook: forget the cached managed identity credential. */
export function __resetMeaningBackendForTests(): void {
  credential = undefined;
}
