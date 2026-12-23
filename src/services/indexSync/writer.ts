/**
 * The sync copy's calls to the index writer (docs/index-sync.md).
 *
 * This server makes every call and the index makes none back. Each call is a
 * JSON POST to `{writer}/{call}` carrying the protocol version in `contract`
 * and a bearer token for the writer's audience from the sync copy's own
 * managed identity. The connection goes only to a private address: the agent
 * resolves the host on every connection and refuses one with any public
 * answer (privateAddress.ts), and follows no redirect.
 *
 * An answer is `{ ok: true, ... }` or a refusal `{ ok: false, refusal: { code,
 * kind } }`. Every answer is checked field by field before anything acts on
 * it. One that doesn't fit, or names another major version, is treated as the
 * index being unavailable, so a misbehaving index can only make the loop wait.
 */

import { Agent, request as httpsRequest } from 'node:https';
import { CachedTokenCredential, ContainerAppManagedIdentityCredential } from '../managedIdentity.js';
import { INDEX_PROTOCOL_VERSION, MAX_INDEX_ANSWER_BYTES } from '../meaningBackend.js';
import type { WriterSettings } from './config.js';
import { privateOnlyLookup } from './privateAddress.js';

/** The limits this server holds the index to, as the protocol fixes them. */
export const WRITER_LIMITS = {
  /** Most items in one write or one check result. */
  batchItems: 20,
  /**
   * Most items one due's list to check may name. The loop checks and answers
   * them in check results of at most batchItems each, in the order given, all
   * under the one lease, so a list longer than one batch isn't the index
   * misbehaving. A longer list doesn't fit the protocol, and the answer is
   * read as the index being unavailable.
   */
  checkItems: 200,
  /** How long due holds a partition. */
  holdSeconds: 600,
  /** The source list must be whole within this long of due handing out the work. */
  sourceListSeconds: 300,
  /** The index commits one part of the list within this long. */
  sourcePartSeconds: 10,
  /** Most sources in one part, and in a whole list. */
  sourcesPerPart: 5000,
  sourcesPerList: 50_000,
  /** Most partitions one due names as having an ended grant. */
  endedGrants: 10_000,
  /** Most items one presence check asks about. */
  presenceItems: 20,
  /** Most items one check_now names. */
  checkNowItems: 200,
  /** The items a presence check picks changed at least this long ago... */
  presenceChangedAfterHours: 1,
  /** ...and at most this long ago. */
  presenceChangedWithinDays: 30,
} as const;

/** Longest a single call to the writer may take, token included. */
export const WRITER_CALL_TIMEOUT_MS = 30_000;

export type SyncCall = 'due' | 'sources' | 'write' | 'check_results' | 'presence' | 'pinned_list_lost' | 'policy_revision' | 'check_now';

/** Carries one call and returns the parsed JSON answer. Throws on any transport failure. */
export type WriterTransport = (call: SyncCall, body: Record<string, unknown>, signal: AbortSignal) => Promise<unknown>;

// ── Transport ──

let credential: CachedTokenCredential | undefined;
let credentialFor: string | undefined;

/** Test hook: forget the cached managed identity credential. */
export function resetWriterCredentialForTests(): void {
  credential = undefined;
  credentialFor = undefined;
}

/**
 * The transport the settings describe. Every connection goes through an
 * agent whose lookup refuses a public answer; a URL whose host is an address
 * was already refused by the settings check unless the address is private.
 */
export function httpsWriterTransport(settings: WriterSettings): WriterTransport {
  if (credentialFor !== settings.identityClientId) {
    credential = new CachedTokenCredential(new ContainerAppManagedIdentityCredential(settings.identityClientId));
    credentialFor = settings.identityClientId;
  }
  const cred = credential as CachedTokenCredential;
  const agent = new Agent({ keepAlive: true, maxSockets: 8, lookup: privateOnlyLookup as never });
  const root = settings.url.toString().replace(/\/+$/, '');
  return async (call, body, signal) => {
    const token = await raceAbort(cred.getToken(`${settings.audience}/.default`), signal);
    const payload = Buffer.from(JSON.stringify(body), 'utf8');
    return new Promise<unknown>((resolve, reject) => {
      const req = httpsRequest(
        `${root}/${call}`,
        {
          method: 'POST',
          agent,
          signal,
          headers: {
            'content-type': 'application/json',
            'content-length': String(payload.length),
            authorization: `Bearer ${token.token}`,
          },
        },
        (res) => {
          const status = res.statusCode ?? 0;
          if (status < 200 || status >= 300) {
            res.resume();
            reject(new Error(`index writer answered HTTP ${status}`));
            return;
          }
          const declared = Number(res.headers['content-length']);
          if (Number.isFinite(declared) && declared > MAX_INDEX_ANSWER_BYTES) {
            res.destroy();
            reject(new Error('index writer answer too large'));
            return;
          }
          const parts: Buffer[] = [];
          let total = 0;
          res.on('data', (chunk: Buffer) => {
            total += chunk.length;
            if (total > MAX_INDEX_ANSWER_BYTES) {
              res.destroy();
              reject(new Error('index writer answer too large'));
              return;
            }
            parts.push(chunk);
          });
          res.on('end', () => {
            try {
              resolve(JSON.parse(Buffer.concat(parts, total).toString('utf8')) as unknown);
            } catch {
              reject(new Error('index writer answer is not JSON'));
            }
          });
          res.on('error', reject);
        },
      );
      req.on('error', reject);
      req.end(payload);
    });
  };
}

function raceAbort<T>(work: Promise<T>, signal: AbortSignal): Promise<T> {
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

// ── Shapes ──

export type PartitionRef = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string };
export type SourceRef = { kind: 'mail_folder'; folderId: string } | { kind: 'drive'; driveId: string };
export interface ItemRef { source: SourceRef; itemId: string }
export interface TagVersion { number: number; digest: string }

export interface Work {
  partition: PartitionRef;
  epoch: number;
  optInRecord: number;
  cursors: Array<{ source: SourceRef; cursor: string }>;
  check: ItemRef[];
  pinned: TagVersion | null;
  presenceCheck: boolean;
  lease: string;
  heldUntil: string;
}

export type Refusal = {
  code: string;
  kind: 'refused' | 'try_again';
  retryAfterSeconds?: number;
  /** On `tag_list_stale` only. */
  newest?: TagVersion | null;
};

/** What a call came back with: a result, a refusal, or nothing usable. */
export type Outcome<T> = { ok: true; result: T } | { ok: false; refusal: Refusal } | { ok: false; unavailable: true };

/**
 * Longest the loop waits on the index's word. A refusal may ask for up to a
 * day; the loop waits at most this long, more than one hold, so a busy index
 * sheds a whole round of work but one odd answer can't park a worker for a day.
 */
export const RETRY_AFTER_MAX_MS = 15 * 60_000;

/** The wait a refusal asks for before the next call, bounded, or null when it names none. */
export function retryAfterMs(outcome: Outcome<unknown>): number | null {
  if (outcome.ok || !('refusal' in outcome) || outcome.refusal.retryAfterSeconds === undefined) return null;
  return Math.min(outcome.refusal.retryAfterSeconds * 1000, RETRY_AFTER_MAX_MS);
}

/** The index is busy or couldn't answer: ask again later, not at once. */
export function isTryLater(outcome: Outcome<unknown>): boolean {
  if (outcome.ok) return false;
  if ('unavailable' in outcome) return true;
  return outcome.refusal.code === 'throttled' || outcome.refusal.code === 'unavailable';
}

const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const TIME_PREFIX = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/;
const TIME_FRACTION = /^\.\d{1,3}$/;
const DIGEST = /^[A-Za-z0-9_-]{16,128}$/;
const KNOWN_REFUSALS: ReadonlySet<string> = new Set([
  'version_unsupported', 'invalid_request', 'unavailable', 'throttled',
  'epoch_changed', 'target_stopped', 'lease_lost', 'tag_list_stale', 'source_list_late', 'source_list_over_limit',
]);

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}
function isText(v: unknown, max: number, min = 1): v is string {
  return typeof v === 'string' && v.length >= min && v.length <= max;
}
function isInt(v: unknown, min = 0): v is number {
  return typeof v === 'number' && Number.isSafeInteger(v) && v >= min;
}
/** UTC, ISO 8601, to the second or the millisecond, ending in Z. */
function isTime(v: unknown): v is string {
  if (typeof v !== 'string' || v.length > 24 || !TIME_PREFIX.test(v) || !v.endsWith('Z')) return false;
  const fraction = v.slice(19, -1);
  return (fraction === '' || TIME_FRACTION.test(fraction)) && !Number.isNaN(Date.parse(v));
}
function majorOf(v: unknown): number | null {
  if (typeof v !== 'string' || !/^\d{1,6}\.\d{1,6}\.\d{1,6}$/.test(v)) return null;
  return Number(v.split('.')[0]);
}
const OUR_MAJOR = majorOf(INDEX_PROTOCOL_VERSION);

export function parseVersion(v: unknown): TagVersion | null {
  if (!isObject(v) || !isInt(v.number, 1) || typeof v.digest !== 'string' || !DIGEST.test(v.digest)) return null;
  return { number: v.number, digest: v.digest };
}

function parsePartition(v: unknown): PartitionRef | null {
  if (!isObject(v)) return null;
  if (v.kind === 'mailbox' && typeof v.owner === 'string' && OBJECT_ID.test(v.owner)) return { kind: 'mailbox', owner: v.owner };
  if (v.kind === 'site' && isText(v.site, 512)) return { kind: 'site', site: v.site };
  return null;
}

/** A source of the kind its partition holds, or null. */
function parseSource(v: unknown, partition: PartitionRef): SourceRef | null {
  if (!isObject(v)) return null;
  if (partition.kind === 'mailbox' && v.kind === 'mail_folder' && isText(v.folderId, 1024)) return { kind: 'mail_folder', folderId: v.folderId };
  if (partition.kind === 'site' && v.kind === 'drive' && isText(v.driveId, 1024)) return { kind: 'drive', driveId: v.driveId };
  return null;
}

/** The answer's envelope: its version, then a result to read or a refusal. */
function envelope(answer: unknown): { result: Record<string, unknown> } | { refusal: Refusal } | null {
  if (!isObject(answer) || majorOf(answer.contract) !== OUR_MAJOR) return null;
  if (answer.ok === true) return { result: answer };
  if (answer.ok !== false || !isObject(answer.refusal)) return null;
  const r = answer.refusal;
  if (typeof r.code !== 'string' || !KNOWN_REFUSALS.has(r.code) || (r.kind !== 'refused' && r.kind !== 'try_again')) return null;
  const refusal: Refusal = { code: r.code, kind: r.kind };
  if (isInt(r.retryAfterSeconds) && r.retryAfterSeconds <= 86_400) refusal.retryAfterSeconds = r.retryAfterSeconds;
  if (r.code === 'tag_list_stale') {
    if (r.newest === null) refusal.newest = null;
    else {
      const newest = parseVersion(r.newest);
      if (!newest) return null;
      refusal.newest = newest;
    }
  }
  return { refusal };
}

/** Read a due answer's work, or null when it doesn't fit. */
export function parseWork(v: unknown): Work | null {
  if (!isObject(v)) return null;
  const partition = parsePartition(v.partition);
  if (!partition || !isInt(v.epoch, 1) || !isInt(v.optInRecord, 1)) return null;
  if (!Array.isArray(v.cursors) || !Array.isArray(v.check) || v.check.length > WRITER_LIMITS.checkItems) return null;
  if (typeof v.presenceCheck !== 'boolean' || !isText(v.lease, 128) || !isTime(v.heldUntil)) return null;
  const cursors: Work['cursors'] = [];
  const seen = new Set<string>();
  for (const c of v.cursors) {
    if (!isObject(c)) return null;
    const source = parseSource(c.source, partition);
    if (!source || !isText(c.cursor, 256)) return null;
    const key = sourceKey(source);
    // Two handles for one source can't both be the one to follow.
    if (seen.has(key)) return null;
    seen.add(key);
    cursors.push({ source, cursor: c.cursor });
  }
  const check: ItemRef[] = [];
  for (const i of v.check) {
    if (!isObject(i)) return null;
    const source = parseSource(i.source, partition);
    if (!source || !isText(i.itemId, 1024)) return null;
    check.push({ source, itemId: i.itemId });
  }
  let pinned: TagVersion | null = null;
  if (v.pinned !== null) {
    pinned = parseVersion(v.pinned);
    if (!pinned) return null;
  }
  return { partition, epoch: v.epoch, optInRecord: v.optInRecord, cursors, check, pinned, presenceCheck: v.presenceCheck, lease: v.lease, heldUntil: v.heldUntil };
}

export function sourceKey(source: SourceRef): string {
  return source.kind === 'mail_folder' ? `mail_folder:${source.folderId}` : `drive:${source.driveId}`;
}

// ── The calls ──

/** The fields every message after due carries back: the work it belongs to. */
export interface WorkFields {
  partition: PartitionRef;
  epoch: number;
  optInRecord: number;
  lease: string;
  policyRevision: number;
}

export function workFields(work: Work, policyRevision: number): WorkFields {
  return { partition: work.partition, epoch: work.epoch, optInRecord: work.optInRecord, lease: work.lease, policyRevision };
}

export type WriteItem =
  | {
      change: 'changed';
      itemId: string;
      contentVersion: string;
      itemDate: string;
      names: { title?: string; subject?: string; path?: string };
      chunks: Array<{ number: number; text: string }>;
      /** Files only: the text of the library columns named for tags. Never on mail. */
      columns?: string[];
    }
  | { change: 'without_text'; itemId: string; contentVersion: string; itemDate: string; reason: 'no_text' | 'too_large' | 'unreadable' }
  | { change: 'removed'; itemId: string };

export interface TagListOnWrite {
  version: TagVersion | null;
  entries: Array<{ number: number; name: string; otherNames: string[]; type: string; description: string }>;
}

export interface ListUpdateOnWrite {
  digest: string;
  replaces: TagVersion | null;
  entries: Array<{ number: number; type: string; namesDigest: string }>;
}

/** The sync copy's client for the index writer. Every method returns an Outcome and never throws. */
export class WriterClient {
  constructor(private readonly transport: WriterTransport, private readonly timeoutMs: number = WRITER_CALL_TIMEOUT_MS) {}

  private async send(call: SyncCall, body: Record<string, unknown>): Promise<{ result: Record<string, unknown> } | { refusal: Refusal } | null> {
    try {
      const answer = await this.transport(call, { contract: INDEX_PROTOCOL_VERSION, ...body }, AbortSignal.timeout(this.timeoutMs));
      return envelope(answer);
    } catch (err) {
      // Never the error's text in a log line: it may echo the request, and a write carries people's mail.
      console.warn(`[indexSync] ${call} did not reach the index writer:`, err instanceof Error ? err.name : 'error');
      return null;
    }
  }

  private async call<T>(call: SyncCall, body: Record<string, unknown>, read: (r: Record<string, unknown>) => T | null): Promise<Outcome<T>> {
    const got = await this.send(call, body);
    if (!got) return { ok: false, unavailable: true };
    if ('refusal' in got) return { ok: false, refusal: got.refusal };
    const result = read(got.result);
    return result === null ? { ok: false, unavailable: true } : { ok: true, result };
  }

  due(policyRevision: number, endedGrants: PartitionRef[]): Promise<Outcome<{ work: Work | null }>> {
    return this.call('due', { policyRevision, endedGrants }, (r) => {
      if (r.work === null) return { work: null };
      const work = parseWork(r.work);
      return work ? { work } : null;
    });
  }

  /**
   * A raised policy revision, sent before `due`. The answer names the highest
   * revision the index has been sent, which may be above this one. An answer
   * below it hasn't acknowledged this one, so it reads as unavailable and the
   * call is sent again.
   */
  policyRevision(revision: number): Promise<Outcome<{ revision: number }>> {
    return this.call('policy_revision', { revision }, (r) => (isInt(r.revision) && r.revision >= revision ? { revision: r.revision } : null));
  }

  sources(fields: WorkFields, part: number, last: boolean, overLimit: boolean, sources: SourceRef[]): Promise<Outcome<{ part: number }>> {
    return this.call('sources', { ...fields, part, last, overLimit, sources }, (r) => (r.part === part ? { part } : null));
  }

  write(
    fields: WorkFields,
    page: { source: SourceRef; fromCursor: string | null; cursor: string; more: boolean; tags: TagListOnWrite | null; listUpdate?: ListUpdateOnWrite; items: WriteItem[] },
  ): Promise<Outcome<{ written: number; removed: number; tagList: TagVersion | null }>> {
    const body: Record<string, unknown> = { ...fields, source: page.source, fromCursor: page.fromCursor, cursor: page.cursor, more: page.more, tags: page.tags, items: page.items };
    if (page.listUpdate) body.listUpdate = page.listUpdate;
    return this.call('write', body, (r) => {
      if (!isInt(r.written) || !isInt(r.removed)) return null;
      let tagList: TagVersion | null = null;
      if (page.listUpdate) {
        tagList = parseVersion(r.tagList);
        if (!tagList) return null;
      }
      return { written: r.written, removed: r.removed, tagList };
    });
  }

  checkResults(fields: WorkFields, confirmedAt: string, items: Array<ItemRef & { outcome: 'allowed' | 'removed' | 'try_again' }>): Promise<Outcome<{ confirmed: number; removed: number }>> {
    return this.call('check_results', { ...fields, confirmedAt, items }, (r) => (isInt(r.confirmed) && isInt(r.removed) ? { confirmed: r.confirmed, removed: r.removed } : null));
  }

  /**
   * The weekly presence check: which of `items` the index stores. The answer
   * names only items asked about, in the order asked; one naming anything
   * else doesn't fit and counts as the index being unavailable.
   */
  presence(fields: WorkFields, items: ItemRef[]): Promise<Outcome<{ stored: ItemRef[] }>> {
    return this.call('presence', { ...fields, items }, (r) => {
      if (!Array.isArray(r.stored) || r.stored.length > items.length) return null;
      const stored: ItemRef[] = [];
      let next = 0;
      for (const s of r.stored) {
        if (!isObject(s)) return null;
        const source = parseSource(s.source, fields.partition);
        if (!source || !isText(s.itemId, 1024)) return null;
        const at = items.findIndex((i, n) => n >= next && i.itemId === s.itemId && sourceKey(i.source) === sourceKey(source));
        if (at < 0) return null;
        next = at + 1;
        stored.push({ source, itemId: s.itemId });
      }
      return { stored };
    });
  }

  /**
   * Another system asked for these items, or every item of the partition when
   * `items` is null, to be checked now (indexSync/checkNow.ts). Made outside
   * any work, so it carries no work fields: the index marks them due, and the
   * check itself happens when due hands them out. Answers how many it marked.
   */
  checkNow(partition: PartitionRef, items: ItemRef[] | null): Promise<Outcome<{ marked: number }>> {
    return this.call('check_now', { partition, items }, (r) => (isInt(r.marked) ? { marked: r.marked } : null));
  }

  /**
   * The pinned version's list is gone and can't be read back: the loop doesn't keep it (a restart,
   * or a version older than those kept) and the list reads as another version now (work.ts,
   * prepareTags).
   */
  pinnedListLost(fields: WorkFields, pinned: TagVersion): Promise<Outcome<Record<string, never>>> {
    return this.call('pinned_list_lost', { ...fields, pinned }, () => ({}));
  }
}
