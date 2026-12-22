/**
 * The console's calls to the retrieval index (docs/index-console.md).
 *
 * The copy that answers people makes five calls here besides a question's
 * two: `status` (what the console shows, and the newest control record number
 * the index has applied), `opt_in` (an opt-in, a renewal or a site added),
 * `stop` and `clear` (clear and stop, clear and rebuild), and `clear_status`
 * (the counts for a clear already recorded). They go over the same transport
 * as `find`, with the same managed identity and the same protocol version.
 *
 * Every answer is checked field by field. One that doesn't fit, a transport
 * failure, or a timeout is `try_again` with the code `unavailable`: nothing in
 * it is believed. Each request that changes anything carries a request id, and
 * the index answers the same id with its first answer, so sending one again
 * after `try_again` is safe.
 */

import { httpsIndexTransport, INDEX_PROTOCOL_VERSION, majorOf, type IndexTransport } from '../meaningBackend.js';

/** A console call running longer is abandoned and treated as the index being unavailable. */
export const CONSOLE_CALL_TIMEOUT_MS = 10_000;

/** What a stop or a clear covers. */
export type IndexTarget = { kind: 'mailbox'; owner: string } | { kind: 'site'; site: string } | { kind: 'firm' };
/** What an opt-in turns on: one mailbox or one site. */
export type OptInTarget = Exclude<IndexTarget, { kind: 'firm' }>;
/** Who asked, for the index's control record. */
export interface Requester { kind: 'person' | 'administrator' | 'system'; id: string }
export type Viewer = { kind: 'person'; person: string } | { kind: 'administrator'; id: string };
export type OptInKind = 'opt_in' | 'renewal' | 'site_added';
export type ClearKind = 'stop' | 'rebuild';

/** The index's answer to stop, clear and clear_status. */
export interface ClearStatus {
  clearId: string;
  requestId: string;
  kind: ClearKind;
  target: IndexTarget;
  /** `done` once the record entry is written and the count is zero; `unfinished` when the entry couldn't be written. */
  state: 'in_progress' | 'done' | 'unfinished';
  /** The clear's number in the control record, once written. */
  record: number | null;
  countBefore: number;
  countAfter: number | null;
  /** When the last backup still holding the data expires. */
  backupExpiresAt: string | null;
}

export interface PartitionStatus {
  partition: OptInTarget;
  lastSuccess: string | null;
  lastError: string | null;
  /** Whole percent. Only on a person's own mailbox, and on a site for an administrator. */
  coverage?: number | null;
  firstPass?: 'running' | 'finished';
  /** On a site whose index the index hasn't read into memory yet, for an administrator. Never on a mailbox, and never false. */
  indexLoading?: true;
}

export interface SignalStatus {
  signal: string;
  state: 'ok' | 'alert';
  at: string | null;
}

export interface IndexStatus {
  partitions: PartitionStatus[];
  /** The newest control record entry the index has applied. An opt-in screen carries it. */
  newestRecord: number;
  signals?: SignalStatus[];
}

/** A call's outcome: its answer, or a refusal with its kind. A transport failure is `try_again` / `unavailable`. */
export type CallOutcome<T> = { ok: true; value: T } | { ok: false; kind: 'refused' | 'try_again'; code: string };

export interface IndexConsoleCalls {
  status(viewer: Viewer): Promise<CallOutcome<IndexStatus>>;
  optIn(input: { requestId: string; kind: OptInKind; target: OptInTarget; seenRecord: number; requestedBy: Requester }): Promise<CallOutcome<{ record: number }>>;
  stop(input: { requestId: string; target: IndexTarget; requestedBy: Requester }): Promise<CallOutcome<ClearStatus>>;
  clear(input: { requestId: string; target: IndexTarget; requestedBy: Requester }): Promise<CallOutcome<ClearStatus>>;
  clearStatus(input: { clearId: string; requestId: string }): Promise<CallOutcome<ClearStatus>>;
}

// ── Reading answers ──

const OBJECT_ID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const REQUEST_ID = /^[A-Za-z0-9._:-]{8,128}$/;
const ERROR_CODE = /^[a-z0-9_.]{1,64}$/;
const REFUSAL_CODE = /^[a-z_]{1,64}$/;
const TIME_PREFIX = /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d/;
const TIME_FRACTION = /^\.\d{1,3}$/;
const OUR_MAJOR = majorOf(INDEX_PROTOCOL_VERSION);

const UNAVAILABLE = { ok: false, kind: 'try_again', code: 'unavailable' } as const;

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === 'object' && v !== null && !Array.isArray(v);
}
function isCount(v: unknown, min = 0): v is number {
  return typeof v === 'number' && Number.isSafeInteger(v) && v >= min;
}
/** UTC, ISO 8601, to the second or the millisecond, ending in Z. */
function isTime(v: unknown): v is string {
  if (typeof v !== 'string' || v.length > 24 || !TIME_PREFIX.test(v) || !v.endsWith('Z')) return false;
  const fraction = v.slice(19, -1);
  return (fraction === '' || TIME_FRACTION.test(fraction)) && !Number.isNaN(Date.parse(v));
}
function isSite(v: unknown): v is string {
  return typeof v === 'string' && v.length > 0 && v.length <= 512;
}

function parseTarget(v: unknown): IndexTarget | null {
  if (!isObject(v)) return null;
  if (v.kind === 'mailbox' && typeof v.owner === 'string' && OBJECT_ID.test(v.owner)) return { kind: 'mailbox', owner: v.owner };
  if (v.kind === 'site' && isSite(v.site)) return { kind: 'site', site: v.site };
  if (v.kind === 'firm') return { kind: 'firm' };
  return null;
}

/** The refusal in an answer, or null when it isn't one. A refusal this server can't read is the index being unavailable. */
function refusalOf(answer: Record<string, unknown>): CallOutcome<never> | null {
  if (answer.ok !== false) return null;
  const r = answer.refusal;
  if (!isObject(r) || typeof r.code !== 'string' || !REFUSAL_CODE.test(r.code)) return UNAVAILABLE;
  if (r.kind !== 'refused' && r.kind !== 'try_again') return UNAVAILABLE;
  return { ok: false, kind: r.kind, code: r.code };
}

function envelope(answer: unknown): Record<string, unknown> | null {
  if (!isObject(answer) || majorOf(answer.contract) !== OUR_MAJOR) return null;
  return answer;
}

/**
 * Read a clear's answer. `expect` names the request (and, for `clear_status`,
 * the clear) it must be the answer to; an answer for another one is treated
 * as no answer, so it can never overwrite a request it doesn't belong to.
 */
export function readClearStatus(answer: unknown, expect: { requestId: string; clearId?: string }): CallOutcome<ClearStatus> {
  const a = envelope(answer);
  if (!a) return UNAVAILABLE;
  const refused = refusalOf(a);
  if (refused) return refused;
  if (a.ok !== true || typeof a.clearId !== 'string' || a.clearId.length === 0 || a.clearId.length > 128) return UNAVAILABLE;
  if (typeof a.requestId !== 'string' || !REQUEST_ID.test(a.requestId)) return UNAVAILABLE;
  // An answer for another request is not an answer to this one.
  if (a.requestId !== expect.requestId) return UNAVAILABLE;
  if (expect.clearId !== undefined && a.clearId !== expect.clearId) return UNAVAILABLE;
  if (a.kind !== 'stop' && a.kind !== 'rebuild') return UNAVAILABLE;
  const target = parseTarget(a.target);
  if (!target) return UNAVAILABLE;
  if (a.state !== 'in_progress' && a.state !== 'done' && a.state !== 'unfinished') return UNAVAILABLE;
  if (a.record !== null && !isCount(a.record, 1)) return UNAVAILABLE;
  if (!isCount(a.countBefore)) return UNAVAILABLE;
  if (a.countAfter !== null && !isCount(a.countAfter)) return UNAVAILABLE;
  if (a.backupExpiresAt !== null && !isTime(a.backupExpiresAt)) return UNAVAILABLE;
  return {
    ok: true,
    value: {
      clearId: a.clearId,
      requestId: a.requestId,
      kind: a.kind,
      target,
      state: a.state,
      record: a.record as number | null,
      countBefore: a.countBefore,
      countAfter: a.countAfter as number | null,
      backupExpiresAt: a.backupExpiresAt as string | null,
    },
  };
}

export function readOptInAnswer(answer: unknown, requestId: string): CallOutcome<{ record: number }> {
  const a = envelope(answer);
  if (!a) return UNAVAILABLE;
  const refused = refusalOf(a);
  if (refused) return refused;
  if (a.ok !== true || a.requestId !== requestId || !isCount(a.record, 1)) return UNAVAILABLE;
  return { ok: true, value: { record: a.record } };
}

export function readStatus(answer: unknown): CallOutcome<IndexStatus> {
  const a = envelope(answer);
  if (!a) return UNAVAILABLE;
  const refused = refusalOf(a);
  if (refused) return refused;
  if (a.ok !== true || !Array.isArray(a.partitions) || !isCount(a.newestRecord)) return UNAVAILABLE;
  const partitions: PartitionStatus[] = [];
  for (const raw of a.partitions) {
    if (!isObject(raw)) return UNAVAILABLE;
    const partition = parseTarget(raw.partition);
    if (!partition || partition.kind === 'firm') return UNAVAILABLE;
    if (raw.lastSuccess !== null && !isTime(raw.lastSuccess)) return UNAVAILABLE;
    if (raw.lastError !== null && (typeof raw.lastError !== 'string' || !ERROR_CODE.test(raw.lastError))) return UNAVAILABLE;
    const p: PartitionStatus = { partition, lastSuccess: raw.lastSuccess as string | null, lastError: raw.lastError as string | null };
    if ('coverage' in raw) {
      if (raw.coverage !== null && !(isCount(raw.coverage) && raw.coverage <= 100)) return UNAVAILABLE;
      p.coverage = raw.coverage as number | null;
    }
    if ('firstPass' in raw) {
      if (raw.firstPass !== 'running' && raw.firstPass !== 'finished') return UNAVAILABLE;
      p.firstPass = raw.firstPass;
    }
    if ('indexLoading' in raw) {
      if (raw.indexLoading !== true || partition.kind !== 'site') return UNAVAILABLE;
      p.indexLoading = true;
    }
    partitions.push(p);
  }
  const status: IndexStatus = { partitions, newestRecord: a.newestRecord };
  if (a.signals !== undefined) {
    if (!Array.isArray(a.signals)) return UNAVAILABLE;
    const signals: SignalStatus[] = [];
    for (const raw of a.signals) {
      if (!isObject(raw) || typeof raw.signal !== 'string' || !ERROR_CODE.test(raw.signal)) return UNAVAILABLE;
      if (raw.state !== 'ok' && raw.state !== 'alert') return UNAVAILABLE;
      if (raw.at !== null && !isTime(raw.at)) return UNAVAILABLE;
      signals.push({ signal: raw.signal, state: raw.state, at: raw.at as string | null });
    }
    status.signals = signals;
  }
  return { ok: true, value: status };
}

// ── The calls ──

export class IndexConsoleClient implements IndexConsoleCalls {
  constructor(private readonly transport: IndexTransport | null) {}

  private async call<T>(name: 'status' | 'opt_in' | 'stop' | 'clear' | 'clear_status', body: Record<string, unknown>, read: (answer: unknown) => CallOutcome<T>): Promise<CallOutcome<T>> {
    if (!this.transport) return UNAVAILABLE;
    let answer: unknown;
    try {
      answer = await this.transport(name, { contract: INDEX_PROTOCOL_VERSION, ...body }, AbortSignal.timeout(CONSOLE_CALL_TIMEOUT_MS));
    } catch {
      return UNAVAILABLE;
    }
    return read(answer);
  }

  status(viewer: Viewer): Promise<CallOutcome<IndexStatus>> {
    return this.call('status', { viewer }, readStatus);
  }

  optIn(input: { requestId: string; kind: OptInKind; target: OptInTarget; seenRecord: number; requestedBy: Requester }): Promise<CallOutcome<{ record: number }>> {
    return this.call('opt_in', { ...input }, (a) => readOptInAnswer(a, input.requestId));
  }

  stop(input: { requestId: string; target: IndexTarget; requestedBy: Requester }): Promise<CallOutcome<ClearStatus>> {
    return this.call('stop', { ...input }, (a) => readClearStatus(a, { requestId: input.requestId }));
  }

  clear(input: { requestId: string; target: IndexTarget; requestedBy: Requester }): Promise<CallOutcome<ClearStatus>> {
    return this.call('clear', { ...input }, (a) => readClearStatus(a, { requestId: input.requestId }));
  }

  clearStatus(input: { clearId: string; requestId: string }): Promise<CallOutcome<ClearStatus>> {
    return this.call('clear_status', { clearId: input.clearId }, (a) => readClearStatus(a, input));
  }
}

let override: IndexConsoleCalls | null = null;

/** The console's index client, over the transport the settings describe. */
export function indexConsoleCalls(): IndexConsoleCalls {
  return override ?? new IndexConsoleClient(httpsIndexTransport());
}

/** Test hook: answer the console's calls with `calls`. No argument puts back the real client. */
export function setIndexConsoleCallsForTests(calls?: IndexConsoleCalls): void {
  override = calls ?? null;
}

/** True when `outer` covers `inner`: the firm covers everything, otherwise the same mailbox or site. */
export function covers(outer: IndexTarget, inner: IndexTarget): boolean {
  if (outer.kind === 'firm') return true;
  if (outer.kind === 'mailbox') return inner.kind === 'mailbox' && inner.owner === outer.owner;
  return inner.kind === 'site' && inner.site === outer.site;
}
