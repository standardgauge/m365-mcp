// A fake index: every call in the contract, answered in memory. It calls
// nothing.
//
// It keeps the control record's one order: a target is on only if its newest
// opt-in, renewal or site-added entry comes after every stop that covers it. It
// hands out one partition at a time to sync, holds it under a lease, and takes
// writes and check results only under the epoch, opt-in and lease it handed
// out, and only before the hold ends. It embeds with
// a toy hash of words, tags by name match and by library column, keeps only
// the vectors and numbers, and clears at once, so a clear is `done` in its
// first answer.
//
// It keeps tag list versions the way the contract says: numbered in the
// order it accepts them, never giving a number twice, and storing no tag
// whose number isn't on the newest. A nightly start pins a walk of every
// partition to the newest version when a name changed or an approved subject
// run waits, and a walk in it that outlives its hold carries on from the
// cursor it stored. It counts what status reports, answers status with the newest
// entry in its record, and marks the weekly presence check. check_now marks
// items, or a whole partition, due for checking: the next handing out lists
// them first, and hands that partition out before others.
//
// It keeps each partition's list of sources the way the contract says: parts
// under the lease they came with, a receipt for the list's progress that
// answers a resend the way it answered first, the whole list replaced only by
// the last part, and no write for the work until that list is whole under the
// write's policy revision. It holds the list to its limits: at most
// LIMITS.sourcesPerList sources in LIMITS.sourcePartsPerList parts, every part
// committed within LIMITS.sourceListSeconds of due, and the over-limit marker
// refused and recorded as the partition's last error. It records when the
// first pass finished: every source on the list has a cursor and no walk from
// the start running. Its switches, through the harness, are throttling,
// drills, the nightly start, and moving the clock during a part's
// transaction or stalling it past its limit.

import { createHash } from 'node:crypto';

import { refuse, refuseStale, takeRequest } from '../envelope';
import {
  INDEX_OPERATIONS,
  LIMITS,
  SUBJECT_TYPE,
  sameVersion,
  type Answer,
  type ApproveSubjectRunRequest,
  type ApproveSubjectRunResult,
  type CheckNowRequest,
  type CheckNowResult,
  type CheckResultsRequest,
  type CheckResultsResult,
  type ClearRequest,
  type ClearStatus,
  type DueRequest,
  type DueResult,
  type FindRequest,
  type FindResult,
  type ForgetRequest,
  type ForgetResult,
  type IndexOp,
  type ItemRef,
  type OptInRequest,
  type OptInResult,
  type PartitionRef,
  type PinnedListLostRequest,
  type PresenceRequest,
  type PresenceResult,
  type Refusal,
  type SourcesRequest,
  type SourcesResult,
  type Requester,
  type Source,
  type StatusRequest,
  type StatusResult,
  type StopRequest,
  type SubjectRun,
  type SubjectRunsResult,
  type TagVersion,
  type Target,
  type WithoutTextReason,
  type WriteRequest,
  type WriteResult,
  sourceFits,
  toHour,
} from '../schema';
import type { IndexHarness, IndexSide } from '../conformance/sides';
import { CONTRACT_VERSION } from '../version';
import { ManualClock } from './clock';

const DIMENSIONS = 32;
/** How long the last backup holding cleared data is kept, at most. */
const BACKUP_DAYS = 10;
const HOUR_MS = 3_600_000;
const DAY_MS = 86_400_000;

interface Row {
  readonly source: Source;
  readonly itemId: string;
  readonly chunk: number;
  readonly vector: readonly number[];
  readonly itemDateMs: number;
  tags: ReadonlySet<number>;
  /** When m365-mcp last confirmed that policy allows the item. */
  confirmedMs: number;
}

/** An item m365-mcp could read about and send no text for. */
interface Textless {
  readonly reason: WithoutTextReason;
  confirmedMs: number;
}

/** A source list's progress under one lease: what lets a resend be answered once, and an empty list leave a record. */
interface Receipt {
  readonly lease: string;
  /** The policy revision part 0 carried. Every later part, and every write, must carry it. */
  readonly revision: number;
  readonly part: number;
  /** Of the last part accepted: its number, `last`, its sources in order and its revision. */
  readonly digest: string;
  readonly last: boolean;
  readonly answer: SourcesResult;
}

interface Partition {
  readonly ref: PartitionRef;
  state: 'active' | 'stopped';
  epoch: number;
  lastSuccess: string | null;
  /** The code the last failed sync recorded, cleared by the next success. */
  lastError: string | null;
  rows: Row[];
  /** Items sent without text, by row key, for coverage. */
  textless: Map<string, Textless>;
  /** The stored handle for each folder or drive, by source key. */
  cursors: Map<string, { readonly source: Source; readonly cursor: string }>;
  /** Walks from the start still open, by source key: the items each has sent so far. */
  walks: Map<string, Set<string>>;
  /** The pinned walk each open walk from the start began in, by source key, when it began pinned. */
  walksPinned: Map<string, PinnedWalk>;
  heldUntilMs: number;
  /** The lease of the current handing out, or null when none is live. */
  lease: string | null;
  /** The version the current handing out is pinned to, or null for ordinary work. */
  leasePinned: TagVersion | null;
  /** The pinned walk the current handing out belongs to, or null for ordinary work. */
  leaseWalk: PinnedWalk | null;
  lastHandedMs: number;
  /** When it was first handed out, or turned on again. The weekly presence check counts from here until it has one. */
  firstHandedMs: number | null;
  lastPresenceMs: number | null;
  presenceMissing: number;
  /** When it was last turned on or emptied. Staleness counts from here or from its last success, whichever is later. */
  onSinceMs: number;
  /** The newest whole list of sources m365-mcp sent, by source key, or null before one arrived. */
  sourceList: Set<string> | null;
  /** The parts of a list still arriving under the current lease, by source key, in order. */
  parts: string[];
  receipt: Receipt | null;
  /** When the first pass finished, or null while it runs. */
  firstPassMs: number | null;
  /** When check_now last asked about each item, by row key. An item confirmed before its ask is due. */
  asked: Map<string, number>;
  /** When check_now last asked about the whole partition. Every item confirmed before it is due. */
  askedAllMs: number;
  /** When check_now last marked anything here. Handed out first while it is later than the last handing out. */
  askedAtMs: number;
}

/** One version of the tag list the index holds: its numbers, with each one's type and names digest. */
interface ListVersion {
  readonly version: TagVersion;
  readonly entries: ReadonlyMap<number, { readonly type: string; readonly namesDigest: string }>;
}

/** A walk of partitions pinned to one version: a nightly pass, the approved subject runs, or both. */
interface PinnedWalk {
  readonly list: ListVersion;
  /** True when it is a nightly pass, which covers its version once every partition has counted. */
  readonly pass: boolean;
  /** The subject runs it carries. */
  readonly runs: ReadonlySet<number>;
  /** Partitions still to count, by key, each with the sources whose walk from the start hasn't ended at this version. */
  readonly waiting: Map<string, Set<string>>;
}

interface Run {
  readonly arrivedIn: TagVersion;
  state: SubjectRun['state'];
  approval: { readonly by: Requester; readonly at: string } | null;
}

interface Entry {
  readonly number: number;
  readonly type: 'opt_in' | 'renewal' | 'site_added' | 'stop' | 'rebuild';
  readonly targetKey: string;
}

function keyOf(target: Target): string {
  switch (target.kind) {
    case 'mailbox':
      return `mailbox:${target.owner}`;
    case 'site':
      return `site:${target.site}`;
    case 'firm':
      return 'firm';
  }
}

function sourceKey(source: Source): string {
  return source.kind === 'mail_folder' ? `folder:${source.folderId}` : `drive:${source.driveId}`;
}

/** 1 when check_now asked about the partition since it was last handed out, else 0. */
function askedSinceHanded(p: Partition): number {
  return p.askedAtMs > p.lastHandedMs ? 1 : 0;
}

/** Rows are kept by source and id: an id alone names nothing. */
function rowKey(source: Source, itemId: string): string {
  return `${sourceKey(source)}|item:${itemId}`;
}

function newPartition(ref: PartitionRef, state: Partition['state'], epoch: number, nowMs: number): Partition {
  return {
    ref,
    state,
    epoch,
    lastSuccess: null,
    lastError: null,
    rows: [],
    textless: new Map(),
    cursors: new Map(),
    walks: new Map(),
    walksPinned: new Map(),
    heldUntilMs: 0,
    lease: null,
    leasePinned: null,
    leaseWalk: null,
    lastHandedMs: -Infinity,
    firstHandedMs: null,
    lastPresenceMs: null,
    presenceMissing: 0,
    onSinceMs: nowMs,
    sourceList: null,
    parts: [],
    receipt: null,
    firstPassMs: null,
    asked: new Map(),
    askedAllMs: -Infinity,
    askedAtMs: -Infinity,
  };
}

/** A part's digest: its number, whether it is the last, its sources in order and its policy revision. */
function partDigest(req: SourcesRequest): string {
  return createHash('sha256').update(JSON.stringify([req.part, req.last, req.sources.map(sourceKey), req.policyRevision])).digest('hex');
}

type ChangedItem = Extract<WriteRequest['items'][number], { change: 'changed' }>;
type TagEntries = NonNullable<WriteRequest['tags']>['entries'];

/** Case and runs of spaces don't count, nor spaces at either end. */
function normalise(text: string): string {
  return text.trim().replace(/\s+/g, ' ').toLowerCase();
}

/**
 * Name match: the name or another name appears in the title, path, subject or
 * text. Existing column: a column value equals a name or another name, ignoring
 * case and extra spaces. Column text is never searched for a name.
 */
function matchTags(item: ChangedItem, entries: TagEntries): Set<number> {
  const haystack = [item.names.title ?? '', item.names.subject ?? '', item.names.path ?? '', ...item.chunks.map((c) => c.text)].join('\n').toLowerCase();
  const columns = new Set((item.columns ?? []).map(normalise));
  const matched = new Set<number>();
  for (const entry of entries) {
    const names = [entry.name, ...entry.otherNames].filter((name) => name.trim() !== '');
    if (names.some((name) => haystack.includes(name.toLowerCase()))) matched.add(entry.number);
    if (names.some((name) => columns.has(normalise(name)))) matched.add(entry.number);
  }
  return matched;
}

function covers(stopKey: string, targetKey: string): boolean {
  return stopKey === 'firm' || stopKey === targetKey;
}

/** A toy embedding: words hashed into a fixed number of buckets, normalised. */
export function toyEmbed(text: string): number[] {
  const v = new Array<number>(DIMENSIONS).fill(0);
  for (const word of text.toLowerCase().split(/[^a-z0-9]+/)) {
    if (word.length === 0) continue;
    let h = 2166136261;
    for (let i = 0; i < word.length; i += 1) h = Math.imul(h ^ word.charCodeAt(i), 16777619);
    const bucket = (h >>> 0) % DIMENSIONS;
    v.splice(bucket, 1, (v.at(bucket) ?? 0) + 1);
  }
  const norm = Math.sqrt(v.reduce((s, x) => s + x * x, 0)) || 1;
  return v.map((x) => x / norm);
}

function dot(a: readonly number[], b: readonly number[]): number {
  let s = 0;
  a.forEach((x, i) => {
    s += x * (b.at(i) ?? 0);
  });
  return s;
}

export class FakeIndex {
  readonly clock: ManualClock;
  private readonly record: Entry[] = [];
  private readonly partitions = new Map<string, Partition>();
  private readonly optIns = new Map<string, Answer<OptInResult>>();
  private readonly clearsByRequest = new Map<string, string>();
  private readonly clears = new Map<string, ClearStatus>();
  private readonly finds = new Map<string, number[]>();
  private throttleLeft = 0;
  /** The highest policy revision m365-mcp has sent, and when it arrived. */
  private revision = 0;
  private revisionAtMs = -Infinity;
  /** The newest tag list version held, and the highest number ever given, which nothing takes back. */
  private newest: ListVersion | null = null;
  private given = 0;
  /** The version the last finished nightly pass covered. */
  private covered: ListVersion | null = null;
  private pinnedWalk: PinnedWalk | null = null;
  private readonly runs = new Map<number, Run>();
  private readonly approvals = new Map<string, Answer<ApproveSubjectRunResult>>();
  /** The partitions m365-mcp last named as having an ended grant, by key. */
  private endedGrants = new Set<string>();
  private lastDueMs: number | null = null;
  private readonly drills = new Map<'clearing' | 'restore', { readonly atMs: number; readonly passed: boolean }>();
  /** From the harness: how far the clock moves while the next part's transaction is open, and whether it stalls past its limit. */
  private nextPart: { readonly clockSeconds: number; readonly stall: boolean } = { clockSeconds: 0, stall: false };

  constructor(clock?: ManualClock) {
    this.clock = clock ?? new ManualClock();
  }

  side(): IndexSide {
    return { call: (op, request) => Promise.resolve(this.call(op, request)), harness: this.harness() };
  }

  call(op: IndexOp, request: unknown): Answer<unknown> {
    this.expire();
    switch (op) {
      case 'find': {
        const taken = takeRequest(INDEX_OPERATIONS.find, request);
        return taken.ok ? this.find(taken.request) : taken.refusal;
      }
      case 'forget': {
        const taken = takeRequest(INDEX_OPERATIONS.forget, request);
        return taken.ok ? this.forget(taken.request) : taken.refusal;
      }
      case 'opt_in': {
        const taken = takeRequest(INDEX_OPERATIONS.opt_in, request);
        return taken.ok ? this.optIn(taken.request) : taken.refusal;
      }
      case 'stop': {
        const taken = takeRequest(INDEX_OPERATIONS.stop, request);
        return taken.ok ? this.clear(taken.request, 'stop') : taken.refusal;
      }
      case 'clear': {
        const taken = takeRequest(INDEX_OPERATIONS.clear, request);
        return taken.ok ? this.clear(taken.request, 'rebuild') : taken.refusal;
      }
      case 'clear_status': {
        const taken = takeRequest(INDEX_OPERATIONS.clear_status, request);
        if (!taken.ok) return taken.refusal;
        return this.clears.get(taken.request.clearId) ?? refuse('not_found');
      }
      case 'due': {
        const taken = takeRequest(INDEX_OPERATIONS.due, request);
        return taken.ok ? this.due(taken.request) : taken.refusal;
      }
      case 'sources': {
        const taken = takeRequest(INDEX_OPERATIONS.sources, request);
        return taken.ok ? this.sources(taken.request) : taken.refusal;
      }
      case 'write': {
        const taken = takeRequest(INDEX_OPERATIONS.write, request);
        return taken.ok ? this.write(taken.request) : taken.refusal;
      }
      case 'check_results': {
        const taken = takeRequest(INDEX_OPERATIONS.check_results, request);
        return taken.ok ? this.checkResults(taken.request) : taken.refusal;
      }
      case 'presence': {
        const taken = takeRequest(INDEX_OPERATIONS.presence, request);
        return taken.ok ? this.presence(taken.request) : taken.refusal;
      }
      case 'pinned_list_lost': {
        const taken = takeRequest(INDEX_OPERATIONS.pinned_list_lost, request);
        return taken.ok ? this.pinnedListLost(taken.request) : taken.refusal;
      }
      case 'status': {
        const taken = takeRequest(INDEX_OPERATIONS.status, request);
        return taken.ok ? this.status(taken.request) : taken.refusal;
      }
      case 'subject_runs': {
        const taken = takeRequest(INDEX_OPERATIONS.subject_runs, request);
        return taken.ok ? this.subjectRuns() : taken.refusal;
      }
      case 'approve_subject_run': {
        const taken = takeRequest(INDEX_OPERATIONS.approve_subject_run, request);
        return taken.ok ? this.approve(taken.request) : taken.refusal;
      }
      case 'policy_revision': {
        const taken = takeRequest(INDEX_OPERATIONS.policy_revision, request);
        if (!taken.ok) return taken.refusal;
        this.noteRevision(taken.request.revision);
        return { contract: CONTRACT_VERSION, ok: true, revision: this.revision };
      }
      case 'check_now': {
        const taken = takeRequest(INDEX_OPERATIONS.check_now, request);
        return taken.ok ? this.checkNow(taken.request) : taken.refusal;
      }
    }
  }

  private latestRecord(): number {
    return this.record.at(-1)?.number ?? 0;
  }

  private newestStopCovering(targetKey: string): number {
    let n = 0;
    for (const e of this.record) if ((e.type === 'stop') && covers(e.targetKey, targetKey)) n = e.number;
    return n;
  }

  /** The newest opt-in, renewal or site-added entry for the target, or 0. */
  private newestTurnOn(targetKey: string): number {
    let on = 0;
    for (const e of this.record) if (e.type !== 'stop' && e.type !== 'rebuild' && e.targetKey === targetKey) on = e.number;
    return on;
  }

  /** Rule 1: on only if the newest turn-on entry comes after every stop that covers the target. */
  private isOn(targetKey: string): boolean {
    const on = this.newestTurnOn(targetKey);
    return on > 0 && on > this.newestStopCovering(targetKey);
  }

  private append(type: Entry['type'], targetKey: string): number {
    const number = this.latestRecord() + 1;
    this.record.push({ number, type, targetKey });
    return number;
  }

  /** Deletes every item not confirmed within the deadline. */
  private expire(): void {
    const cutoff = this.clock.nowMs() - LIMITS.confirmHours * HOUR_MS;
    for (const p of this.partitions.values()) {
      p.rows = p.rows.filter((r) => r.confirmedMs > cutoff);
      for (const [k, t] of p.textless) if (t.confirmedMs <= cutoff) p.textless.delete(k);
    }
  }

  /** A higher revision puts every item confirmed before it up for checking at once. */
  private noteRevision(revision: number): void {
    if (revision <= this.revision) return;
    this.revision = revision;
    this.revisionAtMs = this.clock.nowMs();
  }

  private find(req: FindRequest): Answer<FindResult> {
    if (this.throttleLeft > 0) {
      this.throttleLeft -= 1;
      return refuse('firm_busy', 1);
    }
    if (req.question.length > LIMITS.questionChars) return refuse('question_too_long');
    let sites = 0;
    for (const p of req.partitions) {
      if (p.kind === 'mailbox' && p.owner !== req.person) return refuse('foreign_mailbox');
      if (p.kind === 'site') sites += 1;
    }
    if (sites > LIMITS.sitesPerFind) return refuse('too_many_partitions');
    const fromMs = req.dates?.from === undefined ? -Infinity : Date.parse(req.dates.from);
    const toMs = req.dates?.to === undefined ? Infinity : Date.parse(req.dates.to);
    if (fromMs > toMs) return refuse('invalid_request');

    const limited = this.countFind(req.person);
    if (limited !== null) return limited;

    const q = toyEmbed(req.question);
    const boost = new Set(req.boostTags ?? []);
    const filter = req.filterTags === undefined ? null : new Set(req.filterTags);
    const scored: { partition: PartitionRef; row: Row; score: number; tagMatch: boolean }[] = [];
    const seen = new Set<string>();
    const partitions: FindResult['partitions'] = [];
    for (const ref of req.partitions) {
      const key = keyOf(ref);
      const p = this.partitions.get(key);
      const searched = p !== undefined && p.state === 'active' && this.isOn(key);
      const lastSuccess = p?.lastSuccess ?? null;
      if (ref.kind === 'site') {
        // A site's age to the hour, and nothing counted over its files (7.10).
        partitions.push({ partition: ref, searched, lastSuccess: lastSuccess === null ? null : toHour(lastSuccess) });
      } else {
        // The asker's own mailbox, in full as status gives it to them; nothing searched, nothing covered.
        const full = searched && p !== undefined;
        partitions.push({ partition: ref, searched, lastSuccess, coverage: full ? this.coverage(p) : null, firstPass: full && p.firstPassMs !== null ? 'finished' : 'running' });
      }
      if (!searched || seen.has(key)) continue;
      seen.add(key);
      for (const row of p.rows) {
        if (row.itemDateMs < fromMs || row.itemDateMs > toMs) continue;
        const tagged = (tags: ReadonlySet<number>) => [...tags].some((t) => row.tags.has(t));
        scored.push({ partition: ref, row, score: dot(q, row.vector) + (tagged(boost) ? 1 : 0), tagMatch: filter !== null && tagged(filter) });
      }
    }
    scored.sort((a, b) => Number(b.tagMatch) - Number(a.tagMatch) || b.score - a.score);
    const candidates: FindResult['candidates'] = scored.slice(0, LIMITS.candidates).map((s, i) => {
      const c: FindResult['candidates'][number] = { partition: s.partition, source: s.row.source, itemId: s.row.itemId, chunk: s.row.chunk, rank: i + 1 };
      if (filter !== null) c.tagMatch = s.tagMatch;
      return c;
    });
    return { contract: CONTRACT_VERSION, ok: true, candidates, partitions };
  }

  /** Counts a question against the person's limits, or refuses it. */
  private countFind(person: string): Refusal | null {
    const now = this.clock.nowMs();
    const dayMs = 86_400_000;
    const recent = (this.finds.get(person) ?? []).filter((t) => now - t < dayMs);
    const windowMs = LIMITS.windowSeconds * 1000;
    const inWindow = recent.filter((t) => now - t < windowMs);
    if (recent.length >= LIMITS.findsPerPersonDay) {
      return refuse('person_limit', Math.ceil((dayMs - (now - (recent.at(0) ?? now))) / 1000));
    }
    if (inWindow.length >= LIMITS.findsPerPersonWindow) {
      return refuse('person_limit', Math.ceil((windowMs - (now - (inWindow.at(0) ?? now))) / 1000));
    }
    recent.push(now);
    this.finds.set(person, recent);
    return null;
  }

  private forget(req: ForgetRequest): Answer<ForgetResult> {
    if (req.partition.kind === 'site' && req.items.some((i) => i.reason === 'not_in_own_mailbox')) return refuse('invalid_request');
    const p = this.partitions.get(keyOf(req.partition));
    if (req.items.some((i) => !sourceFits(req.partition, i.source))) return refuse('invalid_request');
    const keys = new Set(req.items.map((i) => rowKey(i.source, i.itemId)));
    let forgotten = 0;
    if (p !== undefined) {
      const held = new Set(p.rows.map((r) => rowKey(r.source, r.itemId)).filter((k) => keys.has(k)));
      forgotten = held.size;
      p.rows = p.rows.filter((r) => !keys.has(rowKey(r.source, r.itemId)));
    }
    return { contract: CONTRACT_VERSION, ok: true, forgotten };
  }

  private optIn(req: OptInRequest): Answer<OptInResult> {
    const earlier = this.optIns.get(req.requestId);
    if (earlier !== undefined) return earlier;
    if (req.kind === 'site_added' && req.target.kind !== 'site') return refuse('invalid_request');
    if (req.seenRecord > this.latestRecord()) return refuse('invalid_request');
    const key = keyOf(req.target);
    let answer: Answer<OptInResult>;
    if (this.newestStopCovering(key) > req.seenRecord) {
      answer = refuse('stopped_since_seen');
    } else {
      const record = this.append(req.kind, key);
      const p = this.partitions.get(key);
      if (p === undefined) this.partitions.set(key, newPartition(req.target, 'active', 1, this.clock.nowMs()));
      else if (p.state !== 'active') {
        p.state = 'active';
        p.epoch += 1;
        p.onSinceMs = this.clock.nowMs();
        p.firstHandedMs = null;
      }
      answer = { contract: CONTRACT_VERSION, ok: true, requestId: req.requestId, record };
    }
    this.optIns.set(req.requestId, answer);
    return answer;
  }

  private clear(req: StopRequest | ClearRequest, kind: 'stop' | 'rebuild'): Answer<ClearStatus> {
    const earlierId = this.clearsByRequest.get(req.requestId);
    const earlier = earlierId === undefined ? undefined : this.clears.get(earlierId);
    if (earlier !== undefined) return earlier;

    const key = keyOf(req.target);
    // A clear of a person or site with no partition yet still leaves its mark.
    if (req.target.kind !== 'firm' && !this.partitions.has(key)) {
      this.partitions.set(key, newPartition(req.target, 'stopped', 1, this.clock.nowMs()));
    }
    const covered = [...this.partitions.entries()].filter(([k]) => covers(key, k));
    let countBefore = 0;
    for (const [, p] of covered) {
      countBefore += p.rows.length;
      p.epoch += 1; // clearing: queries skip it, and writes under the old epoch are refused, from here
      p.rows = [];
      p.textless.clear();
      p.cursors.clear();
      p.walks.clear();
      p.walksPinned.clear();
      p.heldUntilMs = 0;
      p.lease = null;
      p.leasePinned = null;
      p.leaseWalk = null;
      p.lastPresenceMs = null;
      p.presenceMissing = 0;
      p.sourceList = null;
      p.parts = [];
      p.receipt = null;
      p.firstPassMs = null;
    }
    // A partition cleared during a pinned walk drops out of it.
    for (const [k] of covered) this.pinnedWalk?.waiting.delete(k);
    this.settleWalk();
    const record = this.append(kind, key);
    for (const [k, p] of covered) {
      p.epoch += 1;
      p.state = kind === 'rebuild' && this.isOn(k) ? 'active' : 'stopped';
      p.onSinceMs = this.clock.nowMs();
      p.firstHandedMs = null;
    }
    const clearId = `clear-${this.clears.size + 1}`;
    const status: ClearStatus = {
      contract: CONTRACT_VERSION,
      ok: true,
      clearId,
      requestId: req.requestId,
      kind,
      target: req.target,
      state: 'done',
      record,
      countBefore,
      countAfter: 0,
      backupExpiresAt: new Date(this.clock.nowMs() + BACKUP_DAYS * 86_400_000).toISOString(),
    };
    this.clears.set(clearId, status);
    this.clearsByRequest.set(req.requestId, clearId);
    return status;
  }

  /**
   * Items whose confirmation is due: older than the recheck age, older than
   * the newest revision, or older than a check_now that asked about them.
   * Those asked about first, then the rest, each oldest first.
   */
  private dueChecks(p: Partition): ItemRef[] {
    const recheckBefore = this.clock.nowMs() - LIMITS.recheckHours * HOUR_MS;
    const oldest = new Map<string, { readonly row: Row; readonly asked: boolean }>();
    for (const r of p.rows) {
      const k = rowKey(r.source, r.itemId);
      const asked = r.confirmedMs < Math.max(p.askedAllMs, p.asked.get(k) ?? -Infinity);
      if (!asked && r.confirmedMs > recheckBefore && r.confirmedMs >= this.revisionAtMs) continue;
      if (!oldest.has(k)) oldest.set(k, { row: r, asked });
    }
    return [...oldest.values()]
      .sort((a, b) => Number(b.asked) - Number(a.asked) || a.row.confirmedMs - b.row.confirmedMs)
      .slice(0, LIMITS.checkItems)
      .map(({ row }) => ({ source: row.source, itemId: row.itemId }));
  }

  /**
   * Marks the items named, or every item the partition holds, due for
   * checking now. Removes nothing: only a check result does that, under a
   * work's lease.
   */
  private checkNow(req: CheckNowRequest): Answer<CheckNowResult> {
    if (req.items?.some((i) => !sourceFits(req.partition, i.source)) === true) return refuse('invalid_request');
    const key = keyOf(req.partition);
    const p = this.partitions.get(key);
    if (p === undefined || p.state !== 'active' || !this.isOn(key)) return { contract: CONTRACT_VERSION, ok: true, marked: 0 };
    const now = this.clock.nowMs();
    // Only an item confirmed before the ask is due (dueChecks compares with
    // <), so one confirmed at this same instant isn't marked or counted.
    const held = new Set(p.rows.filter((r) => r.confirmedMs < now).map((r) => rowKey(r.source, r.itemId)));
    let marked = 0;
    if (req.items === null) {
      p.askedAllMs = now;
      marked = held.size;
    } else {
      for (const k of new Set(req.items.map((i) => rowKey(i.source, i.itemId)))) {
        if (!held.has(k)) continue;
        p.asked.set(k, now);
        marked += 1;
      }
    }
    if (marked > 0) p.askedAtMs = now;
    return { contract: CONTRACT_VERSION, ok: true, marked };
  }

  private due(req: DueRequest): Answer<DueResult> {
    this.noteRevision(req.policyRevision);
    const now = this.clock.nowMs();
    this.lastDueMs = now;
    this.endedGrants = new Set(req.endedGrants.map(keyOf));
    let pick: [string, Partition] | undefined;
    for (const entry of this.partitions) {
      const [k, p] = entry;
      if (p.state !== 'active' || !this.isOn(k) || p.heldUntilMs > now) continue;
      // A partition check_now asked about since it was last handed out goes first.
      if (pick === undefined || askedSinceHanded(p) > askedSinceHanded(pick[1]) || (askedSinceHanded(p) === askedSinceHanded(pick[1]) && p.lastHandedMs < pick[1].lastHandedMs)) pick = entry;
    }
    if (pick === undefined) return { contract: CONTRACT_VERSION, ok: true, work: null };
    const [k, p] = pick;
    p.heldUntilMs = now + LIMITS.holdSeconds * 1000;
    p.lease = globalThis.crypto.randomUUID();
    // A new lease drops the list still arriving under the last one, and its receipt.
    this.dropList(p);
    p.lastHandedMs = now;
    p.firstHandedMs ??= now;
    // A partition still to count in a pinned walk is handed out pinned. Each
    // folder or drive it waits on goes without its cursor, so it is walked
    // from the start, unless that walk began in this pinned walk and hasn't
    // ended: then it carries on from the cursor it stored, so a walk longer
    // than one hold still ends and counts. Every other cursor goes as usual.
    const walk = this.pinnedWalk;
    const waiting = walk?.waiting.get(k);
    p.leaseWalk = walk !== null && waiting !== undefined ? walk : null;
    p.leasePinned = p.leaseWalk?.list.version ?? null;
    const cursors = [...p.cursors.entries()]
      .filter(([sk]) => waiting === undefined || !waiting.has(sk) || (p.walks.has(sk) && p.walksPinned.get(sk) === walk))
      .map(([, c]) => ({ source: c.source, cursor: c.cursor }));
    const presenceFrom = p.lastPresenceMs ?? p.firstHandedMs;
    return {
      contract: CONTRACT_VERSION,
      ok: true,
      work: {
        partition: p.ref,
        epoch: p.epoch,
        optInRecord: this.newestTurnOn(k),
        cursors,
        check: this.dueChecks(p),
        lease: p.lease,
        heldUntil: new Date(p.heldUntilMs).toISOString(),
        pinned: p.leasePinned,
        presenceCheck: now - presenceFrom >= LIMITS.presenceEveryDays * DAY_MS,
      },
    };
  }

  /**
   * The gate every write and check result passes, in one step with the work:
   * the target must be on and the opt-in no older than a stop covering it,
   * the epoch the one due handed out, and the lease the current one with its
   * hold not yet ended. A walk that outlives its hold stops there; the next
   * handing out carries on from the cursors it stored.
   */
  private admit(req: Pick<WriteRequest, 'partition' | 'epoch' | 'optInRecord' | 'lease' | 'policyRevision'>): Partition | Refusal {
    this.noteRevision(req.policyRevision);
    if (req.optInRecord > this.latestRecord()) return refuse('invalid_request');
    const key = keyOf(req.partition);
    const p = this.partitions.get(key);
    if (p === undefined || p.state !== 'active' || !this.isOn(key) || req.optInRecord <= this.newestStopCovering(key)) return refuse('target_stopped');
    if (req.epoch !== p.epoch) return refuse('epoch_changed');
    if (p.lease === null || req.lease !== p.lease || this.clock.nowMs() >= p.heldUntilMs) return refuse('lease_lost');
    return p;
  }

  private write(req: WriteRequest): Answer<WriteResult> {
    if (!sourceFits(req.partition, req.source)) return refuse('invalid_request');
    for (const item of req.items) {
      if (item.change === 'changed' && !item.chunks.every((c, i) => c.number === i)) return refuse('invalid_request');
      if (item.change === 'changed' && item.columns !== undefined && req.source.kind !== 'drive') return refuse('invalid_request');
    }
    if (req.listUpdate !== undefined) {
      if (req.tags === null) return refuse('invalid_request');
      const numbers = req.listUpdate.entries.map((e) => e.number);
      if (new Set(numbers).size !== numbers.length) return refuse('invalid_request');
    }
    const p = this.admit(req);
    if (!('rows' in p)) return p;
    if (!this.listAdmits(p, req)) return refuse('invalid_request');

    // The tag list, looked at only once the write has passed the checks above.
    // Everything is decided before anything is stored.
    const pinned = p.leasePinned;
    const newest = this.newest?.version ?? null;
    if (pinned !== null) {
      if (req.tags === null || !sameVersion(req.tags.version, pinned)) return refuseStale(newest);
    } else if (req.listUpdate === undefined) {
      if (req.tags !== null && req.tags.version === null) return refuse('invalid_request');
      if (!sameVersion(req.tags?.version ?? null, newest)) return refuseStale(newest);
    } else if (req.tags?.version !== null) {
      return refuse('invalid_request');
    }
    let update: { version: TagVersion; fresh: boolean } | undefined;
    if (req.listUpdate !== undefined) {
      const decided = this.decideListUpdate(req.listUpdate);
      if (decided === null) return refuseStale(newest);
      update = decided;
    }
    if (update?.fresh === true && req.listUpdate !== undefined) this.storeListUpdate(update.version, req.listUpdate, keyOf(p.ref));

    const now = this.clock.nowMs();
    const sk = sourceKey(req.source);
    if (req.fromCursor === null) {
      p.walks.set(sk, new Set());
      if (p.leaseWalk !== null) p.walksPinned.set(sk, p.leaseWalk);
      else p.walksPinned.delete(sk);
    }
    const walk = p.walks.get(sk);
    let written = 0;
    let removed = 0;
    for (const item of req.items) {
      const key = rowKey(req.source, item.itemId);
      const before = p.rows.length;
      const wasTextless = p.textless.delete(key);
      p.rows = p.rows.filter((r) => rowKey(r.source, r.itemId) !== key);
      if (item.change === 'removed') {
        if (p.rows.length < before || wasTextless) removed += 1;
        continue;
      }
      walk?.add(key);
      written += 1;
      if (item.change === 'without_text') {
        // It replaces whatever was held, and counts for coverage by its reason.
        p.textless.set(key, { reason: item.reason, confirmedMs: now });
        continue;
      }
      // Idempotent: the item's rows are replaced, never added to. No tag off the newest version is stored.
      const tags = this.onNewest(matchTags(item, req.tags?.entries ?? []));
      for (const c of item.chunks) {
        p.rows.push({ source: req.source, itemId: item.itemId, chunk: c.number, vector: toyEmbed(c.text), itemDateMs: Date.parse(item.itemDate), tags, confirmedMs: now });
      }
    }
    if (walk !== undefined && !req.more) {
      // The end of a walk from the start: what it didn't send is gone.
      const gone = new Set(p.rows.filter((r) => sourceKey(r.source) === sk && !walk.has(rowKey(r.source, r.itemId))).map((r) => rowKey(r.source, r.itemId)));
      for (const k of p.textless.keys()) if (k.startsWith(`${sk}|`) && !walk.has(k)) gone.add(k);
      removed += gone.size;
      p.rows = p.rows.filter((r) => !gone.has(rowKey(r.source, r.itemId)));
      for (const k of gone) p.textless.delete(k);
      p.walks.delete(sk);
      // It counts when it began in the pinned walk this work belongs to, and that walk still runs.
      const began = p.walksPinned.get(sk);
      p.walksPinned.delete(sk);
      if (began !== undefined && began === p.leaseWalk && began === this.pinnedWalk) this.countWalk(keyOf(p.ref), sk);
    }
    p.cursors.set(sk, { source: req.source, cursor: req.cursor });
    p.lastSuccess = this.clock.now();
    p.lastError = null;
    this.notePass(p);
    const result: WriteResult = { contract: CONTRACT_VERSION, ok: true, written, removed };
    if (update !== undefined) result.tagList = update.version;
    return result;
  }

  /**
   * Whether a write may go in: the receipt is this lease's, its list is
   * whole, it is under the write's policy revision, and the write's source is
   * on it.
   */
  private listAdmits(p: Partition, req: WriteRequest): boolean {
    const r = p.receipt;
    if (r === null || r.lease !== req.lease || !r.last || r.revision !== req.policyRevision) return false;
    return p.sourceList?.has(sourceKey(req.source)) === true;
  }

  /**
   * Records the first pass as finished when every source on the newest list
   * has a cursor and no walk from the start running. Once finished it stays
   * finished: only a clear or a stop takes it back.
   */
  private notePass(p: Partition): void {
    if (p.firstPassMs !== null || p.sourceList === null) return;
    for (const sk of p.sourceList) if (!p.cursors.has(sk) || p.walks.has(sk)) return;
    p.firstPassMs = this.clock.nowMs();
  }

  /** The receipt's answer when the part is a resend of the one it records, or null. */
  private resent(p: Partition, req: SourcesRequest, digest: string): SourcesResult | null {
    const r = p.receipt;
    return r !== null && r.part === req.part && r.digest === digest ? r.answer : null;
  }

  /** Whether a part may follow the receipt: part 0 while the list isn't whole, or the next part under the list's revision. */
  private follows(p: Partition, req: SourcesRequest): boolean {
    const r = p.receipt;
    if (req.part === 0) return r === null || !r.last || req.policyRevision > r.revision;
    return r !== null && !r.last && req.part === r.part + 1 && req.policyRevision === r.revision;
  }

  /** Drops a list still arriving: the parts kept and the receipt. */
  private dropList(p: Partition): void {
    p.parts = [];
    p.receipt = null;
  }

  /** The last part: the parts kept replace the stored list, at once. */
  private storeList(p: Partition): void {
    p.sourceList = new Set(p.parts);
    p.parts = [];
    // Nothing to walk is everything synced.
    if (p.sourceList.size === 0) {
      p.lastSuccess = this.clock.now();
      p.lastError = null;
    }
    this.notePass(p);
  }

  /** Whether a part arriving now is too late to commit by the deadline: past the deadline less one transaction's limit. */
  private lateArrival(p: Partition): boolean {
    return this.clock.nowMs() - p.lastHandedMs > (LIMITS.sourceListSeconds - LIMITS.sourcePartSeconds) * 1000;
  }

  /** Whether a part committing now would commit past the deadline. */
  private lateCommit(p: Partition): boolean {
    return this.clock.nowMs() - p.lastHandedMs > LIMITS.sourceListSeconds * 1000;
  }

  /** Whether the part fits the list's limits in space: its number, the sources kept with it, and where the over-limit marker may go. */
  private withinLimits(p: Partition, req: SourcesRequest): boolean {
    if (req.part >= LIMITS.sourcePartsPerList) return false;
    const kept = req.part === 0 ? 0 : p.parts.length;
    if (kept + req.sources.length > LIMITS.sourcesPerList) return false;
    return !req.overLimit || (req.part === 0 && req.last && req.sources.length === 0);
  }

  /**
   * The part's transaction, from its first statement to its commit: rolled
   * back as `unavailable` when it runs past its own limit, and as late when
   * its last statement reads the clock past the deadline. Null when it may
   * commit.
   */
  private transaction(p: Partition): 'unavailable' | 'source_list_late' | null {
    const { clockSeconds, stall } = this.nextPart;
    this.nextPart = { clockSeconds: 0, stall: false };
    if (stall) return 'unavailable';
    this.clock.advance(clockSeconds);
    return this.lateCommit(p) ? 'source_list_late' : null;
  }

  private sources(req: SourcesRequest): Answer<SourcesResult> {
    const p = this.admit(req);
    if (!('rows' in p)) return p;
    const digest = partDigest(req);
    const again = this.resent(p, req, digest);
    // The resend of a list already whole stores nothing, so it is never late.
    if (again !== null && p.receipt?.last === true) return again;
    // Once the list is whole a refusal changes nothing; before, it starts the list again.
    const closed = p.receipt?.last === true;
    const refuseAs = (code: 'invalid_request' | 'source_list_late' | 'source_list_over_limit'): Refusal => {
      if (!closed) this.dropList(p);
      return refuse(code);
    };
    if (this.lateArrival(p)) return refuseAs('source_list_late');
    if (again !== null) return again;
    if (!this.withinLimits(p, req)) return refuseAs('invalid_request');
    if (req.overLimit) {
      // Recording the error is a commit, so the marker runs inside the same transaction limit and deadline as any part.
      const rolledBack = this.transaction(p);
      if (rolledBack === 'unavailable') return refuse('unavailable');
      if (rolledBack !== null) return refuseAs(rolledBack);
      p.lastError = 'source_list_over_limit';
      return refuseAs('source_list_over_limit');
    }
    const kept = req.part === 0 ? [] : p.parts;
    const keys = req.sources.map(sourceKey);
    const wellFormed = req.sources.every((s) => sourceFits(p.ref, s)) && new Set([...kept, ...keys]).size === kept.length + keys.length;
    if (!this.follows(p, req) || !wellFormed) return refuseAs('invalid_request');
    // Everything above is decided before the transaction; nothing is stored unless it commits.
    const rolledBack = this.transaction(p);
    if (rolledBack === 'unavailable') return refuse('unavailable');
    if (rolledBack !== null) return refuseAs(rolledBack);
    const revision = req.part === 0 ? req.policyRevision : (p.receipt?.revision ?? req.policyRevision);
    p.parts = [...kept, ...keys];
    let answer: SourcesResult = { contract: CONTRACT_VERSION, ok: true, part: req.part };
    if (req.last) {
      this.storeList(p);
      answer = { ...answer, firstPass: p.firstPassMs === null ? 'running' : 'finished' };
    }
    p.receipt = { lease: req.lease, revision, part: req.part, digest, last: req.last, answer };
    return answer;
  }

  /**
   * A list update against the newest version, and only that one: the same
   * digest is a resend; replacing the newest by number and digest both, or
   * replacing none while none is held, is a new version numbered one past the
   * highest ever given; anything else is stale, and null.
   */
  private decideListUpdate(update: NonNullable<WriteRequest['listUpdate']>): { version: TagVersion; fresh: boolean } | null {
    const newest = this.newest;
    if (newest !== null && update.digest === newest.version.digest) return { version: newest.version, fresh: false };
    const replacesNewest = newest === null ? update.replaces === null : sameVersion(update.replaces, newest.version);
    if (!replacesNewest) return null;
    return { version: { number: this.given + 1, digest: update.digest }, fresh: true };
  }

  /** Only the numbers on the newest version. */
  private onNewest(tags: ReadonlySet<number>): Set<number> {
    const entries = this.newest?.entries;
    return new Set([...tags].filter((n) => entries?.has(n) === true));
  }

  /**
   * Removes the tags whose number isn't on the newest version, in every
   * partition: not only the one whose write carried the update, named here.
   */
  private dropRemovedTags(_carriedBy: string): void {
    for (const p of this.partitions.values()) {
      for (const row of p.rows) row.tags = this.onNewest(row.tags);
    }
  }

  /** Stores a new version: removes every tag whose number it drops, and opens or drops subject runs. */
  private storeListUpdate(version: TagVersion, update: NonNullable<WriteRequest['listUpdate']>, carriedBy: string): void {
    const before = this.newest;
    this.given = version.number;
    const entries = new Map(update.entries.map((e) => [e.number, { type: e.type, namesDigest: e.namesDigest }]));
    this.newest = { version, entries };
    this.dropRemovedTags(carriedBy);
    for (const [number, entry] of entries) {
      const was = before?.entries.get(number);
      if (entry.type === SUBJECT_TYPE && was?.type !== SUBJECT_TYPE && !this.runs.has(number)) {
        this.runs.set(number, { arrivedIn: version, state: 'awaiting_approval', approval: null });
      }
    }
    for (const [number, run] of this.runs) {
      if (run.state !== 'running' && entries.get(number)?.type !== SUBJECT_TYPE) this.runs.delete(number);
    }
  }

  /** A pinned walk of one source ended: the partition counts once every source it was waiting on has. */
  private countWalk(partitionKey: string, sk: string): void {
    const waiting = this.pinnedWalk?.waiting.get(partitionKey);
    if (waiting === undefined) return;
    waiting.delete(sk);
    if (waiting.size === 0) this.pinnedWalk?.waiting.delete(partitionKey);
    this.settleWalk();
  }

  /** Ends a pinned walk once every partition has counted: a pass covers its version, and its runs are done. */
  private settleWalk(): void {
    const walk = this.pinnedWalk;
    if (walk === null || walk.waiting.size > 0) return;
    if (walk.pass) this.covered = walk.list;
    for (const tag of walk.runs) this.runs.delete(tag);
    this.pinnedWalk = null;
  }

  /** What the index does at its nightly start. */
  private startNightly(): void {
    if (this.pinnedWalk !== null || this.newest === null) return;
    const newest = this.newest;
    const covered = this.covered?.entries ?? new Map<number, { type: string; namesDigest: string }>();
    const pass = [...newest.entries].some(([n, e]) => covered.get(n)?.namesDigest !== e.namesDigest);
    const runs = new Set([...this.runs].filter(([, r]) => r.state === 'approved').map(([n]) => n));
    if (!pass && runs.size === 0) return;
    const waiting = new Map<string, Set<string>>();
    for (const [k, p] of this.partitions) {
      if (p.state !== 'active' || !this.isOn(k)) continue;
      const sources = new Set([...p.cursors.keys(), ...p.rows.map((r) => sourceKey(r.source))]);
      if (sources.size > 0) waiting.set(k, sources);
    }
    for (const tag of runs) {
      const run = this.runs.get(tag);
      if (run !== undefined) run.state = 'running';
    }
    this.pinnedWalk = { list: newest, pass, runs, waiting };
    this.settleWalk();
  }

  private pinnedListLost(req: PinnedListLostRequest): Answer<{ contract: string; ok: true }> {
    const p = this.admit(req);
    if (!('rows' in p)) return p;
    const walk = this.pinnedWalk;
    if (walk !== null && sameVersion(walk.list.version, req.pinned)) {
      // Cut short: it covers nothing, and its runs start again the next night.
      for (const tag of walk.runs) {
        const run = this.runs.get(tag);
        if (run !== undefined) run.state = 'approved';
      }
      this.pinnedWalk = null;
    }
    return { contract: CONTRACT_VERSION, ok: true };
  }

  private presence(req: PresenceRequest): Answer<PresenceResult> {
    if (req.items.some((i) => !sourceFits(req.partition, i.source))) return refuse('invalid_request');
    const p = this.admit(req);
    if (!('rows' in p)) return p;
    const held = new Set(p.rows.map((r) => rowKey(r.source, r.itemId)));
    const stored = req.items.filter((i) => held.has(rowKey(i.source, i.itemId)));
    p.lastPresenceMs = this.clock.nowMs();
    p.presenceMissing = req.items.length - stored.length;
    return { contract: CONTRACT_VERSION, ok: true, stored };
  }

  /** Whole percent, rounded down, of readable items that are stored. Items with no text are left out. */
  private coverage(p: Partition): number | null {
    const stored = new Set(p.rows.map((r) => rowKey(r.source, r.itemId))).size;
    let unread = 0;
    for (const t of p.textless.values()) if (t.reason !== 'no_text') unread += 1;
    const all = stored + unread;
    return all === 0 ? null : Math.floor((100 * stored) / all);
  }

  private status(req: StatusRequest): Answer<StatusResult> {
    const viewer = req.viewer;
    const partitions: StatusResult['partitions'] = [];
    for (const [k, p] of this.partitions) {
      if (p.state !== 'active' || !this.isOn(k)) continue;
      if (viewer.kind === 'person' && !(p.ref.kind === 'mailbox' && p.ref.owner === viewer.person)) continue;
      const report: StatusResult['partitions'][number] = { partition: p.ref, lastSuccess: p.lastSuccess, lastError: p.lastError };
      // A person sees their own mailbox in full; an administrator sees sites in full and mailboxes by age and error only.
      if (viewer.kind === 'person' || p.ref.kind === 'site') {
        report.coverage = this.coverage(p);
        report.firstPass = p.firstPassMs === null ? 'running' : 'finished';
      }
      partitions.push(report);
    }
    // The newest entry, whoever added it, for every viewer: the console's opt-in carries it (7.9 rule 2).
    const result: StatusResult = { contract: CONTRACT_VERSION, ok: true, partitions, newestRecord: this.latestRecord() };
    if (viewer.kind === 'administrator') result.signals = this.signals();
    return result;
  }

  private signals(): NonNullable<StatusResult['signals']> {
    const now = this.clock.nowMs();
    const h = LIMITS.health;
    const iso = (ms: number | null): string | null => (ms === null ? null : new Date(ms).toISOString());
    const on = [...this.partitions].filter(([k, p]) => p.state === 'active' && this.isOn(k));
    const live = on.filter(([k]) => !this.endedGrants.has(k)).map(([, p]) => p);
    // A success from before the partition was last turned on or emptied doesn't count: it counts from then (7.10).
    const successes = live.map((p) => (p.lastSuccess === null ? p.onSinceMs : Math.max(p.onSinceMs, Date.parse(p.lastSuccess))));
    const oldestSuccess = successes.length === 0 ? null : Math.min(...successes);
    const drill = (kind: 'clearing' | 'restore', days: number) => {
      const d = this.drills.get(kind);
      return { state: d === undefined || !d.passed || now - d.atMs > days * DAY_MS ? 'alert' as const : 'ok' as const, at: iso(d?.atMs ?? null) };
    };
    const checked = on.map(([, p]) => p).filter((p) => p.firstHandedMs !== null);
    const presenceLate = checked.some((p) => now - (p.lastPresenceMs ?? p.firstHandedMs ?? now) > h.presenceCheckDays * DAY_MS || p.presenceMissing > h.presenceMissing);
    const checks = checked.flatMap((p) => (p.lastPresenceMs === null ? [] : [p.lastPresenceMs]));
    const clearing = drill('clearing', h.clearingDrillDays);
    const restore = drill('restore', h.restoreDrillDays);
    return [
      { signal: 'sync_requests', state: this.lastDueMs === null || now - this.lastDueMs > h.syncQuietMinutes * 60_000 ? 'alert' : 'ok', at: iso(this.lastDueMs) },
      { signal: 'partitions_fresh', state: oldestSuccess !== null && now - oldestSuccess > h.staleHours * HOUR_MS ? 'alert' : 'ok', at: iso(oldestSuccess) },
      { signal: 'clearing_drill', ...clearing },
      { signal: 'restore_drill', ...restore },
      { signal: 'presence_check', state: presenceLate ? 'alert' : 'ok', at: iso(checks.length === 0 ? null : Math.min(...checks)) },
    ];
  }

  private runReport(tag: number, run: Run): SubjectRun {
    let files = 0;
    for (const p of this.partitions.values()) {
      if (p.ref.kind === 'site') files += new Set(p.rows.map((r) => rowKey(r.source, r.itemId))).size;
    }
    // The fake has no model price set, so it shows the count and no price.
    return { tag, arrivedIn: run.arrivedIn, state: run.state, files, estimate: null, approval: run.approval };
  }

  private subjectRuns(): Answer<SubjectRunsResult> {
    const runs = [...this.runs].sort(([a], [b]) => a - b).map(([tag, run]) => this.runReport(tag, run));
    return { contract: CONTRACT_VERSION, ok: true, runs };
  }

  private approve(req: ApproveSubjectRunRequest): Answer<ApproveSubjectRunResult> {
    const earlier = this.approvals.get(req.requestId);
    if (earlier !== undefined) return earlier;
    if (req.approvedBy.kind !== 'administrator') return refuse('invalid_request');
    const run = this.runs.get(req.tag);
    let answer: Answer<ApproveSubjectRunResult>;
    if (run === undefined) {
      answer = refuse('not_found');
    } else {
      if (run.approval === null) {
        run.approval = { by: req.approvedBy, at: this.clock.now() };
        if (run.state === 'awaiting_approval') run.state = 'approved';
      }
      answer = { contract: CONTRACT_VERSION, ok: true, requestId: req.requestId, run: this.runReport(req.tag, run) };
    }
    this.approvals.set(req.requestId, answer);
    return answer;
  }

  private checkResults(req: CheckResultsRequest): Answer<CheckResultsResult> {
    if (req.items.some((i) => !sourceFits(req.partition, i.source))) return refuse('invalid_request');
    const p = this.admit(req);
    if (!('rows' in p)) return p;
    const confirmedMs = Math.min(Date.parse(req.confirmedAt), this.clock.nowMs());
    let confirmed = 0;
    let removed = 0;
    for (const item of req.items) {
      // Only the item held under the source named. The same id elsewhere is another item.
      const key = rowKey(item.source, item.itemId);
      const rows = p.rows.filter((r) => rowKey(r.source, r.itemId) === key);
      if (rows.length === 0) continue;
      if (item.outcome === 'allowed') {
        for (const r of rows) r.confirmedMs = Math.max(r.confirmedMs, confirmedMs);
        confirmed += 1;
      } else if (item.outcome === 'removed') {
        p.rows = p.rows.filter((r) => rowKey(r.source, r.itemId) !== key);
        removed += 1;
      }
    }
    return { contract: CONTRACT_VERSION, ok: true, confirmed, removed };
  }

  private harness(): IndexHarness {
    // The fake keeps nothing but its chunks, so a row and a chunk are the same.
    const chunks = (target: Target): Promise<number> => {
      this.expire();
      const key = keyOf(target);
      let n = 0;
      for (const [k, p] of this.partitions) if (covers(key, k)) n += p.rows.length;
      return Promise.resolve(n);
    };
    return {
      count: chunks,
      vectors: chunks,
      throttle: (calls) => {
        this.throttleLeft = calls;
        return Promise.resolve();
      },
      recordDrill: (kind, passed) => {
        this.drills.set(kind, { atMs: this.clock.nowMs(), passed });
        return Promise.resolve();
      },
      startNightly: () => {
        this.startNightly();
        return Promise.resolve();
      },
      advanceClock: (seconds) => {
        this.clock.advance(seconds);
        return Promise.resolve();
      },
      now: () => Promise.resolve(this.clock.now()),
      moveClockDuringNextPart: (seconds) => {
        this.nextPart = { ...this.nextPart, clockSeconds: seconds };
        return Promise.resolve();
      },
      stallNextPart: () => {
        this.nextPart = { ...this.nextPart, stall: true };
        return Promise.resolve();
      },
    };
  }
}

/** For the conformance suite: a fresh fake for each test. */
export function makeFakeIndex(): Promise<IndexSide> {
  return Promise.resolve(new FakeIndex().side());
}
