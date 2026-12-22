/**
 * The sync loop (services/indexSync), against a fake index writer that keeps
 * the protocol's holds, leases, epochs and stops, and fake mailboxes that
 * count every read.
 *
 * What these tests hold:
 *  - two copies running together never work the same partition, and a copy
 *    whose hold ran out reads nothing more and writes nothing more, the
 *    source list's parts and waits included when the hold ends before the
 *    list's own deadline;
 *  - a target stopped on this server is never read: not when its stop record
 *    covers the grant at open, not when the stop lands after the work was
 *    handed out, and not when the opt-in numbers disagree;
 *  - a target stopped only on the index costs at most the one folder-list
 *    read the work had already started, never a message: the refusal ends the
 *    work, ends the grant here, and nothing is read after it;
 *  - the firm-wide switch stops a work at its next step;
 *  - the whole source list goes before any write; every message carries the
 *    work's epoch, opt-in number and lease;
 *  - a folder walked from the start is counted against the cap, and a held
 *    one isn't read;
 *  - the tag list handshake: an update on the first write, a stale refusal
 *    answered by replacing the index's newest, a pinned walk carrying the
 *    pinned version, and no writes when the list can't be read;
 *  - a page with an item that has no verdict yet is never sent, so its
 *    cursor doesn't move;
 *  - a list to check longer than 20 is checked and answered in groups of at
 *    most 20, across sources, every item answered once.
 *  - the weekly presence check: answered after the walk, under the work,
 *    with up to 20 items changed between an hour and 30 days ago that policy
 *    allows and that have text; a pick that couldn't be made whole isn't sent;
 *  - the index's word on when to come back is kept: a busy or unavailable
 *    answer, or a named wait, on due, sources, write or check results makes
 *    the loop wait at least that long, within its bound, before the next call.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';
import type { ChangePage } from '../services/changeFeed/changeFeed.js';
import { ChangeFeedRefused } from '../services/changeFeed/config.js';
import { GrantRefused } from '../services/indexGrants/config.js';
import type { CheckOutcome, ReadOutcome } from '../services/indexBatch.js';
import type { SwitchState, WalkScope, WalkVerdict } from '../services/indexSync/control.js';
import { newLoopState, SyncLoop, SWITCHED_OFF_WAIT_MS, UNAVAILABLE_WAIT_MS, type LoopHooks } from '../services/indexSync/loop.js';
import { describeRead, entriesFor, keepVersion, KEPT_VERSIONS, newTagState, type SyncTagRead } from '../services/indexSync/tags.js';
import { PRESENCE_FOLDERS, processWork, type MailboxSession, type SyncDeps, type WorkResult } from '../services/indexSync/work.js';
import { RETRY_AFTER_MAX_MS, WriterClient, type PartitionRef, type TagVersion, type Work } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';

const T0 = Date.parse('2026-12-21T09:00:00Z');
const owner = (n: number): string => `${String(n).padStart(8, '0')}-0000-0000-0000-000000000000`;
const KEY = randomBytes(32);
const HOUR = 3_600_000;
const DAY = 24 * HOUR;

// ── A fake index writer ──

interface FakePartition {
  owner: string;
  epoch: number;
  optIn: number;
  stopped: boolean;
  lease: string | null;
  heldUntil: number;
  cursors: Map<string, string>;
  check: Array<{ folderId: string; itemId: string }>;
  pinned: TagVersion | null;
  /** The list the current lease sent whole, or null. */
  whole: string[] | null;
  parts: string[];
  stored: Map<string, string>;
  /** For each folder, the version the walk from the start that stored its cursor was pinned to. */
  walkPinned: Map<string, number | null>;
  /** Its work is due the weekly presence check, until a presence call answers it. */
  presenceDue: boolean;
}

type Call = { call: string; body: Record<string, unknown> };

class FakeIndex {
  readonly partitions = new Map<string, FakePartition>();
  readonly calls: Call[] = [];
  newest: TagVersion | null = null;
  /** Called on every call before it is answered; may return an answer to send instead. */
  intercept?: (call: string, body: Record<string, unknown>) => unknown;

  constructor(readonly clock: { now: number }) {}

  add(o: string, opts: Partial<FakePartition> = {}): FakePartition {
    const p: FakePartition = { owner: o, epoch: 1, optIn: 5, stopped: false, lease: null, heldUntil: 0, cursors: new Map(), check: [], pinned: null, whole: null, parts: [], stored: new Map(), walkPinned: new Map(), presenceDue: false, ...opts };
    this.partitions.set(o, p);
    return p;
  }

  /** The highest policy revision sent to it. */
  revision = 0;

  private answer(result: Record<string, unknown>): unknown {
    return { contract: INDEX_PROTOCOL_VERSION, ok: true, ...result };
  }

  private refuse(code: string, extra: Record<string, unknown> = {}): unknown {
    return { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code, kind: code === 'unavailable' ? 'try_again' : 'refused', ...extra } };
  }

  /** The checks every message after due passes, in the protocol's order. */
  private gate(body: Record<string, unknown>): FakePartition | unknown {
    const ref = body.partition as PartitionRef;
    const p = ref.kind === 'mailbox' ? this.partitions.get(ref.owner) : undefined;
    if (!p) return this.refuse('invalid_request');
    if (p.stopped || (body.optInRecord as number) < p.optIn) return this.refuse('target_stopped');
    if (body.epoch !== p.epoch) return this.refuse('epoch_changed');
    if (body.lease !== p.lease || this.clock.now >= p.heldUntil) return this.refuse('lease_lost');
    return p;
  }

  transport = async (call: string, body: Record<string, unknown>): Promise<unknown> => {
    this.calls.push({ call, body: JSON.parse(JSON.stringify(body)) as Record<string, unknown> });
    await new Promise((r) => setImmediate(r));
    const replaced = this.intercept?.(call, body);
    if (replaced !== undefined) return replaced;
    if (call === 'due') {
      for (const p of this.partitions.values()) {
        if (p.stopped || this.clock.now < p.heldUntil) continue;
        p.lease = randomBytes(12).toString('hex');
        p.heldUntil = this.clock.now + 600_000;
        p.whole = null;
        p.parts = [];
        return this.answer({
          work: {
            partition: { kind: 'mailbox', owner: p.owner },
            epoch: p.epoch,
            optInRecord: p.optIn,
            // Pinned work lists only the cursors stored during a walk pinned to the same version.
            cursors: [...p.cursors]
              .filter(([folderId]) => !p.pinned || p.walkPinned.get(folderId) === p.pinned.number)
              .map(([folderId, cursor]) => ({ source: { kind: 'mail_folder', folderId }, cursor })),
            check: p.check.map((c) => ({ source: { kind: 'mail_folder', folderId: c.folderId }, itemId: c.itemId })),
            pinned: p.pinned,
            presenceCheck: p.presenceDue,
            lease: p.lease,
            heldUntil: new Date(p.heldUntil).toISOString(),
          },
        });
      }
      return this.answer({ work: null });
    }
    if (call === 'policy_revision') {
      this.revision = Math.max(this.revision, body.revision as number);
      return this.answer({ revision: this.revision });
    }
    const gated = this.gate(body);
    if (!(gated && typeof gated === 'object' && 'owner' in gated)) return gated;
    const p = gated as FakePartition;
    if (call === 'sources') {
      if (body.overLimit) return this.refuse('source_list_over_limit');
      p.parts.push(...(body.sources as Array<{ folderId: string }>).map((s) => s.folderId));
      if (body.last) p.whole = [...p.parts];
      return this.answer({ part: body.part, ...(body.last ? { firstPass: 'running' } : {}) });
    }
    if (call === 'write') {
      const folderId = (body.source as { folderId: string }).folderId;
      if (!p.whole || !p.whole.includes(folderId)) return this.refuse('invalid_request');
      const update = body.listUpdate as { digest: string; replaces: TagVersion | null } | undefined;
      const tags = body.tags as { version: TagVersion | null } | null;
      let tagList: TagVersion | undefined;
      if (update) {
        if (this.newest && update.digest === this.newest.digest) tagList = this.newest;
        else if ((update.replaces === null && this.newest === null) || (update.replaces && this.newest && update.replaces.number === this.newest.number && update.replaces.digest === this.newest.digest)) {
          this.newest = { number: (this.newest?.number ?? 0) + 1, digest: update.digest };
          tagList = this.newest;
        } else return this.refuse('tag_list_stale', { newest: this.newest });
      } else if (tags === null ? this.newest !== null : !p.pinned && (tags.version?.number !== this.newest?.number || tags.version?.digest !== this.newest?.digest)) {
        return this.refuse('tag_list_stale', { newest: this.newest });
      }
      p.cursors.set(folderId, body.cursor as string);
      // A walk from the start takes the work's pinned version; a page followed from a cursor keeps its walk's.
      if (body.fromCursor === null) p.walkPinned.set(folderId, p.pinned?.number ?? null);
      for (const item of body.items as Array<{ itemId: string; change: string }>) p.stored.set(item.itemId, item.change);
      return this.answer({ written: (body.items as unknown[]).length, removed: 0, ...(tagList ? { tagList } : {}) });
    }
    if (call === 'check_results') {
      const items = body.items as Array<{ outcome: string }>;
      return this.answer({ confirmed: items.filter((i) => i.outcome === 'allowed').length, removed: items.filter((i) => i.outcome === 'removed').length });
    }
    if (call === 'pinned_list_lost') return this.answer({});
    if (call === 'presence') {
      const items = body.items as Array<{ source: unknown; itemId: string }>;
      p.presenceDue = false;
      return this.answer({ stored: items.filter((i) => p.stored.get(i.itemId) === 'changed') });
    }
    return this.refuse('invalid_request');
  };

  callsFor(o: string, call?: string): Call[] {
    return this.calls.filter((c) => (call === undefined || c.call === call) && (c.body.partition as { owner?: string } | undefined)?.owner === o);
  }
}

// ── Fake mailboxes ──

interface Mailbox {
  owner: string;
  optIn: number;
  /** This server's stop record covers the grant. */
  stopped: boolean;
  folders: Map<string, string[]>;
  reads: string[];
  /** Items whose read has no verdict yet. */
  tryAgain: Set<string>;
  /** Items policy refuses, and items read without text. */
  removed: Set<string>;
  noText: Set<string>;
  /** When each item last changed. Two days before T0 when not set. */
  changedAt: Map<string, number>;
  /** The recent-mail listing fails. */
  recentFails: boolean;
  /** Run inside every read, before it answers. */
  onRead?: (op: string) => Promise<void> | void;
}

function mailbox(o: string, folders: Record<string, string[]> = { inbox: ['m1', 'm2'] }): Mailbox {
  return { owner: o, optIn: 5, stopped: false, folders: new Map(Object.entries(folders)), reads: [], tryAgain: new Set(), removed: new Set(), noText: new Set(), changedAt: new Map(), recentFails: false };
}

function sessionFor(box: Mailbox): MailboxSession {
  const read = async (op: string): Promise<void> => {
    // As the real session's checks do before every operation: the stop record first, nothing read past it.
    if (box.stopped) throw new GrantRefused('stopped', 'stopped');
    box.reads.push(op);
    await new Promise((r) => setImmediate(r));
    await box.onRead?.(op);
  };
  return {
    grantId: `grant-${box.owner}`,
    ownerId: box.owner,
    optInNumber: box.optIn,
    async listFolders() {
      await read('folders');
      return { overLimit: false, folderIds: [...box.folders.keys()] };
    },
    async readChanges(folder, cursor) {
      await read(`changes:${folder.folderId}:${cursor ?? 'start'}`);
      if (cursor === 'expired') throw new ChangeFeedRefused('cursor-expired', 'expired');
      if (cursor && !cursor.startsWith(`h-${folder.folderId}`)) throw new ChangeFeedRefused('cursor-invalid', 'not ours');
      const ids = cursor ? [] : (box.folders.get(folder.folderId) ?? []);
      const page: ChangePage = { changes: ids.map((id) => ({ id, change: 'upsert' })), cursor: `h-${folder.folderId}-${cursor ? 2 : 1}`, complete: true, policyRevision: 3 };
      return page;
    },
    async batchRead(folder, ids) {
      await read(`read:${folder.folderId}`);
      return ids.map((itemId): ReadOutcome => {
        if (box.tryAgain.has(itemId)) return { itemId, outcome: 'try_again', reason: 'throttled' };
        if (box.removed.has(itemId)) return { itemId, outcome: 'removed' };
        const chunks = box.noText.has(itemId) ? [] : [{ number: 0, text: `text of ${itemId}` }];
        return { itemId, outcome: 'changed', contentVersion: `c2:${itemId}`, itemDate: '2026-12-20T10:00:00Z', names: { subject: `about ${itemId}` }, chunks };
      });
    },
    async recentItems(folder, window, top) {
      await read(`recent:${folder.folderId}`);
      if (box.recentFails) throw new Error('Graph 503');
      const after = Date.parse(window.changedAfter);
      const before = Date.parse(window.changedBefore);
      const at = (id: string) => box.changedAt.get(id) ?? T0 - 2 * DAY;
      return (box.folders.get(folder.folderId) ?? [])
        .filter((id) => at(id) >= after && at(id) <= before)
        .sort((a, b) => at(b) - at(a))
        .slice(0, top);
    },
    async batchCheck(folder, ids) {
      await read(`check:${folder.folderId}`);
      return ids.map((itemId): CheckOutcome => ({ itemId, outcome: 'allowed' }));
    },
  };
}

// ── Wiring ──

interface Rig {
  clock: { now: number };
  index: FakeIndex;
  boxes: Map<string, Mailbox>;
  deps: SyncDeps;
  switchState: { value: SwitchState };
  enabled: { value: boolean };
  walks: WalkScope[];
  walkVerdict: { value: WalkVerdict };
  tags: { value: SyncTagRead };
  stopsRecorded: Array<{ owner: string; record: number }>;
  succeeded: string[];
  /** Every wait inside a work; each moves the clock on. */
  sleeps: number[];
}

function rig(): Rig {
  const clock = { now: T0 };
  const index = new FakeIndex(clock);
  const boxes = new Map<string, Mailbox>();
  const switchState = { value: 'running' as SwitchState };
  const enabled = { value: true };
  const walks: WalkScope[] = [];
  const walkVerdict = { value: 'allowed' as WalkVerdict };
  const tags = { value: { kind: 'off' } as SyncTagRead };
  const stopsRecorded: Rig['stopsRecorded'] = [];
  const succeeded: string[] = [];
  const sleeps: number[] = [];
  const deps: SyncDeps = {
    writer: new WriterClient((call, body) => index.transport(call, body)),
    async openGrant(o, optIn) {
      const box = boxes.get(o);
      if (!box) throw new GrantRefused('not-found', 'no grant');
      // As openGrantForSync does: the stop record and the number, before anything is read.
      if (box.stopped) throw new GrantRefused('stopped', 'stopped');
      if (box.optIn !== optIn) throw new GrantRefused('opt-in-mismatch', 'numbers differ');
      return sessionFor(box);
    },
    async noteSucceeded(o) {
      succeeded.push(o);
    },
    async recordIndexStop(o, record) {
      stopsRecorded.push({ owner: o, record });
      const box = boxes.get(o);
      if (box && box.optIn < record) box.stopped = true;
    },
    policyRevision: async () => 3,
    endedOwners: async () => [],
    readSwitch: async () => switchState.value,
    async claimFullWalk(scope) {
      walks.push(scope);
      return walkVerdict.value;
    },
    readTags: async () => tags.value,
    enabled: () => enabled.value,
    now: () => clock.now,
    async sleep(ms) {
      sleeps.push(ms);
      clock.now += ms;
      return true;
    },
    stopped: () => false,
  };
  return { clock, index, boxes, deps, switchState, enabled, walks, walkVerdict, tags, stopsRecorded, succeeded, sleeps };
}

async function dueWork(r: Rig): Promise<Work> {
  const due = await r.deps.writer.due(3, []);
  if (!due.ok || !due.result.work) throw new Error('nothing due');
  return due.result.work;
}

function add(r: Rig, o: string, folders?: Record<string, string[]>, partition: Partial<FakePartition> = {}): Mailbox {
  const box = mailbox(o, folders);
  r.boxes.set(o, box);
  r.index.add(o, partition);
  return box;
}

// ── Tests ──

describe('one work', () => {
  it('sends the whole source list before any write, and every message carries the work', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { inbox: ['m1', 'm2'], archive: ['m3'] }, { check: [{ folderId: 'inbox', itemId: 'm9' }] });
    const work = await dueWork(r);
    const result = await processWork(work, r.deps, newTagState());
    expect(result).toEqual({ outcome: 'done', written: 3, checked: 1 });

    const calls = r.index.callsFor(o).map((c) => c.call);
    expect(calls[0]).toBe('sources');
    expect(calls.filter((c) => c === 'write')).toHaveLength(2);
    expect(calls).toContain('check_results');
    for (const c of r.index.callsFor(o)) {
      expect(c.body).toMatchObject({ epoch: work.epoch, optInRecord: work.optInRecord, lease: work.lease, policyRevision: 3 });
    }
    expect(r.index.partitions.get(o)!.whole!.sort()).toEqual(['archive', 'inbox']);
    // Both folders had no cursor: each walk from the start was counted.
    expect(r.walks.map((w) => w.source).sort()).toEqual(['mail_folder:archive', 'mail_folder:inbox']);
    expect(r.succeeded).toEqual([o]);

    // The next work follows the stored cursors and walks nothing from the start.
    r.clock.now += 700_000;
    r.walks.length = 0;
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(r.walks).toEqual([]);
    const writes = r.index.callsFor(o, 'write').slice(2);
    expect(writes.map((w) => w.body.fromCursor).sort()).toEqual(['h-archive-1', 'h-inbox-1']);
    expect(writes.every((w) => w.body.more === false)).toBe(true);
  });

  it('a site\'s work is not read without a site reader', async () => {
    const r = rig();
    const site: Work = { partition: { kind: 'site', site: 'contoso.sharepoint.com,1,2' }, epoch: 1, optInRecord: 1, cursors: [], check: [], pinned: null, presenceCheck: false, lease: 'l', heldUntil: new Date(T0 + 600_000).toISOString() };
    let opened = false;
    r.deps.openGrant = async () => {
      opened = true;
      throw new Error('opened');
    };
    expect(await processWork(site, r.deps, newTagState())).toEqual({ outcome: 'not_read', why: 'site' });
    expect(opened).toBe(false);
    expect(r.index.calls).toEqual([]);
  });

  it('a page with an item that has no verdict yet is never sent', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1', 'm2'] });
    box.tryAgain.add('m2');
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(r.index.callsFor(o, 'write')).toEqual([]);
    expect(r.index.partitions.get(o)!.cursors.size).toBe(0);
  });

  it('a page larger than one write goes as a chain on one cursor', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { inbox: Array.from({ length: 45 }, (_, i) => `m${i}`) });
    await processWork(await dueWork(r), r.deps, newTagState());
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes.map((w) => (w.items as unknown[]).length)).toEqual([20, 20, 5]);
    expect(writes.map((w) => w.fromCursor)).toEqual([null, 'h-inbox-1', 'h-inbox-1']);
    expect(writes.map((w) => w.cursor)).toEqual(['h-inbox-1', 'h-inbox-1', 'h-inbox-1']);
    expect(writes.map((w) => w.more)).toEqual([true, true, false]);
  });

  it('a list over the limit sends only the marker and writes nothing', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    const real = r.deps.openGrant;
    r.deps.openGrant = async (x, n) => ({ ...(await real(x, n)), listFolders: async () => ({ overLimit: true }) });
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'sources:source_list_over_limit' });
    const sources = r.index.callsFor(o, 'sources');
    expect(sources.map((s) => s.body)).toEqual([expect.objectContaining({ part: 0, last: true, overLimit: true, sources: [] })]);
    expect(r.index.callsFor(o, 'write')).toEqual([]);
  });

  it.each([
    ['a folder with no id', 'Graph returned a folder with no id'],
    // What listMailSources throws for a page carrying "@odata.nextLink": null.
    ['a null next link', 'Graph returned a folder page with a next link that is not a link'],
    // And for a next link that repeats or cycles, or a walk past its page bound.
    ['a repeated next link', 'Graph returned a folder link the list had already followed'],
    // And for a next link into any listing but the one being paged.
    ['a next link to another listing', 'Graph returned a folder link to a different listing'],
    ['a walk past its page bound', 'Graph returned more folder pages than the list can need'],
  ])('a folder list Graph answered malformed (%s) sends no source list and writes nothing', async (_, message) => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    const real = r.deps.openGrant;
    r.deps.openGrant = async (x, n) => ({
      ...(await real(x, n)),
      listFolders: async () => {
        throw new ChangeFeedRefused('graph-malformed', message);
      },
    });
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'sources:graph-malformed' });
    expect(r.index.callsFor(o)).toEqual([]);
    expect(r.index.partitions.get(o)!.whole).toBeNull();
  });
});

describe('a target stopped on this server is never read', () => {
  it('not when this server\'s stop record covers the grant', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o);
    box.stopped = true;
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'not_read', why: 'grant:stopped' });
    expect(box.reads).toEqual([]);
    expect(r.index.callsFor(o)).toEqual([]);
  });

  it('not when the index names another opt-in number', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, undefined, { optIn: 9 });
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'not_read', why: 'grant:opt-in-mismatch' });
    expect(box.reads).toEqual([]);
  });

  it('not when the stop lands after the work was handed out, before the folder list', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'], archive: ['m2'] });
    let opened = false;
    const openGrant = r.deps.openGrant;
    r.deps.openGrant = async (who, optIn) => {
      const session = await openGrant(who, optIn);
      opened = true;
      // An opt-out, an administrator or the webhook writes this server's stop record now.
      box.stopped = true;
      return session;
    };
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(opened).toBe(true);
    expect(result).toEqual({ outcome: 'dropped', why: 'grant:stopped' });
    expect(box.reads).toEqual([]);
    expect(r.index.callsFor(o, 'sources')).toEqual([]);
    expect(r.index.callsFor(o, 'write')).toEqual([]);
  });
});

/**
 * A stop the index makes on its own reaches this server only as a
 * `target_stopped` refusal: the contract has no call that asks whether a
 * target is still live before a read, and the source list has to be read
 * before it can be sent. So these tests hold the narrower guarantee
 * docs/index-sync.md states, not zero reads.
 */
describe('a target stopped only on the index', () => {
  it('costs the one folder-list read already started, no message, and ends the grant here', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'], archive: ['m2'] });
    const work = await dueWork(r);
    // Stopped on the index between due and the source list; this server's record doesn't know.
    r.index.partitions.get(o)!.stopped = true;
    const result = await processWork(work, r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'sources:target_stopped' });
    // Exactly the folder list: no change feed page, no message read, no check.
    expect(box.reads).toEqual(['folders']);
    expect(r.index.callsFor(o, 'write')).toEqual([]);
    expect(r.index.callsFor(o, 'check_results')).toEqual([]);
    expect(r.stopsRecorded).toEqual([{ owner: o, record: work.optInRecord + 1 }]);
    // And the next work is never read: the grant is ended here, whatever the index hands out.
    r.index.partitions.get(o)!.stopped = false;
    r.clock.now += 700_000;
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'not_read', why: 'grant:stopped' });
    expect(box.reads).toEqual(['folders']);
  });

  it('part way through a walk, nothing is read after the refusal', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'], c: ['m3'] });
    let writes = 0;
    r.index.intercept = (call) => {
      if (call === 'write' && ++writes === 1) r.index.partitions.get(o)!.stopped = true;
      return undefined;
    };
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'write:target_stopped' });
    const readsAfter = box.reads.slice(box.reads.findIndex((x) => x.startsWith('read:')) + 1);
    expect(readsAfter).toEqual([]);
  });
});

describe('the firm-wide switch', () => {
  it('stops a work at its next step', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'], c: ['m3'] });
    box.onRead = (op) => {
      if (op === 'read:a') r.switchState.value = 'stopped';
    };
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'halted', why: 'switch' });
    expect(box.reads.at(-1)).toBe('read:a');
    expect(r.index.callsFor(o, 'write')).toEqual([]);
  });

  it('while stopped, the loop doesn\'t even ask what is due', async () => {
    const r = rig();
    add(r, owner(1));
    r.switchState.value = 'stopped';
    const loop = new SyncLoop(r.deps, 1);
    expect(await loop.once()).toBe(SWITCHED_OFF_WAIT_MS);
    r.switchState.value = 'running';
    r.enabled.value = false;
    expect(await loop.once()).toBe(SWITCHED_OFF_WAIT_MS);
    expect(r.index.calls).toEqual([]);
  });
});

describe('the policy revision', () => {
  function revisionRig(): { r: Rig; revision: { value: number }; loop: SyncLoop } {
    const r = rig();
    const revision = { value: 3 };
    const loop = new SyncLoop({ ...r.deps, policyRevision: async () => revision.value }, 1);
    return { r, revision, loop };
  }

  it('is sent before the first due, and due carries the same one', async () => {
    const { r, loop } = revisionRig();
    await loop.once();
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due']);
    expect(r.index.calls[0].body).toMatchObject({ contract: INDEX_PROTOCOL_VERSION, revision: 3 });
    expect(r.index.calls[1].body).toMatchObject({ policyRevision: 3 });
  });

  it('is not sent again while it stays where the index acknowledged it, and is sent once when it rises', async () => {
    const { r, revision, loop } = revisionRig();
    await loop.once();
    await loop.once();
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due', 'due']);
    revision.value = 4;
    await loop.once();
    await loop.once();
    expect(r.index.calls.slice(3).map((c) => c.call)).toEqual(['policy_revision', 'due', 'due']);
    expect(r.index.calls[3].body).toMatchObject({ revision: 4 });
  });

  it('is not sent when the index already has a higher one', async () => {
    const { r, revision, loop } = revisionRig();
    r.index.revision = 9;
    await loop.once();
    revision.value = 8;
    await loop.once();
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due', 'due']);
  });

  it.each([
    ['refused', { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'unavailable', kind: 'try_again' } }],
    ['unanswered', { contract: INDEX_PROTOCOL_VERSION, ok: true }],
    ['answered with a lower revision', { contract: INDEX_PROTOCOL_VERSION, ok: true, revision: 2 }],
  ])('%s, it still asks what is due, and sends it again before the next ask', async (_, answer) => {
    const { r, loop } = revisionRig();
    r.index.intercept = (c) => (c === 'policy_revision' ? answer : undefined);
    await loop.once();
    r.index.intercept = undefined;
    await loop.once();
    await loop.once();
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due', 'policy_revision', 'due', 'due']);
  });

  describe('with workers asking together while the call is out', () => {
    // Holds every policy_revision answer until released, so the workers' asks overlap it.
    function held(r: Rig, answer?: object): { release: () => void; out: () => number } {
      let release!: () => void;
      const gate = new Promise<void>((res) => (release = res));
      let out = 0;
      r.index.intercept = (c, body) => {
        if (c !== 'policy_revision') return undefined;
        out++;
        const revision = (body as { revision: number }).revision;
        return gate.then(() => answer ?? { contract: INDEX_PROTOCOL_VERSION, ok: true, revision });
      };
      return { release, out: () => out };
    }
    async function together(asks: Promise<unknown>[], h: { release: () => void; out: () => number }): Promise<void> {
      while (h.out() === 0) await new Promise((res) => setImmediate(res));
      // Let every other ask reach the call before it is answered.
      for (let i = 0; i < 20; i++) await new Promise((res) => setImmediate(res));
      h.release();
      await Promise.all(asks);
    }

    it('it is sent once at startup', async () => {
      const { r, loop } = revisionRig();
      const h = held(r);
      await together([loop.once(), loop.once(), loop.once(), loop.once()], h);
      const calls = r.index.calls.map((c) => c.call);
      expect(calls.filter((c) => c === 'policy_revision')).toHaveLength(1);
      expect(calls.filter((c) => c === 'due')).toHaveLength(4);
    });

    it('it is sent once after it rises', async () => {
      const { r, revision, loop } = revisionRig();
      await loop.once();
      revision.value = 4;
      const h = held(r);
      await together([loop.once(), loop.once(), loop.once(), loop.once()], h);
      const sent = r.index.calls.filter((c) => c.call === 'policy_revision');
      expect(sent.map((c) => c.body)).toEqual([expect.objectContaining({ revision: 3 }), expect.objectContaining({ revision: 4 })]);
    });

    it('it is sent once between loops built on one shared state', async () => {
      const r = rig();
      const state = newLoopState();
      const deps = { ...r.deps, policyRevision: async () => 3 };
      const h = held(r);
      await together([new SyncLoop(deps, 1, undefined, state).once(), new SyncLoop(deps, 1, undefined, state).once()], h);
      expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due', 'due']);
    });

    it('a rise while the lower one is out is sent once, after that answer', async () => {
      const { r, revision, loop } = revisionRig();
      const h = held(r);
      const first = loop.once();
      while (h.out() === 0) await new Promise((res) => setImmediate(res));
      revision.value = 4;
      const later = [loop.once(), loop.once()];
      for (let i = 0; i < 20; i++) await new Promise((res) => setImmediate(res));
      expect(h.out()).toBe(1);
      h.release();
      await Promise.all([first, ...later]);
      const sent = r.index.calls.filter((c) => c.call === 'policy_revision');
      expect(sent.map((c) => c.body)).toEqual([expect.objectContaining({ revision: 3 }), expect.objectContaining({ revision: 4 })]);
      expect(r.index.calls.filter((c) => c.call === 'due')).toHaveLength(3);
    });

    it('a refusal is sent again once before the next asks, not once per worker', async () => {
      const { r, loop } = revisionRig();
      const h = held(r, { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'unavailable', kind: 'try_again' } });
      await together([loop.once(), loop.once(), loop.once()], h);
      r.index.intercept = undefined;
      await Promise.all([loop.once(), loop.once(), loop.once()]);
      expect(r.index.calls.filter((c) => c.call === 'policy_revision')).toHaveLength(2);
    });

    it('a stop that lands while another worker\'s call is out is not followed by due', async () => {
      const { r, loop } = revisionRig();
      const h = held(r);
      const asks = [loop.once(), loop.once()];
      while (h.out() === 0) await new Promise((res) => setImmediate(res));
      for (let i = 0; i < 20; i++) await new Promise((res) => setImmediate(res));
      r.switchState.value = 'stopped';
      h.release();
      expect(await Promise.all(asks)).toEqual([SWITCHED_OFF_WAIT_MS, SWITCHED_OFF_WAIT_MS]);
      expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision']);
    });
  });

  it('held open while the loop stops, it is not followed by due', async () => {
    const { r } = revisionRig();
    add(r, owner(1));
    let loop!: SyncLoop;
    let release!: () => void;
    const held = new Promise<void>((res) => (release = res));
    let stopping: Promise<void> | undefined;
    r.index.intercept = (c) => {
      if (c !== 'policy_revision') return undefined;
      // Answer only once the loop has been told to stop.
      stopping = loop.stop();
      return held.then(() => ({ contract: INDEX_PROTOCOL_VERSION, ok: true, revision: 3 }));
    };
    const hooks: LoopHooks = {
      async sleep(_ms, stopped) {
        while (!stopped()) await new Promise((res) => setImmediate(res));
      },
      random: () => 0.5,
    };
    loop = new SyncLoop({ ...r.deps, policyRevision: async () => 3 }, 1, hooks);
    loop.start();
    while (!stopping) await new Promise((res) => setImmediate(res));
    release();
    await stopping;
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision']);
  });

  it('held open while the switch is turned off, it is not followed by due', async () => {
    const { r, loop } = revisionRig();
    add(r, owner(1));
    r.index.intercept = (c) => {
      if (c === 'policy_revision') r.switchState.value = 'stopped';
      return undefined;
    };
    expect(await loop.once()).toBe(SWITCHED_OFF_WAIT_MS);
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision']);
  });

  it('is not sent while the switch says stop', async () => {
    const { r, loop } = revisionRig();
    r.switchState.value = 'stopped';
    expect(await loop.once()).toBe(SWITCHED_OFF_WAIT_MS);
    expect(r.index.calls).toEqual([]);
  });
});

describe('the full-resync cap', () => {
  it('a held folder isn\'t walked; one with a cursor is followed without asking', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'], archive: ['m2'] }, { cursors: new Map([['archive', 'h-archive-1']]) });
    r.walkVerdict.value = 'held';
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(r.walks.map((w) => w.source)).toEqual(['mail_folder:inbox']);
    expect(box.reads.filter((x) => x.startsWith('changes:'))).toEqual(['changes:archive:h-archive-1']);
  });

  it('a dead cursor walks from the start only if the cap allows it', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'] }, { cursors: new Map([['inbox', 'expired']]) });
    r.walkVerdict.value = 'wait';
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(box.reads.filter((x) => x.startsWith('changes:'))).toEqual(['changes:inbox:expired']);
    expect(r.walks).toHaveLength(1);
    r.walkVerdict.value = 'allowed';
    r.clock.now += 700_000;
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(box.reads.filter((x) => x.startsWith('changes:')).slice(1)).toEqual(['changes:inbox:expired', 'changes:inbox:start']);
  });

  it('a cursor the feed did not issue for that folder is never followed and never walks it from the start', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'], archive: ['m2'] }, { cursors: new Map([['inbox', 'h-archive-1']]) });
    await processWork(await dueWork(r), r.deps, newTagState());
    const reads = box.reads.filter((x) => x.startsWith('changes:'));
    expect(reads).toContain('changes:inbox:h-archive-1');
    expect(reads).not.toContain('changes:inbox:start');
    expect(r.walks.map((w) => w.source)).toEqual(['mail_folder:archive']);
    const written = r.index.callsFor(o, 'write').map((w) => (w.body.source as { folderId: string }).folderId);
    expect(written).toEqual(['archive']);
  });
});

describe('the tag list', () => {
  const entries = [{ number: 1, name: 'Project Larch', otherNames: [], type: 'deal', description: '' }];

  it('the first write carries the update, the next the version the index gave it', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'], b: ['m2'] });
    r.tags.value = describeRead(entries, KEY);
    const state = newTagState();
    await processWork(await dueWork(r), r.deps, state);
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes[0].listUpdate).toMatchObject({ replaces: null });
    // A mailbox write carries the whole list for name matching.
    expect(writes[0].tags).toEqual({ version: null, entries });
    expect(writes[1].listUpdate).toBeUndefined();
    expect(writes[1].tags).toEqual({ version: { number: 1, digest: expect.any(String) }, entries });
    expect(state.lastAccepted).toEqual(r.index.newest);
  });

  it('a stale refusal is answered by replacing the index\'s newest version', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    r.tags.value = describeRead(entries, KEY);
    const state = newTagState();
    const result = await processWork(await dueWork(r), r.deps, state);
    expect(result.outcome).toBe('done');
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes[0].listUpdate).toMatchObject({ replaces: null });
    expect(writes[1].listUpdate).toMatchObject({ replaces: { number: 7, digest: 'older-list-digest-aaaa' } });
    expect(state.lastAccepted).toMatchObject({ number: 8 });
  });

  it('a stale refusal naming a wait sends the replacement only after it', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    r.tags.value = describeRead(entries, KEY);
    const writeTimes: number[] = [];
    r.index.intercept = (c) => {
      if (c !== 'write') return undefined;
      writeTimes.push(r.clock.now);
      return writeTimes.length === 1
        ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', retryAfterSeconds: 30, newest: r.index.newest } }
        : undefined;
    };
    const state = newTagState();
    expect((await processWork(await dueWork(r), r.deps, state)).outcome).toBe('done');
    expect(r.sleeps).toEqual([30_000]);
    expect(writeTimes[1] - writeTimes[0]).toBeGreaterThanOrEqual(30_000);
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes[1].listUpdate).toMatchObject({ replaces: { number: 7, digest: 'older-list-digest-aaaa' } });
    expect(state.lastAccepted).toMatchObject({ number: 8 });
  });

  it('a stale refusal naming a wait past the hold ends the work: the loop backs off instead', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    r.tags.value = describeRead(entries, KEY);
    r.index.intercept = (c) =>
      c === 'write' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', retryAfterSeconds: 900, newest: r.index.newest } } : undefined;
    const state = newTagState();
    expect(await processWork(await dueWork(r), r.deps, state)).toEqual({ outcome: 'dropped', why: 'write:tag_list_stale', backOffMs: 900_000 });
    expect(r.sleeps).toEqual([]);
    expect(r.index.callsFor(o, 'write')).toHaveLength(1);
    // The next work still replaces the version the index named.
    expect(state.lastAccepted).toEqual({ number: 7, digest: 'older-list-digest-aaaa' });
  });

  it('a stale refusal reads the list again, and the replacement and the page carry the list as it reads now', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    const renamed = [{ ...entries[0], name: 'Project Larch 2027' }];
    r.tags.value = describeRead(entries, KEY);
    let reads = 0;
    const read = r.deps.readTags;
    r.deps.readTags = async () => {
      reads += 1;
      return read();
    };
    // The list changes after the first write was sent and before its refusal comes back.
    r.index.intercept = (c) => {
      if (c === 'write' && reads === 1) r.tags.value = describeRead(renamed, KEY);
      return undefined;
    };
    const state = newTagState();
    expect((await processWork(await dueWork(r), r.deps, state)).outcome).toBe('done');
    expect(reads).toBe(2);
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    const [refused, again] = writes as Array<{ listUpdate: { digest: string; replaces: TagVersion | null }; tags: unknown; cursor: string }>;
    expect(again.listUpdate.replaces).toEqual({ number: 7, digest: 'older-list-digest-aaaa' });
    expect(again.listUpdate.digest).not.toBe(refused.listUpdate.digest);
    expect(again.tags).toEqual({ version: null, entries: renamed });
    expect(again.cursor).toBe(refused.cursor);
  });

  it('a stale refusal whose second read can\'t be read whole ends the work', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    r.tags.value = describeRead(entries, KEY);
    r.index.intercept = (c) => {
      if (c === 'write') r.tags.value = { kind: 'unavailable', reason: 'read_failed' };
      return undefined;
    };
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'tags:unavailable' });
    expect(r.index.callsFor(o, 'write')).toHaveLength(1);
  });

  it('a pinned walk tags with the list kept for its version, and sends a changed list as an update at the pinned version', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'], b: ['m2'] });
    r.tags.value = describeRead(entries, KEY);
    const state = newTagState();
    await processWork(await dueWork(r), r.deps, state);
    const pinned = r.index.newest!;
    expect(state.kept.get(pinned.number)).toEqual({ digest: pinned.digest, entries });
    const renamed = [{ ...entries[0], name: 'Project Larch 2027' }];
    r.tags.value = describeRead(renamed, KEY);
    r.index.partitions.get(o)!.pinned = pinned;
    r.clock.now += 700_000;
    r.index.calls.length = 0;
    expect((await processWork(await dueWork(r), r.deps, state)).outcome).toBe('done');
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes.length).toBeGreaterThan(1);
    expect(writes.every((w) => JSON.stringify(w.tags) === JSON.stringify({ version: pinned, entries }))).toBe(true);
    expect(writes[0].listUpdate).toMatchObject({ replaces: pinned });
    expect(writes.slice(1).every((w) => w.listUpdate === undefined)).toBe(true);
    // The new version is kept too, for a walk pinned to it.
    expect(state.lastAccepted).toMatchObject({ number: pinned.number + 1 });
    expect(state.kept.get(pinned.number + 1)?.entries).toEqual(renamed);
  });

  it('a pinned walk whose list is gone, and reads as another version now, says so and writes nothing', async () => {
    const r = rig();
    const o = owner(1);
    const pinned = { number: 4, digest: 'pinned-version-digest' };
    add(r, o, undefined, { pinned });
    r.index.newest = { number: 6, digest: 'newer-version-digest-x' };
    r.tags.value = describeRead(entries, KEY);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'pinned_list_lost' });
    expect(r.index.callsFor(o, 'write')).toEqual([]);
    const lost = r.index.callsFor(o, 'pinned_list_lost');
    expect(lost).toHaveLength(1);
    expect(lost[0].body.pinned).toEqual(pinned);
  });

  it('a mailbox write carries the whole list, a site write none', () => {
    expect(entriesFor({ kind: 'mailbox', owner: owner(1) }, entries)).toEqual(entries);
    expect(entriesFor({ kind: 'site', site: 'contoso.sharepoint.com,1,2' }, entries)).toEqual([]);
  });

  it('keeps the entries of the last few versions only', () => {
    const state = newTagState();
    for (let n = 1; n <= KEPT_VERSIONS + 2; n++) keepVersion(state, { number: n, digest: `digest-${n}-aaaaaaaaaa` }, []);
    expect([...state.kept.keys()]).toEqual(Array.from({ length: KEPT_VERSIONS }, (_, i) => i + 3));
  });

  it('a list that can\'t be read whole writes nothing, and the check pass still runs', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, undefined, { check: [{ folderId: 'inbox', itemId: 'm1' }] });
    r.tags.value = { kind: 'unavailable', reason: 'read_failed' };
    await processWork(await dueWork(r), r.deps, newTagState());
    expect(r.index.callsFor(o, 'write')).toEqual([]);
    expect(r.index.callsFor(o, 'check_results')).toHaveLength(1);
  });
});

describe('the check pass', () => {
  it('checks and answers a list longer than one check result in groups of at most 20, across sources', async () => {
    const r = rig();
    const o = owner(1);
    // 45 items over three sources, interleaved: two folders on the list and one that isn't.
    const check = Array.from({ length: 45 }, (_, i) => ({ folderId: ['inbox', 'archive', 'gone'][i % 3], itemId: `c${i}` }));
    const box = add(r, o, { inbox: [], archive: [] }, { check });
    const realCheck = sessionFor(box).batchCheck;
    const checkSizes: number[] = [];
    r.deps.openGrant = async () => ({ ...sessionFor(box), async batchCheck(folder, ids) {
      checkSizes.push(ids.length);
      const out = await realCheck(folder, ids);
      // One item the check can't answer yet.
      return out.filter((x) => x.itemId !== 'c4');
    } });

    const result = await processWork(await dueWork(r), r.deps, newTagState());
    const sent = r.index.callsFor(o, 'check_results').map((c) => c.body.items as Array<{ source: { folderId: string }; itemId: string; outcome: string }>);
    expect(sent.map((items) => items.length)).toEqual([20, 20, 5]);
    // Every item answered once, in the order the index gave them.
    expect(sent.flat().map((i) => i.itemId)).toEqual(check.map((c) => c.itemId));
    for (const items of sent) expect(new Set(items.map((i) => i.source.folderId)).size).toBe(Math.min(items.length, 3));
    const outcome = new Map(sent.flat().map((i) => [i.itemId, i.outcome]));
    for (const c of check) {
      const want = c.folderId === 'gone' ? 'removed' : c.itemId === 'c4' ? 'try_again' : 'allowed';
      expect([c.itemId, outcome.get(c.itemId)]).toEqual([c.itemId, want]);
    }
    // The folder that isn't on the list is never read; the others are checked per group, never more than 20 at once.
    expect(box.reads.filter((x) => x === 'check:gone')).toEqual([]);
    expect(box.reads.filter((x) => x.startsWith('check:'))).toHaveLength(6);
    expect(Math.max(...checkSizes)).toBeLessThanOrEqual(20);
    expect(result).toEqual({ outcome: 'done', written: 0, checked: 44 });
  });

  it('a hold that runs out part way leaves the groups already answered, and sends nothing more', async () => {
    const r = rig();
    const o = owner(1);
    const check = Array.from({ length: 50 }, (_, i) => ({ folderId: i % 2 ? 'inbox' : 'archive', itemId: `c${i}` }));
    const box = add(r, o, { inbox: [], archive: [] }, { check });
    r.index.intercept = (call) => {
      // The first group's answers land, then the clock passes the loop's own deadline.
      if (call === 'check_results') r.clock.now += 560_000;
      return undefined;
    };
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'halted', why: 'hold' });
    expect(r.index.callsFor(o, 'check_results').map((c) => (c.body.items as unknown[]).length)).toEqual([20]);
    expect(box.reads.filter((x) => x.startsWith('check:'))).toHaveLength(2);
    expect(r.index.callsFor(o, 'write')).toEqual([]);
  });
});

describe('a hold that ends before the source list\'s own deadline', () => {
  /** The next work, with a hold 90 s long: the loop's own deadline is 30 s in, well before the list's. */
  async function shortHold(r: Rig, o: string): Promise<Work> {
    const work = await dueWork(r);
    const heldUntil = r.clock.now + 90_000;
    r.index.partitions.get(o)!.heldUntil = heldUntil;
    return { ...work, heldUntil: new Date(heldUntil).toISOString() };
  }

  it('running out between parts, the next part isn\'t sent', async () => {
    const r = rig();
    const o = owner(1);
    const folders = Object.fromEntries(Array.from({ length: 5_001 }, (_, i) => [`f${i}`, []]));
    const box = add(r, o, folders);
    r.index.intercept = (call) => {
      if (call === 'sources') r.clock.now += 45_000;
      return undefined;
    };
    const result = await processWork(await shortHold(r, o), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'halted', why: 'hold' });
    expect(r.index.callsFor(o, 'sources').map((c) => c.body.part)).toEqual([0]);
    expect(r.index.callsFor(o).map((c) => c.call)).toEqual(['sources']);
    expect(box.reads).toEqual(['folders']);
  });

  it('a wait for a part that fits the list\'s deadline but not the hold isn\'t waited', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'] });
    r.index.intercept = (call) => (call === 'sources' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'unavailable', kind: 'try_again', retryAfterSeconds: 60 } } : undefined);
    const result = await processWork(await shortHold(r, o), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'sources:unavailable', backOffMs: 60_000 });
    expect(r.sleeps).toEqual([]);
    expect(r.index.callsFor(o, 'sources')).toHaveLength(1);
    expect(box.reads).toEqual(['folders']);
  });
});

describe('a pinned pass', () => {
  const entries = [{ number: 1, name: 'Project Larch', otherNames: [], type: 'deal', description: '' }];
  const listed = describeRead(entries, KEY);
  // Pinned to the list as it reads, which the index accepted from this process before the pass.
  const pinned = { number: 4, digest: listed.kind === 'list' ? listed.digest : '' };
  function pinnedState(): ReturnType<typeof newTagState> {
    const state = newTagState();
    state.lastAccepted = pinned;
    return state;
  }
  /** Each change feed page takes three minutes, so a hold has room for three. */
  const PAGE_MS = 180_000;

  /** A mailbox whose folders take `pages` change feed pages each, two messages a page. */
  function paged(r: Rig, o: string, pages: Record<string, number>): Mailbox {
    const box = add(r, o, Object.fromEntries(Object.keys(pages).map((f) => [f, []])), {
      pinned,
      // Cursors stored before the pass: an ordinary walk's, so the pinned work doesn't list them.
      cursors: new Map(Object.keys(pages).map((f) => [f, `h-${f}-old`])),
    });
    const base = sessionFor(box);
    const session: MailboxSession = {
      ...base,
      async readChanges(folder, cursor) {
        box.reads.push(`changes:${folder.folderId}:${cursor ?? 'start'}`);
        r.clock.now += PAGE_MS;
        const at = cursor ? Number(cursor.split('-').pop()) : 0;
        const n = at + 1;
        const last = pages[folder.folderId] ?? 1;
        if (at >= last) return { changes: [], cursor: `h-${folder.folderId}-${at}`, complete: true, policyRevision: 3 };
        return {
          changes: [`${folder.folderId}-${n}a`, `${folder.folderId}-${n}b`].map((id) => ({ id, change: 'upsert' as const })),
          cursor: `h-${folder.folderId}-${n}`,
          complete: n >= last,
          policyRevision: 3,
        };
      },
    };
    const realOpen = r.deps.openGrant;
    r.deps.openGrant = async (owner, n) => (owner === o ? (await realOpen(owner, n), session) : realOpen(owner, n));
    return box;
  }

  /** Hand out and work leases until every folder's pinned walk has ended, or `max` leases. */
  async function runPass(r: Rig, o: string, folders: string[], max = 10): Promise<{ leases: number; results: WorkResult[] }> {
    const p = r.index.partitions.get(o)!;
    const ended = () => folders.every((f) => {
      const last = r.index.callsFor(o, 'write').filter((w) => (w.body.source as { folderId: string }).folderId === f).at(-1);
      return last !== undefined && last.body.more === false && p.walkPinned.get(f) === pinned.number;
    });
    const results: WorkResult[] = [];
    while (!ended() && results.length < max) {
      const work = await dueWork(r);
      results.push(await processWork(work, r.deps, pinnedState()));
      r.clock.now = Date.parse(work.heldUntil) + 1;
    }
    return { leases: results.length, results };
  }

  it('one longer than a hold carries on across leases from the cursors stored during it', async () => {
    const r = rig();
    const o = owner(1);
    const box = paged(r, o, { inbox: 5, archive: 2 });
    r.index.newest = { number: 6, digest: 'newer-version-digest-x' };
    r.tags.value = describeRead(entries, KEY);

    const { leases, results } = await runPass(r, o, ['inbox', 'archive']);

    // The pass doesn't fit one hold: it takes several leases, and it finishes.
    expect(leases).toBeGreaterThan(2);
    expect(results.slice(0, -1).every((x) => x.outcome === 'halted' && x.why === 'hold')).toBe(true);
    expect(results.at(-1)).toMatchObject({ outcome: 'done' });
    // Each folder was walked from the start once, so the cap was asked once each, never again.
    expect(r.walks.map((w) => w.source).sort()).toEqual(['mail_folder:archive', 'mail_folder:inbox']);
    expect(box.reads.filter((x) => x.endsWith(':start')).sort()).toEqual(['changes:archive:start', 'changes:inbox:start']);
    // The cursors stored before the pass were never followed.
    expect(box.reads.some((x) => x.endsWith('-old'))).toBe(false);
    // Every write, in every lease, carries exactly the pinned version.
    const writes = r.index.callsFor(o, 'write').map((w) => w.body);
    expect(writes.every((w) => (w.tags as { version: TagVersion }).version.number === pinned.number && (w.tags as { version: TagVersion }).version.digest === pinned.digest)).toBe(true);
    expect(writes.some((w) => w.listUpdate !== undefined)).toBe(false);
    // A later lease starts each folder where the last accepted page left it.
    const leaseOrder = [...new Set(writes.map((w) => w.lease as string))];
    expect(leaseOrder).toHaveLength(leases);
    for (const folderId of ['inbox', 'archive']) {
      let stored: string | null = null;
      for (const lease of leaseOrder) {
        const mine = writes.filter((w) => w.lease === lease && (w.source as { folderId: string }).folderId === folderId);
        if (mine.length === 0) continue;
        expect(mine[0].fromCursor).toBe(stored);
        stored = mine.at(-1)!.cursor as string;
      }
    }
    // Every page of both folders reached the index.
    expect([...r.index.partitions.get(o)!.stored.keys()].filter((k) => /^inbox-[1-5][ab]$/.test(k))).toHaveLength(10);
    expect([...r.index.partitions.get(o)!.stored.keys()].filter((k) => /^archive-[12][ab]$/.test(k))).toHaveLength(4);
  });

  it('a work the index hands out with no cursors asks the cap again, and a folder made to wait isn\'t read', async () => {
    const r = rig();
    const o = owner(1);
    const box = paged(r, o, { inbox: 5 });
    r.tags.value = listed;
    const first = await dueWork(r);
    await processWork(first, r.deps, pinnedState());
    expect(r.walks).toHaveLength(1);

    // An index that doesn't hand back the pass's cursors would restart the walk on every lease.
    r.index.partitions.get(o)!.walkPinned.clear();
    r.clock.now = Date.parse(first.heldUntil) + 1;
    r.walkVerdict.value = 'wait';
    box.reads.length = 0;
    const writesBefore = r.index.callsFor(o, 'write').length;
    await processWork(await dueWork(r), r.deps, pinnedState());
    expect(r.walks).toHaveLength(2);
    expect(box.reads.filter((x) => x.startsWith('changes:'))).toEqual([]);
    expect(r.index.callsFor(o, 'write')).toHaveLength(writesBefore);
  });
});

describe('two copies running together', () => {
  it('never work the same partition', async () => {
    const r = rig();
    for (let i = 1; i <= 6; i++) add(r, owner(i), { inbox: ['m1', 'm2', 'm3'], archive: ['m4'] });
    const active = new Map<string, number>();
    let maxActive = 0;
    const worked: string[] = [];
    const realOpen = r.deps.openGrant;
    r.deps.openGrant = async (o, n) => {
      const now = (active.get(o) ?? 0) + 1;
      active.set(o, now);
      maxActive = Math.max(maxActive, now);
      worked.push(o);
      return realOpen(o, n);
    };
    const onWork = (_res: WorkResult, p: PartitionRef): void => {
      if (p.kind === 'mailbox') active.set(p.owner, (active.get(p.owner) ?? 1) - 1);
    };
    let loops: SyncLoop[] = [];
    const hooks = {
      sleep: async (_ms: number, stopped: () => boolean) => {
        // Nothing due for this worker: the rest are held by the other workers, or done.
        if (!stopped()) await new Promise((res) => setImmediate(res));
      },
      random: () => 0.5,
      onWork,
    };
    loops = [new SyncLoop(r.deps, 2, hooks), new SyncLoop(r.deps, 2, hooks)];
    loops.forEach((l) => l.start());
    const allDone = (): boolean => [...r.index.partitions.values()].every((p) => p.stored.size === 4);
    for (let i = 0; i < 10_000 && !allDone(); i++) await new Promise((res) => setImmediate(res));
    await Promise.all(loops.map((l) => l.stop()));
    expect(maxActive).toBe(1);
    expect(new Set(worked).size).toBe(6);
    expect(worked).toHaveLength(6);
    for (let i = 1; i <= 6; i++) expect(r.index.partitions.get(owner(i))!.stored.size).toBe(4);
  });

  it('a copy whose hold ran out reads and writes nothing more, while the next holder syncs', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'] });
    let release!: () => void;
    const stalled = new Promise<void>((res) => (release = res));
    box.onRead = async (op) => {
      if (op === 'read:a' && !box.reads.includes('second')) await stalled;
    };
    const first = processWork(await dueWork(r), r.deps, newTagState());
    while (!box.reads.includes('read:a')) await new Promise((res) => setImmediate(res));

    // The hold runs out; the index hands the partition to the other copy, which syncs it.
    r.clock.now += 601_000;
    box.reads.push('second');
    const second = await processWork(await dueWork(r), r.deps, newTagState());
    expect(second.outcome).toBe('done');
    const before = { reads: box.reads.length, calls: r.index.calls.length };

    release();
    expect(await first).toEqual({ outcome: 'halted', why: 'hold' });
    expect(box.reads.length).toBe(before.reads);
    expect(r.index.calls.length).toBe(before.calls);
  });

  it('a hold the index ends early ends the source list too: a slow folder list sends nothing after it', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'] });
    const work = await dueWork(r);
    // Held for two minutes rather than ten (an early handoff, or the two clocks apart), so the
    // loop's own end is a minute in: well before the source list's usual limit.
    const short: Work = { ...work, heldUntil: new Date(r.clock.now + 120_000).toISOString() };
    box.onRead = (op) => {
      if (op === 'folders') r.clock.now += 90_000;
    };
    expect(await processWork(short, r.deps, newTagState())).toEqual({ outcome: 'halted', why: 'hold' });
    expect(box.reads).toEqual(['folders']);
    expect(r.index.callsFor(o)).toEqual([]);
  });

  /** A grant whose folder list takes `pages` Graph pages, running `beforePage` before each and `afterPage` after. */
  function pagedListing(r: ReturnType<typeof rig>, box: Mailbox, pages: number, afterPage: (n: number) => void): string[] {
    const read: string[] = [];
    const openGrant = r.deps.openGrant;
    r.deps.openGrant = async (who, optIn) => {
      const session = await openGrant(who, optIn);
      return {
        ...session,
        listFolders: async (_limit, beforePage) => {
          for (let n = 1; n <= pages; n++) {
            await beforePage?.();
            read.push(`page ${n}`);
            box.reads.push('folders');
            afterPage(n);
          }
          return { overLimit: false, folderIds: [...box.folders.keys()] };
        },
      };
    };
    return read;
  }

  it('a hold that runs out part way through a paged folder list requests no later page', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'] });
    const work = await dueWork(r);
    const read = pagedListing(r, box, 3, (n) => {
      if (n === 1) r.clock.now += 600_000;
    });
    expect(await processWork(work, r.deps, newTagState())).toEqual({ outcome: 'halted', why: 'hold' });
    expect(read).toEqual(['page 1']);
    expect(r.index.callsFor(o)).toEqual([]);
  });

  it('the loop stopping part way through a paged folder list requests no later page', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'] });
    const work = await dueWork(r);
    let stopping = false;
    r.deps.stopped = () => stopping;
    const read = pagedListing(r, box, 3, (n) => {
      if (n === 1) stopping = true;
    });
    expect(await processWork(work, r.deps, newTagState())).toEqual({ outcome: 'halted', why: 'stopping' });
    expect(read).toEqual(['page 1']);
    expect(r.index.callsFor(o)).toEqual([]);
  });

  it('no folder is listed once the hold the index named is within the margin', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o);
    const work = await dueWork(r);
    let listed = false;
    const openGrant = r.deps.openGrant;
    r.deps.openGrant = async (who, optIn) => {
      const session = await openGrant(who, optIn);
      // The grant took long enough to open that the hold is now inside its last minute.
      r.clock.now += 70_000;
      return { ...session, listFolders: async (limit) => ((listed = true), session.listFolders(limit)) };
    };
    const short: Work = { ...work, heldUntil: new Date(r.clock.now + 120_000).toISOString() };
    expect(await processWork(short, r.deps, newTagState())).toEqual({ outcome: 'halted', why: 'hold' });
    expect(listed).toBe(false);
    expect(box.reads).toEqual([]);
    expect(r.index.callsFor(o)).toEqual([]);
  });

  it('a write under a lease the index handed out again is refused, and the work stops', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'], b: ['m2'] });
    const work = await dueWork(r);
    // Another copy is handed the partition (its hold ended early on the index's clock).
    r.index.partitions.get(o)!.lease = 'someone-else';
    const result = await processWork(work, r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'sources:lease_lost' });
    expect(box.reads).toEqual(['folders']);
  });
});

describe('the index\'s word on when to come back', () => {
  const busy = (code: string, retryAfterSeconds?: number): unknown => ({
    contract: INDEX_PROTOCOL_VERSION,
    ok: false,
    refusal: { code, kind: 'try_again', ...(retryAfterSeconds === undefined ? {} : { retryAfterSeconds }) },
  });

  /** Run one worker until its first wait, and return that wait. */
  async function firstWait(r: Rig, random = 0.5): Promise<number> {
    const waits: number[] = [];
    const hooks: LoopHooks = {
      async sleep(ms, stopped) {
        waits.push(ms);
        while (!stopped()) await new Promise((res) => setImmediate(res));
      },
      random: () => random,
    };
    const loop = new SyncLoop(r.deps, 1, hooks);
    loop.start();
    while (waits.length === 0) await new Promise((res) => setImmediate(res));
    await loop.stop();
    return waits[0];
  }

  it.each([
    ['write', 'write:throttled'],
    ['check_results', 'check_results:throttled'],
  ])('a busy refusal on %s ends the work and names the wait', async (call, why) => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'], b: ['m2'] }, { check: [{ folderId: 'a', itemId: 'm1' }] });
    r.index.intercept = (c) => (c === call ? busy('throttled', 120) : undefined);
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why, backOffMs: 120_000 });
    // Nothing more goes to the index after it said it was busy.
    expect(r.index.calls.at(-1)?.call).toBe(call);
    expect(r.index.callsFor(o, call)).toHaveLength(1);
  });

  it('busy with no wait named, or no answer at all, still backs off', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'] }, { check: [{ folderId: 'a', itemId: 'm1' }] });
    r.index.intercept = (c) => (c === 'check_results' ? busy('unavailable') : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'check_results:unavailable', backOffMs: 0 });

    r.clock.now += 700_000;
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    r.index.intercept = (c) => (c === 'write' ? 'not an answer' : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'write:unavailable', backOffMs: 0 });
  });

  it('a wait named on a refusal that ends the work is kept too', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o);
    r.index.intercept = (c) => (c === 'sources' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'lease_lost', kind: 'refused', retryAfterSeconds: 45 } } : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'sources:lease_lost', backOffMs: 45_000 });
  });

  it('a part of the source list goes again only after the wait the index named', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'] });
    let refusals = 0;
    r.index.intercept = (c) => (c === 'sources' && refusals++ === 0 ? busy('unavailable', 5) : undefined);
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'done', written: 1, checked: 0 });
    expect(r.sleeps).toEqual([5_000]);
    expect(r.index.callsFor(o, 'sources')).toHaveLength(2);
  });

  it('stopping the loop during a wait for a source part ends the work: nothing more is sent or read', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'] });
    r.index.intercept = (c) => (c === 'sources' ? busy('unavailable', 30) : undefined);
    const results: WorkResult[] = [];
    const waits: number[] = [];
    let loop!: SyncLoop;
    let stopping!: Promise<void>;
    const hooks: LoopHooks = {
      async sleep(ms, stopped) {
        waits.push(ms);
        // The first wait is the one inside the work: stop the loop while it runs.
        if (waits.length === 1) stopping = loop.stop();
        while (!stopped()) await new Promise((res) => setImmediate(res));
      },
      random: () => 0.5,
      onWork: (res) => results.push(res),
    };
    loop = new SyncLoop(r.deps, 1, hooks);
    loop.start();
    while (!stopping) await new Promise((res) => setImmediate(res));
    await stopping;
    expect(waits[0]).toBe(30_000);
    expect(results).toEqual([{ outcome: 'halted', why: 'stopping' }]);
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due', 'sources']);
    expect(box.reads).toEqual(['folders']);
  });

  it('stopping the loop while a work reads the mailbox ends the work at its next step, with nothing more sent', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'] });
    const results: WorkResult[] = [];
    let loop!: SyncLoop;
    let stopping!: Promise<void>;
    // Stop the loop while the folder list is being read, with no wait anywhere in the work.
    box.onRead = (op) => {
      if (op === 'folders' && !stopping) stopping = loop.stop();
    };
    const hooks: LoopHooks = {
      async sleep(_ms, stopped) {
        while (!stopped()) await new Promise((res) => setImmediate(res));
      },
      random: () => 0.5,
      onWork: (res) => results.push(res),
    };
    loop = new SyncLoop(r.deps, 1, hooks);
    loop.start();
    while (!stopping) await new Promise((res) => setImmediate(res));
    await stopping;
    expect(results).toEqual([{ outcome: 'halted', why: 'stopping' }]);
    // The source list isn't sent and nothing is written; nothing more is read from the mailbox.
    expect(r.index.calls.map((c) => c.call)).toEqual(['policy_revision', 'due']);
    expect(box.reads).toEqual(['folders']);
    expect(r.succeeded).toEqual([]);
  });

  it('stopping the loop while a switch read is pending ends the work before its next call, at every step', async () => {
    // Stop during the n-th switch read, for every n a work makes; after the stop nothing more is read or sent.
    let stoppedAt = 0;
    for (let n = 1; ; n++) {
      const r = rig();
      const o = owner(1);
      const box = add(r, o, { a: ['m1', 'm2'], b: ['m3'] });
      const results: WorkResult[] = [];
      let loop!: SyncLoop;
      let stopping: Promise<void> | undefined;
      let seen: { calls: string[]; reads: string[] } | undefined;
      let reads = 0;
      const readSwitch = r.deps.readSwitch;
      r.deps.readSwitch = async () => {
        reads++;
        if (reads === n) {
          seen = { calls: r.index.calls.map((c) => c.call), reads: [...box.reads] };
          stopping = loop.stop();
        }
        return readSwitch();
      };
      const hooks: LoopHooks = {
        async sleep(_ms, stopped) {
          while (!stopped()) await new Promise((res) => setImmediate(res));
        },
        random: () => 0.5,
        onWork: (res) => {
          results.push(res);
          if (!stopping) stopping = loop.stop();
        },
      };
      loop = new SyncLoop(r.deps, 1, hooks);
      loop.start();
      while (!stopping) await new Promise((res) => setImmediate(res));
      await stopping;
      if (!seen) break; // the work made fewer than n switch reads: every step is covered
      stoppedAt = n;
      expect(r.index.calls.map((c) => c.call)).toEqual(seen.calls);
      expect(box.reads).toEqual(seen.reads);
      expect(r.succeeded).toEqual([]);
      expect(results.every((res) => res.outcome === 'halted' && res.why === 'stopping')).toBe(true);
    }
    // The work reaches the writer's source list and the mailbox, so the race was exercised past the first step.
    expect(stoppedAt).toBeGreaterThan(4);
  });

  it('a wait past the source list\'s deadline isn\'t waited in the work: the loop backs off instead', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { a: ['m1'] });
    r.index.intercept = (c) => (c === 'sources' ? busy('unavailable', 400) : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'sources:unavailable', backOffMs: 400_000 });
    expect(r.sleeps).toEqual([]);
    expect(r.index.callsFor(o, 'sources')).toHaveLength(1);
    expect(box.reads).toEqual(['folders']);
  });

  it('a stale tag list refusal that names a wait past the hold ends the work instead of being answered at once', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'] });
    r.index.newest = { number: 7, digest: 'older-list-digest-aaaa' };
    r.tags.value = describeRead([{ number: 1, name: 'Project Larch', otherNames: [], type: 'deal', description: '' }], KEY);
    r.index.intercept = (c) => (c === 'write' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'tag_list_stale', kind: 'refused', newest: r.index.newest, retryAfterSeconds: 900 } } : undefined);
    const state = newTagState();
    expect(await processWork(await dueWork(r), r.deps, state)).toEqual({ outcome: 'dropped', why: 'write:tag_list_stale', backOffMs: 900_000 });
    expect(r.index.callsFor(o, 'write')).toHaveLength(1);
    expect(r.sleeps).toEqual([]);
    // The next work replaces the index's newest version on its first write.
    expect(state.lastAccepted).toEqual({ number: 7, digest: 'older-list-digest-aaaa' });
    r.index.intercept = undefined;
    r.clock.now += 1_000_000;
    expect((await processWork(await dueWork(r), r.deps, state)).outcome).toBe('done');
    expect(r.index.callsFor(o, 'write').at(-1)?.body.listUpdate).toMatchObject({ replaces: { number: 7, digest: 'older-list-digest-aaaa' } });
  });

  it('throttled with no wait named isn\'t sent again at once', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'] });
    r.index.intercept = (c) => (c === 'sources' ? busy('throttled') : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'sources:throttled', backOffMs: 0 });
    expect(r.index.callsFor(o, 'sources')).toHaveLength(1);
  });

  it('a busy due is asked again no sooner than the index said', async () => {
    const r = rig();
    add(r, owner(1));
    r.index.intercept = (c) => (c === 'due' ? busy('throttled', 600) : undefined);
    for (const random of [0, 0.5, 0.999]) {
      const wait = await firstWait(r, random);
      expect(wait).toBeGreaterThanOrEqual(600_000);
      expect(wait).toBeLessThanOrEqual(RETRY_AFTER_MAX_MS);
    }
  });

  it('a day asked for is waited no longer than the bound', async () => {
    const r = rig();
    add(r, owner(1));
    r.index.intercept = (c) => (c === 'due' ? busy('throttled', 86_400) : undefined);
    expect(await firstWait(r, 0.999)).toBe(RETRY_AFTER_MAX_MS);
    expect(await firstWait(r, 0)).toBe(RETRY_AFTER_MAX_MS);
  });

  it('with no wait named, a busy due backs off as an unavailable one does', async () => {
    const r = rig();
    add(r, owner(1));
    r.index.intercept = (c) => (c === 'due' ? busy('throttled') : undefined);
    expect(await firstWait(r, 0.5)).toBe(UNAVAILABLE_WAIT_MS);
  });

  it('a work the index turned away part way doesn\'t lead straight to the next ask', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { a: ['m1'] });
    r.index.intercept = (c) => (c === 'write' ? busy('throttled', 90) : undefined);
    const wait = await firstWait(r, 0);
    expect(wait).toBeGreaterThanOrEqual(90_000);
    // One due, the work, and no second due before the wait.
    expect(r.index.calls.filter((c) => c.call === 'due')).toHaveLength(1);
  });
});

describe('the weekly presence check', () => {
  const inbox = (itemId: string) => ({ source: { kind: 'mail_folder', folderId: 'inbox' }, itemId });

  it('isn\'t answered unless the work is due one', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o);
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'done', written: 2, checked: 0 });
    expect(r.index.callsFor(o, 'presence')).toEqual([]);
    expect(box.reads.some((op) => op.startsWith('recent:'))).toBe(false);
  });

  it('is answered after the walk, under the work, with items changed between an hour and 30 days ago that policy allows and that have text', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['fresh', 'm1', 'notext', 'blocked', 'old'], archive: ['m2'] }, { presenceDue: true });
    box.changedAt.set('fresh', T0 - 30 * 60_000);
    box.changedAt.set('old', T0 - 31 * DAY);
    box.noText.add('notext');
    box.removed.add('blocked');
    const work = await dueWork(r);
    expect(work.presenceCheck).toBe(true);
    const result = await processWork(work, r.deps, newTagState());
    expect(result).toEqual({ outcome: 'done', written: 6, checked: 0, presence: { asked: 2, stored: 2 } });

    const calls = r.index.callsFor(o);
    expect(calls.at(-1)?.call).toBe('presence');
    expect(calls.filter((c) => c.call === 'presence')).toHaveLength(1);
    const asked = calls.at(-1)!.body;
    expect(asked).toMatchObject({ epoch: work.epoch, optInRecord: work.optInRecord, lease: work.lease, policyRevision: 3 });
    // Changed under an hour ago, over 30 days ago, without text, and refused by policy are all left out.
    expect(asked.items).toEqual([inbox('m1'), { source: { kind: 'mail_folder', folderId: 'archive' }, itemId: 'm2' }]);
    expect(r.index.partitions.get(o)!.presenceDue).toBe(false);
    expect(r.succeeded).toEqual([o]);
  });

  it('asks about at most 20, and lists no folder once it has them', async () => {
    const r = rig();
    const o = owner(1);
    const many = (prefix: string, n: number) => Array.from({ length: n }, (_, i) => `${prefix}${i}`);
    const box = add(r, o, { inbox: many('a', 15), archive: many('b', 10), later: ['c'] }, { presenceDue: true });
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toMatchObject({ outcome: 'done', presence: { asked: 20, stored: 20 } });
    const items = r.index.callsFor(o, 'presence')[0].body.items as Array<{ itemId: string }>;
    expect(items.map((i) => i.itemId)).toEqual([...many('a', 15), ...many('b', 5)]);
    expect(box.reads.filter((op) => op.startsWith('recent:'))).toEqual(['recent:inbox', 'recent:archive']);
  });

  it('looks in at most PRESENCE_FOLDERS folders, and a mailbox with nothing in the window answers with an empty pick', async () => {
    const r = rig();
    const o = owner(1);
    const folders = Object.fromEntries(Array.from({ length: PRESENCE_FOLDERS + 5 }, (_, i) => [`f${i}`, [`m${i}`]]));
    const box = add(r, o, folders, { presenceDue: true });
    for (let i = 0; i < PRESENCE_FOLDERS + 5; i++) box.changedAt.set(`m${i}`, T0 - 40 * DAY);
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toMatchObject({ outcome: 'done', presence: { asked: 0, stored: 0 } });
    expect(box.reads.filter((op) => op.startsWith('recent:'))).toHaveLength(PRESENCE_FOLDERS);
    expect(r.index.callsFor(o, 'presence').map((c) => c.body.items)).toEqual([[]]);
  });

  it('a pick with an item that has no verdict yet isn\'t sent: the check stays due and the next work answers it', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1', 'm2'] }, { presenceDue: true });
    // The walk reads both; only the presence check's read meets an item with no verdict.
    box.onRead = (op) => {
      if (op === 'recent:inbox') box.tryAgain.add('m2');
    };
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    const first = await processWork(await dueWork(r), r.deps, newTagState());
    expect(first).toEqual({ outcome: 'done', written: 2, checked: 0 });
    expect(r.index.callsFor(o, 'presence')).toEqual([]);
    expect(r.index.partitions.get(o)!.presenceDue).toBe(true);
    expect(r.succeeded).toEqual([o]);

    box.onRead = undefined;
    box.tryAgain.clear();
    r.clock.now += 700_000;
    const next = await processWork(await dueWork(r), r.deps, newTagState());
    expect(next).toMatchObject({ outcome: 'done', presence: { asked: 2, stored: 2 } });
  });

  it('a listing that fails isn\'t answered with a short pick', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'] }, { presenceDue: true });
    box.recentFails = true;
    jest.spyOn(console, 'warn').mockImplementation(() => undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'done', written: 1, checked: 0 });
    expect(r.index.callsFor(o, 'presence')).toEqual([]);
  });

  it('a refusal ends the work as any other does, target_stopped ending the grant here, and the sync before it still counts', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { inbox: ['m1'] }, { presenceDue: true });
    r.index.intercept = (call) => (call === 'presence' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'target_stopped', kind: 'refused' } } : undefined);
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'dropped', why: 'presence:target_stopped' });
    expect(r.stopsRecorded).toEqual([{ owner: o, record: 6 }]);
    expect(r.succeeded).toEqual([o]);
  });

  it('a busy index answering it makes the loop back off', async () => {
    const r = rig();
    const o = owner(1);
    add(r, o, { inbox: ['m1'] }, { presenceDue: true });
    r.index.intercept = (call) => (call === 'presence' ? { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code: 'throttled', kind: 'try_again', retryAfterSeconds: 90 } } : undefined);
    expect(await processWork(await dueWork(r), r.deps, newTagState())).toEqual({ outcome: 'dropped', why: 'presence:throttled', backOffMs: 90_000 });
  });

  it('a hold that runs out part way through the pick sends nothing and reads nothing more', async () => {
    const r = rig();
    const o = owner(1);
    const box = add(r, o, { inbox: ['m1'], archive: ['m2'] }, { presenceDue: true });
    box.onRead = (op) => {
      if (op === 'recent:inbox') r.clock.now += 600_000;
    };
    const result = await processWork(await dueWork(r), r.deps, newTagState());
    expect(result).toEqual({ outcome: 'halted', why: 'hold' });
    expect(box.reads.at(-1)).toBe('recent:inbox');
    expect(r.index.callsFor(o, 'presence')).toEqual([]);
    // The sync before it counted once.
    expect(r.succeeded).toEqual([o]);
  });
});
