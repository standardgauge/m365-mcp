// A fake m365-mcp: the calling side of the contract, over an in-memory tenant.
//
// It answers nothing. Its sync step asks the index what is due, naming every
// partition whose grant has ended, checks that it holds a live grant with the
// same opt-in number, sends the whole list of folders or drives it walks for
// the partition, in parts, answers the checks it was handed, then follows each
// folder or drive's change feed as the grant's owner and writes what it read,
// page by page, with the new cursor, and answers a presence check when one is
// due. It reads the tag list once the work is handed out, and sends it as a
// list update on the first write when it changed since the version the index
// last accepted. For a pinned walk it keeps the pinned version's list, and
// tells the index when it can't, and it follows the cursors listed as for
// any work. It follows the schema and the rules beside
// it, and nothing more. Its harness methods are its switches: expired
// cursors, newly blocked items, passing read failures, items without text, a
// change feed that wrongly reports nothing, list edits, a restart and new
// empty folders or drives.
//
// When another system asks it to check items, a mailbox or a site now, its
// sync copy marks them with check_now for each grant it holds, and keeps a
// call refused as try again for the start of its next step.
//
// Its console shows the opt-in screen: it reads the newest record number from
// status when the screen is shown, sends it when the person agrees, and sends
// nothing more for a screen the index refused for good.
//
// It holds synthetic text and never writes any of it anywhere but a request.

import { createHmac, randomUUID } from 'node:crypto';

import {
  answerProblems,
  INDEX_OPERATIONS,
  isRefusal,
  LIMITS,
  type CheckNowRequest,
  type CheckResultsRequest,
  type DueResult,
  type IndexOp,
  type IndexRequest,
  type ItemRef,
  type OptInRequest,
  type OptInResult,
  type PartitionRef,
  type Source,
  sourceFits,
  type StatusResult,
  type TagVersion,
  type Viewer,
  type WithoutTextReason,
  type WriteRequest,
  type WriteResult,
} from '../schema';
import type { Caller, CheckAsk, Fixture, FixtureItem, FixtureTag, ItemAt, McpHarness, McpSide, OptInScreen } from '../conformance/sides';
import { CONTRACT_VERSION } from '../version';
import { ManualClock } from './clock';

interface Item {
  readonly itemId: string;
  readonly grantKey: string;
  readonly sourceKey: string;
  readonly itemDate: string;
  readonly names: FixtureItem['names'];
  readonly columns: readonly string[] | undefined;
  labels: Set<string>;
  chunks: string[];
  version: number;
  deleted: boolean;
  transient: boolean;
  /** Set when the item can be read about and gives no text. */
  textless: WithoutTextReason | null;
  /** When it last changed. */
  changedMs: number;
}

interface Event {
  readonly key: string;
  /** Made while the feed was silenced: never reported. */
  readonly hidden: boolean;
}

/** A change on a feed, before it is read: the item's key, and whether it is still there. */
interface Change {
  readonly key: string;
  readonly itemId: string;
}

interface Cursor {
  readonly grantKey: string;
  readonly sourceKey: string;
  /** How far into the source's event log this handle has reported. */
  readonly position: number;
  /** Changes of a walk or a page still to hand out before following the log. */
  readonly pending: readonly Change[];
  readonly predecessor: string | null;
  successorUsedAtMs: number | null;
  expired: boolean;
}

interface Grant {
  readonly ref: PartitionRef;
  optInRecord: number;
  ended: boolean;
}

type WriteItem = WriteRequest['items'][number];
type TagEntries = NonNullable<WriteRequest['tags']>['entries'];

/** The key for the digests. A real m365-mcp holds a secret of its own; this one is synthetic. */
const DIGEST_KEY = 'conformance-only-digest-key';

function digestOf(value: unknown): string {
  return createHmac('sha256', DIGEST_KEY).update(JSON.stringify(value)).digest('base64url');
}

/** The whole list, read in full: its digest and what a list update says of each entry. */
function describe(tags: readonly FixtureTag[]): NonNullable<WriteRequest['listUpdate']> & { replaces: null } {
  const sorted = [...tags].sort((a, b) => a.number - b.number);
  return {
    digest: digestOf(sorted.map((t) => [t.number, t.name, t.otherNames, t.type, t.description, t.visibleTo])),
    replaces: null,
    entries: sorted.map((t) => ({ number: t.number, type: t.type, namesDigest: digestOf([t.name, t.otherNames]) })),
  };
}

export interface FakeMcpOptions {
  /** Changes per write. Small by default so paging is exercised. */
  readonly pageSize?: number;
  readonly clock?: ManualClock;
}

function grantKey(ref: PartitionRef): string {
  return ref.kind === 'mailbox' ? `mailbox:${ref.owner}` : `site:${ref.site}`;
}

function sourceKey(grant: string, source: Source): string {
  return source.kind === 'mail_folder' ? `${grant}|folder:${source.folderId}` : `${grant}|drive:${source.driveId}`;
}

/** Items are kept by grant, source and id: an id alone names nothing. */
function itemKey(source: string, itemId: string): string {
  return `${source}|item:${itemId}`;
}

export class FakeMcp {
  readonly clock: ManualClock;
  private readonly pageSize: number;
  private readonly items = new Map<string, Item>();
  private readonly logs = new Map<string, Event[]>();
  /** The folders or drives of each mailbox or site, in fixture order. */
  private readonly sources = new Map<string, Source[]>();
  private readonly grants = new Map<string, Grant>();
  private readonly cursors = new Map<string, Cursor>();
  /** The tag list, or null when the firm keeps none. */
  private tags: Map<number, FixtureTag> | null;
  private readonly readers = new Map<string, string>();
  private readonly blocked = new Set<string>();
  private revision = 1;
  /** The highest revision the index has acknowledged. */
  private sentRevision = 0;
  /** The last tag list version the index accepted from this side. */
  private accepted: TagVersion | null = null;
  /** In memory only: the list sent for each version the index accepted, kept for a pinned walk. */
  private kept = new Map<number, { readonly digest: string; readonly tags: readonly FixtureTag[] }>();
  private silent = false;
  /** check_now calls refused as try again, sent again at the start of the next step. */
  private waitingChecks: CheckNowRequest[] = [];

  constructor(fixture: Fixture, options: FakeMcpOptions = {}) {
    this.clock = options.clock ?? new ManualClock();
    this.pageSize = Math.min(options.pageSize ?? 2, LIMITS.batchItems);
    for (const mailbox of fixture.mailboxes) {
      const g = grantKey({ kind: 'mailbox', owner: mailbox.owner });
      this.readers.set(g, mailbox.owner);
      for (const folder of mailbox.folders) this.load(g, { kind: 'mail_folder', folderId: folder.folderId }, folder.items);
    }
    for (const site of fixture.sites) {
      const g = grantKey({ kind: 'site', site: site.site });
      this.readers.set(g, site.reader);
      for (const drive of site.drives) this.load(g, { kind: 'drive', driveId: drive.driveId }, drive.items);
    }
    this.tags = fixture.tags === null ? null : new Map(fixture.tags.map((t) => [t.number, t]));
  }

  private load(grant: string, source: Source, items: readonly FixtureItem[]): void {
    const s = sourceKey(grant, source);
    const sources = this.sources.get(grant) ?? [];
    sources.push(source);
    this.sources.set(grant, sources);
    this.logs.set(s, []);
    for (const it of items) {
      this.items.set(itemKey(s, it.itemId), {
        itemId: it.itemId,
        grantKey: grant,
        sourceKey: s,
        itemDate: it.itemDate,
        names: it.names,
        columns: source.kind === 'drive' ? it.columns : undefined,
        labels: new Set(it.labels),
        chunks: [...it.chunks],
        version: 1,
        deleted: false,
        transient: false,
        textless: null,
        changedMs: Date.parse(it.itemDate),
      });
    }
  }

  /** The side, as the conformance suite and the index's own tests use it. */
  side(): McpSide {
    return {
      syncStep: (index) => this.syncStep(index),
      showOptIn: (index, viewer, target, kind) => this.showOptIn(index, viewer, target, kind),
      checkNow: (index, ask) => this.checkNow(index, ask),
      harness: this.harness(),
    };
  }

  /**
   * The console's opt-in screen. The newest record number is read from
   * status when the screen is shown, never when the person agrees, so it is
   * never newer than what they saw. Agreeing sends it under one request id
   * for the screen, so sending again after a passing refusal is the same
   * request. A refusal for good closes the screen: the person is shown it
   * again, which reads the number again, before anything more is sent.
   */
  async showOptIn(index: Caller<IndexOp>, viewer: Viewer, target: PartitionRef, kind: OptInRequest['kind']): Promise<OptInScreen> {
    const answer = await index('status', { contract: CONTRACT_VERSION, viewer });
    if (answerProblems(INDEX_OPERATIONS.status, answer).length > 0 || isRefusal(answer)) throw new Error('the opt-in screen needs status');
    const seenRecord = (answer as StatusResult).newestRecord;
    const requestId = randomUUID();
    const requestedBy = viewer.kind === 'person' ? { kind: 'person' as const, id: viewer.person } : { kind: 'administrator' as const, id: viewer.id };
    let closed = false;
    return {
      agree: async () => {
        if (closed) return;
        const reply = await index('opt_in', { contract: CONTRACT_VERSION, requestId, kind, target, seenRecord, requestedBy });
        if (answerProblems(INDEX_OPERATIONS.opt_in, reply).length > 0) return;
        if (isRefusal(reply)) {
          if (reply.refusal.kind === 'refused') closed = true;
          return;
        }
        closed = true;
        this.grants.set(grantKey(target), { ref: target, optInRecord: (reply as OptInResult).record, ended: false });
      },
    };
  }

  /**
   * Marks what another system asked about due for checking now, one
   * check_now per grant held, in calls of at most LIMITS.checkNowItems.
   */
  async checkNow(index: Caller<IndexOp>, ask: CheckAsk): Promise<void> {
    const requests: CheckNowRequest[] = [];
    const live = (ref: PartitionRef): boolean => {
      const grant = this.grants.get(grantKey(ref));
      return grant !== undefined && !grant.ended;
    };
    if (ask.kind === 'partition') {
      if (live(ask.partition)) requests.push({ contract: CONTRACT_VERSION, partition: ask.partition, items: null });
    } else {
      const byGrant = new Map<string, { ref: PartitionRef; items: ItemRef[] }>();
      for (const at of ask.items) {
        if (!live(at.grant) || !sourceFits(at.grant, at.source)) continue;
        const g = grantKey(at.grant);
        const entry = byGrant.get(g) ?? { ref: at.grant, items: [] };
        if (!entry.items.some((i) => i.itemId === at.itemId && JSON.stringify(i.source) === JSON.stringify(at.source))) entry.items.push({ source: at.source, itemId: at.itemId });
        byGrant.set(g, entry);
      }
      for (const { ref, items } of byGrant.values()) {
        for (let at = 0; at < items.length; at += LIMITS.checkNowItems) {
          requests.push({ contract: CONTRACT_VERSION, partition: ref, items: items.slice(at, at + LIMITS.checkNowItems) });
        }
      }
    }
    for (const request of requests) await this.sendCheck(index, request);
  }

  /** Sends one check_now, and keeps it for the next step when it is refused as try again. */
  private async sendCheck(index: Caller<IndexOp>, request: CheckNowRequest): Promise<void> {
    const reply = await index('check_now', request);
    if (answerProblems(INDEX_OPERATIONS.check_now, reply).length > 0) return;
    if (isRefusal(reply) && reply.refusal.kind === 'try_again') this.waitingChecks.push(request);
  }

  /** Every partition whose grant has ended, for due. */
  private endedGrants(): PartitionRef[] {
    return [...this.grants.values()].filter((g) => g.ended).map((g) => g.ref);
  }

  /**
   * One step of the sync loop. Any refusal ends the step, except a stale tag
   * list, after which the list is read again and the page sent again;
   * `target_stopped` also ends the grant.
   */
  async syncStep(index: Caller<IndexOp>): Promise<void> {
    if (this.revision > this.sentRevision) {
      const ack = await index('policy_revision', { contract: CONTRACT_VERSION, revision: this.revision });
      if (answerProblems(INDEX_OPERATIONS.policy_revision, ack).length === 0 && !isRefusal(ack)) this.sentRevision = this.revision;
    }
    // Checks still waiting go before the question, so its answer can hand them out.
    const waiting = this.waitingChecks;
    this.waitingChecks = [];
    for (const request of waiting) await this.sendCheck(index, request);
    const answer = await index('due', { contract: CONTRACT_VERSION, policyRevision: this.revision, endedGrants: this.endedGrants() });
    if (answerProblems(INDEX_OPERATIONS.due, answer).length > 0 || isRefusal(answer)) return;
    const work = (answer as DueResult).work;
    if (work === null) return;

    // Nothing is read or sent without a live grant carrying the same opt-in.
    const g = grantKey(work.partition);
    const grant = this.grants.get(g);
    if (grant === undefined || grant.ended || grant.optInRecord !== work.optInRecord) return;
    const base = { contract: CONTRACT_VERSION, partition: work.partition, epoch: work.epoch, optInRecord: grant.optInRecord, lease: work.lease, policyRevision: this.revision };
    const settled = (reply: unknown): boolean => {
      if (!isRefusal(reply)) return true;
      if (reply.refusal.code === 'target_stopped') grant.ended = true;
      return false;
    };

    // The list is read after the work was handed out, never before. A pinned
    // walk tags with the list kept for its version, or can't go on.
    let list = this.readList();
    let pinnedList: readonly FixtureTag[] | null = null;
    if (work.pinned !== null) {
      pinnedList = this.pinnedList(work.pinned, list);
      if (pinnedList === null) {
        await index('pinned_list_lost', { ...base, pinned: work.pinned });
        return;
      }
    }

    // Every handing out starts with the whole list of sources, before any write.
    if (!(await this.sendSources(index, base, this.sources.get(g) ?? [], settled))) return;

    // The list to check goes back in batches, every one under this work's lease.
    for (let at = 0; at < work.check.length; at += LIMITS.batchItems) {
      const items: CheckResultsRequest['items'] = work.check.slice(at, at + LIMITS.batchItems).map(({ source, itemId }) => ({ source, itemId, outcome: this.checkOutcome(work.partition, source, itemId) }));
      if (!settled(await index('check_results', { ...base, confirmedAt: this.clock.now(), items }))) return;
    }

    /** Sends one page with the tag list, and the list update while one is owed. After a stale refusal it reads the list again and sends the page again. */
    const send = async (page: Omit<WriteRequest, 'tags' | 'listUpdate'>): Promise<boolean> => {
      for (let attempt = 0; attempt < 3; attempt += 1) {
        const sent = list;
        const owed = sent !== null && sent.digest !== this.accepted?.digest;
        const request: WriteRequest = { ...page, tags: this.tagsFor(g, work.pinned, pinnedList ?? sent?.tags ?? null, owed) };
        if (owed) request.listUpdate = { digest: sent.digest, replaces: this.accepted, entries: sent.entries };
        const reply = await index('write', request);
        if (isRefusal(reply) && reply.refusal.code === 'tag_list_stale') {
          this.accepted = reply.refusal.newest ?? null;
          // The list may have changed since it was read; a stale refusal is answered with the list as it is now.
          list = this.readList();
          continue;
        }
        if (!settled(reply)) return false;
        const version = (reply as WriteResult).tagList;
        if (owed && version !== undefined && sent !== null) {
          this.accepted = version;
          this.kept.set(version.number, { digest: sent.digest, tags: sent.tags });
        }
        return true;
      }
      return false;
    };

    for (const source of this.sources.get(g) ?? []) {
      const s = sourceKey(g, source);
      // Pinned work too: the index lists a cursor only where the pinned walk carries on from it.
      let from: string | null = work.cursors.find((c) => sourceKey(g, c.source) === s)?.cursor ?? null;
      if (from !== null) {
        const verdict = this.cursorVerdict(from, g, s);
        // A handle this side didn't issue for this grant and this source is never followed.
        if (verdict === 'refused') continue;
        // A dead cursor means a walk from the start.
        if (verdict === 'expired') from = null;
      }
      for (let page = 0; page < 10_000; page += 1) {
        const read = this.readPage(g, s, from);
        // A passing failure stops this source for the step; the cursor doesn't move past it.
        if (read === 'try_again') break;
        if (!(await send({ ...base, source, fromCursor: from, cursor: read.cursor, more: read.more, items: read.items }))) return;
        if (!read.more) break;
        from = read.cursor;
      }
    }

    if (work.presenceCheck) {
      if (!settled(await index('presence', { ...base, items: this.presencePick(g) }))) return;
    }
  }

  /**
   * Sends every folder or drive it walks for the partition, after policy, in
   * parts of at most the limit, numbered from 0, the last marked so. Nothing to
   * walk is one empty last part. It reads the whole list before part 0 and
   * stops one past LIMITS.sourcesPerList: a partition over the limit sends
   * only the over-limit marker, and walks nothing. A part refused as
   * `unavailable` is sent again at once, once; any other refusal ends the
   * work.
   */
  private async sendSources(index: Caller<IndexOp>, base: Omit<IndexRequest<'sources'>, 'part' | 'last' | 'overLimit' | 'sources'>, all: readonly Source[], settled: (reply: unknown) => boolean): Promise<boolean> {
    const sources = all.slice(0, LIMITS.sourcesPerList + 1);
    if (sources.length > LIMITS.sourcesPerList) {
      settled(await index('sources', { ...base, part: 0, last: true, overLimit: true, sources: [] }));
      return false;
    }
    const parts = Math.max(1, Math.ceil(sources.length / LIMITS.sourcesPerPart));
    for (let part = 0; part < parts; part += 1) {
      const request: IndexRequest<'sources'> = { ...base, part, last: part === parts - 1, overLimit: false, sources: sources.slice(part * LIMITS.sourcesPerPart, (part + 1) * LIMITS.sourcesPerPart) };
      let reply = await index('sources', request);
      if (isRefusal(reply) && reply.refusal.code === 'unavailable') reply = await index('sources', request);
      if (!settled(reply)) return false;
    }
    return true;
  }

  /** The whole list, read now with this side's own identity, or null when the firm keeps none. */
  private readList(): { digest: string; entries: NonNullable<WriteRequest['listUpdate']>['entries']; tags: readonly FixtureTag[] } | null {
    if (this.tags === null) return null;
    const tags = [...this.tags.values()];
    const described = describe(tags);
    return { digest: described.digest, entries: described.entries, tags };
  }

  /** The list for a pinned version: the one kept for it, or the list read now when it is still that version. */
  private pinnedList(pinned: TagVersion, list: ReturnType<FakeMcp['readList']>): readonly FixtureTag[] | null {
    const kept = this.kept.get(pinned.number);
    if (kept !== undefined && kept.digest === pinned.digest) return kept.tags;
    if (list !== null && list.digest === pinned.digest) {
      this.kept.set(pinned.number, { digest: list.digest, tags: list.tags });
      return list.tags;
    }
    return null;
  }

  /** The tag list for a write: its version, and only the entries the grant's holder can open. */
  private tagsFor(g: string, pinned: TagVersion | null, tags: readonly FixtureTag[] | null, owed: boolean): WriteRequest['tags'] {
    if (tags === null) return null;
    const reader = this.readers.get(g);
    const entries: TagEntries = [];
    for (const tag of tags) {
      if (tag.visibleTo !== 'everyone' && (reader === undefined || !tag.visibleTo.includes(reader))) continue;
      entries.push({ number: tag.number, name: tag.name, otherNames: [...tag.otherNames], type: tag.type, description: tag.description });
    }
    const version = pinned ?? (owed ? null : this.accepted);
    return { version, entries };
  }

  /** Up to the limit of items that changed within the window and that policy allows, newest first, leaving out any without text. */
  private presencePick(g: string): ItemRef[] {
    const now = this.clock.nowMs();
    const newest = now - LIMITS.presenceChangedAfterHours * 3_600_000;
    const oldest = now - LIMITS.presenceChangedWithinDays * 86_400_000;
    const picks: { item: Item; source: Source }[] = [];
    for (const source of this.sources.get(g) ?? []) {
      const s = sourceKey(g, source);
      for (const item of this.items.values()) {
        if (item.sourceKey !== s || !this.visible(item) || item.textless !== null || item.transient) continue;
        if (item.changedMs > newest || item.changedMs < oldest) continue;
        picks.push({ item, source });
      }
    }
    return picks
      .sort((a, b) => b.item.changedMs - a.item.changedMs)
      .slice(0, LIMITS.presenceItems)
      .map(({ item, source }) => ({ source, itemId: item.itemId }));
  }

  private visible(item: Item | undefined): item is Item {
    if (item === undefined || item.deleted) return false;
    for (const label of item.labels) if (this.blocked.has(label)) return false;
    return true;
  }

  private checkOutcome(partition: PartitionRef, source: Source, itemId: string): 'allowed' | 'removed' | 'try_again' {
    if (!sourceFits(partition, source)) return 'removed';
    // Looked up under the source the index named. The same id in another source is another item.
    const item = this.items.get(itemKey(sourceKey(grantKey(partition), source), itemId));
    if (!this.visible(item)) return 'removed';
    return item.transient ? 'try_again' : 'allowed';
  }

  private cursorVerdict(handle: string, grant: string, source: string): 'ok' | 'expired' | 'refused' {
    const cursor = this.cursors.get(handle);
    if (cursor === undefined || cursor.grantKey !== grant || cursor.sourceKey !== source) return 'refused';
    const graceMs = LIMITS.cursorGraceDays * 86_400_000;
    if (cursor.expired || (cursor.successorUsedAtMs !== null && this.clock.nowMs() - cursor.successorUsedAtMs > graceMs)) return 'expired';
    return 'ok';
  }

  /** Reads one page of a source's feed, as clean chunks, and issues the handle that follows it. */
  private readPage(g: string, s: string, from: string | null): { items: WriteItem[]; cursor: string; more: boolean } | 'try_again' {
    const log = this.logs.get(s) ?? [];
    let pending: Change[];
    let position: number;
    if (from === null) {
      // A walk from the start: every item policy allows, now.
      pending = [];
      for (const [key, item] of this.items) if (item.sourceKey === s && this.visible(item)) pending.push({ key, itemId: item.itemId });
      position = log.length;
    } else {
      const cursor = this.cursors.get(from);
      if (cursor === undefined) return 'try_again';
      if (cursor.predecessor !== null) {
        const before = this.cursors.get(cursor.predecessor);
        if (before !== undefined && before.successorUsedAtMs === null) before.successorUsedAtMs = this.clock.nowMs();
      }
      if (cursor.pending.length > 0) {
        pending = [...cursor.pending];
        position = cursor.position;
      } else {
        // Everything touched since this handle, as it stands now.
        const touched = new Set<string>();
        for (const event of log.slice(cursor.position)) if (!event.hidden) touched.add(event.key);
        pending = [];
        for (const key of touched) {
          const item = this.items.get(key);
          if (item !== undefined) pending.push({ key, itemId: item.itemId });
        }
        position = log.length;
      }
    }

    const page = pending.slice(0, this.pageSize);
    const items: WriteItem[] = [];
    for (const change of page) {
      const item = this.items.get(change.key);
      // A changed item that policy now refuses is sent as removed, the same as a deletion.
      if (!this.visible(item)) {
        items.push({ change: 'removed', itemId: change.itemId });
        continue;
      }
      if (item.transient) return 'try_again';
      if (item.textless !== null) {
        items.push({ change: 'without_text', itemId: item.itemId, contentVersion: `v${item.version}`, itemDate: item.itemDate, reason: item.textless });
        continue;
      }
      const changed: WriteItem = {
        change: 'changed',
        itemId: item.itemId,
        contentVersion: `v${item.version}`,
        itemDate: item.itemDate,
        names: { ...item.names },
        chunks: item.chunks.map((text, number) => ({ number, text })),
      };
      if (item.columns !== undefined) changed.columns = [...item.columns];
      items.push(changed);
    }
    const rest = pending.slice(this.pageSize);
    const handle = globalThis.crypto.randomUUID().replace(/-/g, '');
    this.cursors.set(handle, { grantKey: g, sourceKey: s, position, pending: rest, predecessor: from, successorUsedAtMs: null, expired: false });
    return { items, cursor: handle, more: rest.length > 0 };
  }

  private find(at: ItemAt): Item {
    const item = this.items.get(itemKey(sourceKey(grantKey(at.grant), at.source), at.itemId));
    if (item === undefined) throw new Error('no such item in the fixture');
    return item;
  }

  private touch(at: ItemAt, change: (item: Item) => void): void {
    const item = this.find(at);
    change(item);
    item.changedMs = this.clock.nowMs();
    this.logs.get(item.sourceKey)?.push({ key: itemKey(item.sourceKey, item.itemId), hidden: this.silent });
  }

  harness(): McpHarness {
    return {
      grant: (ref, optInRecord) => {
        this.grants.set(grantKey(ref), { ref, optInRecord, ended: false });
        return Promise.resolve();
      },
      endGrant: (ref) => {
        const g = this.grants.get(grantKey(ref));
        if (g !== undefined) g.ended = true;
        return Promise.resolve();
      },
      hasLiveGrant: (ref) => {
        const g = this.grants.get(grantKey(ref));
        return Promise.resolve(g !== undefined && !g.ended);
      },
      editItem: (at, chunks) => {
        this.touch(at, (item) => {
          item.chunks = [...chunks];
          item.version += 1;
        });
        return Promise.resolve();
      },
      deleteItem: (at) => {
        this.touch(at, (item) => {
          item.deleted = true;
        });
        return Promise.resolve();
      },
      labelItem: (at, label) => {
        this.touch(at, (item) => {
          item.labels.add(label);
        });
        return Promise.resolve();
      },
      blockLabel: (label) => {
        // A rule change: no item changed, so nothing goes on any feed.
        this.blocked.add(label);
        this.revision += 1;
        return Promise.resolve();
      },
      failItemTransiently: (at) => {
        this.find(at).transient = true;
        return Promise.resolve();
      },
      silenceFeed: (on) => {
        this.silent = on;
        return Promise.resolve();
      },
      expireCursors: () => {
        for (const cursor of this.cursors.values()) cursor.expired = true;
        return Promise.resolve();
      },
      renameTag: (number, name) => {
        const tag = this.tags?.get(number);
        if (tag === undefined) throw new Error('no such tag in the fixture');
        this.tags?.set(number, { ...tag, name });
        return Promise.resolve();
      },
      putTag: (tag) => {
        this.tags ??= new Map();
        this.tags.set(tag.number, tag);
        return Promise.resolve();
      },
      deleteTag: (number) => {
        this.tags?.delete(number);
        return Promise.resolve();
      },
      withoutText: (at, reason) => {
        this.touch(at, (item) => {
          item.textless = reason;
          item.version += 1;
        });
        return Promise.resolve();
      },
      addSources: (ref, count) => {
        const g = grantKey(ref);
        const existing = this.sources.get(g)?.length ?? 0;
        for (let i = 0; i < count; i += 1) {
          const n = existing + i;
          this.load(g, ref.kind === 'site' ? { kind: 'drive', driveId: `drive-added-${n}` } : { kind: 'mail_folder', folderId: `folder-added-${n}` }, []);
        }
        return Promise.resolve();
      },
      restart: () => {
        this.kept = new Map();
        return Promise.resolve();
      },
      advanceClock: (seconds) => {
        this.clock.advance(seconds);
        return Promise.resolve();
      },
    };
  }
}

/** For the conformance suite: a fresh fake for each test. */
export function makeFakeMcp(fixture: Fixture): Promise<McpSide> {
  return Promise.resolve(new FakeMcp(fixture).side());
}
