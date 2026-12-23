/**
 * One handing out of one partition, from `due` to the last write
 * (docs/index-sync.md, "One work").
 *
 * The index decides what is due and this server decides what may be read. In
 * order:
 *
 *  1. A mailbox is read through the person's grant, a chosen site through
 *     the sync copy's own site identity, inside a sync cycle whose tripwire
 *     and alert checks passed (siteIndex/siteUse.ts, through sites.ts).
 *  2. The grant, or the chosen site, is opened with the opt-in number the
 *     index named. A grant checks this server's own stop record and the
 *     number before the refresh token is redeemed, and again before every
 *     operation, so a target stopped on this server, or one whose numbers
 *     disagree, is never read (indexGrants/grantUse.ts). A chosen site is
 *     read only while it is chosen, within its lifetime, on the allow-list
 *     and granted, under the number the console recorded when it was added,
 *     checked again before every operation. Without a live grant or chosen
 *     site carrying the same number, nothing is sent. A stop the index makes
 *     on its own is heard only as `target_stopped` on the next call, so it
 *     can cost the read already in flight, never one after the refusal
 *     (docs/index-sync.md, "What a stop guarantees").
 *  3. The whole list of folders, or of the site's drives, after policy, goes
 *     to the index before anything else, within its time limit.
 *  4. The check pass: every item the index asked about is checked as the
 *     grant's owner, or as the site identity, in groups of at most 20 in the
 *     order the index gave them, and each group's answers go back in one call.
 *  5. Each folder or drive is followed from its cursor, or walked from the start when
 *     the index gave none or its cursor is dead (counted against the full-resync
 *     cap). A cursor the change feed didn't issue for that grant and that folder
 *     or drive is never followed and never leads to a walk: the source is left
 *     for the step, and nothing is written for it. Each
 *     page goes to the index as clean chunks, with the tag list. Pinned work
 *     is no different: the index lists the cursors stored during the walk
 *     pinned to the same version, so a pinned walk longer than one hold
 *     carries on from them in the next work, and only a folder with none is
 *     walked from the start. Its writes carry the pinned version's list, kept
 *     from when the index accepted it; a pinned version whose list is gone
 *     and can't be read back is reported with `pinned_list_lost`, and nothing
 *     is written.
 *  6. When the index marked the work due its weekly presence check, up to 20
 *     items that changed between an hour and 30 days ago, that policy allows
 *     and that have text go to the index as `presence`, which answers which
 *     of them it stores. A pick the loop couldn't make whole isn't sent: the
 *     check stays due and the next work makes it. A site has no listing of
 *     recent files yet, so a site's check stays due.
 *
 * Before every step that reads or sends, the loop checks that it is still
 * running, the firm-wide switch, the loop setting and the hold: it stops
 * when any says so. The hold
 * is the index's, so the loop stops a minute before it ends, and two copies
 * never work one partition at once. A refusal that means the work is over
 * (`epoch_changed`, `lease_lost`, `target_stopped`) ends it at once.
 */

import { ChangeFeedRefused } from '../changeFeed/config.js';
import type { ChangePage } from '../changeFeed/changeFeed.js';
import type { ChangeWindow } from '../changeFeed/recentMail.js';
import type { MailSourceList } from '../changeFeed/mailSources.js';
import { GrantRefused } from '../indexGrants/config.js';
import type { CheckOutcome, ReadOutcome } from '../indexBatch.js';
import { SiteRefused } from '../siteIndex/config.js';
import type { SwitchState, WalkScope, WalkVerdict } from './control.js';
import { entriesFor, keepVersion, pinnedEntries, type SyncTagRead, type TagState } from './tags.js';
import type { CheckAskQueue } from './checkNow.js';
import {
  isTryLater,
  retryAfterMs,
  sourceKey,
  workFields,
  WRITER_LIMITS,
  type ItemRef,
  type ListUpdateOnWrite,
  type Outcome,
  type PartitionRef,
  type SourceRef,
  type TagListOnWrite,
  type TagVersion,
  type Work,
  type WorkFields,
  type WriteItem,
  type WriterClient,
} from './writer.js';

/** The loop stops working a partition this long before its hold ends. */
export const HOLD_MARGIN_MS = 60_000;
/** The source list is sent this long ahead of its own deadline at the latest. */
export const SOURCES_MARGIN_MS = 5_000;
/** Times a part of the source list is sent again when the index can't commit it: once, as the contract says. */
const SOURCE_PART_RETRIES = 1;
/**
 * Most folders the presence check looks in for its pick, in the order of the
 * source list, which is breadth first, so the top-level folders where most
 * mail sits come first. Each costs one listing, and a batch read when it has
 * mail in the window, so a mailbox of many folders can't stretch the check.
 */
export const PRESENCE_FOLDERS = 25;

/** The part of a grant the loop uses. The real one is indexGrants/grantUse.ts's GrantSession. */
export interface MailboxSession {
  readonly grantId: string;
  readonly ownerId: string;
  readonly optInNumber: number;
  listFolders(limit: number, beforePage?: () => Promise<void>): Promise<MailSourceList>;
  readChanges(folder: { folderId: string }, cursor?: string, pageSize?: number): Promise<ChangePage>;
  batchRead(folder: { folderId: string }, itemIds: readonly string[]): Promise<ReadOutcome[]>;
  batchCheck(folder: { folderId: string }, itemIds: readonly string[]): Promise<CheckOutcome[]>;
  recentItems(folder: { folderId: string }, window: ChangeWindow, top: number): Promise<string[]>;
}

/** The part of a chosen site the loop uses. The real one is siteIndex/siteUse.ts's SiteSession, opened through sites.ts. */
export interface SiteWorkSession {
  readonly siteId: string;
  /** The opt-in number the console recorded when the site was added. */
  readonly optInNumber: number;
  /** The site's own drives, as Graph listed them to the site identity in full. */
  readonly driveIds: readonly string[];
  readChanges(drive: { driveId: string }, cursor?: string, pageSize?: number): Promise<ChangePage>;
  batchRead(drive: { driveId: string }, itemIds: readonly string[]): Promise<ReadOutcome[]>;
  batchCheck(drive: { driveId: string }, itemIds: readonly string[]): Promise<CheckOutcome[]>;
}

export interface SyncDeps {
  writer: WriterClient;
  /** Opens the person's grant for the opt-in number the index named. Throws GrantRefused. */
  openGrant(ownerId: string, optInNumber: number): Promise<MailboxSession>;
  /**
   * Opens a chosen site for the opt-in number the index named, in a sync cycle
   * that lasts at least until `until` (sites.ts). Throws SiteRefused. Absent,
   * a site's work is not read.
   */
  openSite?(siteId: string, optInNumber: number, until: number): Promise<SiteWorkSession>;
  /** Chosen sites whose lifetime has run out, which the index is told have ended. Absent, none. */
  endedSites?(): Promise<string[]>;
  noteSucceeded(ownerId: string, grantId: string): Promise<void>;
  /** The index said the target is stopped at or before this record number. */
  recordIndexStop(ownerId: string, recordNumber: number): Promise<void>;
  policyRevision(): Promise<number>;
  endedOwners(): Promise<string[]>;
  readSwitch(): Promise<SwitchState>;
  claimFullWalk(scope: WalkScope): Promise<WalkVerdict>;
  readTags(): Promise<SyncTagRead>;
  /** The loop setting, read on every step. */
  enabled(): boolean;
  now(): number;
  /** Waits `ms`. Resolves false when the loop stopped before the wait was over. */
  sleep(ms: number): Promise<boolean>;
  /** True once the loop is stopping, read on every step, so a stop ends the work at its next step. */
  stopped(): boolean;
  /**
   * Asks from other systems to check items now, which the loop sends as
   * check_now before it asks what is due (checkNow.ts). Absent, there are none.
   */
  checkAsks?: CheckAskQueue;
}

export type WorkResult =
  /** `presence` when the work answered the index's weekly presence check: how many it asked about, and how many the index stores. */
  | { outcome: 'done'; written: number; checked: number; presence?: { asked: number; stored: number } }
  /** The switch, the setting, the hold or the loop stopping ended it part way. Nothing more was read. */
  | { outcome: 'halted'; why: 'switch' | 'disabled' | 'hold' | 'stopping' }
  /** Nothing was read: no live grant or chosen site with the same number, or no site reader. */
  | { outcome: 'not_read'; why: string }
  /**
   * The index refused or couldn't take it; the work was dropped. With
   * `backOffMs` the index was busy, couldn't answer, or named a wait: the loop
   * backs off before it asks again, for at least that long.
   */
  | { outcome: 'dropped'; why: string; backOffMs?: number };

class Halt extends Error {
  constructor(readonly result: WorkResult) {
    super(result.outcome);
  }
}

function partitionKey(p: PartitionRef): string {
  return p.kind === 'mailbox' ? `mailbox:${p.owner}` : `site:${p.site}`;
}

/** Why a grant or a chosen site refused, as a work's `why`, or null for any other error. */
function refusedWhy(err: unknown): string | null {
  if (err instanceof GrantRefused) return `grant:${err.reason}`;
  if (err instanceof SiteRefused) return `site:${err.reason}`;
  return null;
}

/**
 * One partition's sources as the work reads them: a mailbox's folders through
 * the grant, or a site's drives through the site identity. Each source is
 * named by its id, folder or drive, and sourceRef says which.
 */
interface Reader {
  sourceRef(id: string): SourceRef;
  /** The id of a source of this partition's kind, or null for another kind. */
  idOf(source: SourceRef): string | null;
  listSources(limit: number, beforePage: () => Promise<void>): Promise<{ overLimit: true } | { overLimit: false; ids: string[] }>;
  readChanges(id: string, cursor: string | undefined, pageSize: number): Promise<ChangePage>;
  batchRead(id: string, itemIds: readonly string[]): Promise<ReadOutcome[]>;
  batchCheck(id: string, itemIds: readonly string[]): Promise<CheckOutcome[]>;
  /** Ids of items changed in the window, newest first. Null when the partition has no such listing. */
  recentItems: ((id: string, window: ChangeWindow, top: number) => Promise<string[]>) | null;
}

function mailboxReader(session: MailboxSession): Reader {
  return {
    sourceRef: (folderId) => ({ kind: 'mail_folder', folderId }),
    idOf: (source) => (source.kind === 'mail_folder' ? source.folderId : null),
    async listSources(limit, beforePage) {
      const list = await session.listFolders(limit, beforePage);
      return list.overLimit ? { overLimit: true } : { overLimit: false, ids: list.folderIds };
    },
    readChanges: (folderId, cursor, pageSize) => session.readChanges({ folderId }, cursor, pageSize),
    batchRead: (folderId, ids) => session.batchRead({ folderId }, ids),
    batchCheck: (folderId, ids) => session.batchCheck({ folderId }, ids),
    recentItems: (folderId, window, top) => session.recentItems({ folderId }, window, top),
  };
}

function siteReader(session: SiteWorkSession): Reader {
  return {
    sourceRef: (driveId) => ({ kind: 'drive', driveId }),
    idOf: (source) => (source.kind === 'drive' ? source.driveId : null),
    async listSources(limit, beforePage) {
      // The drives were listed in full when the site was opened; this is the one step before they are sent.
      await beforePage();
      const ids = [...session.driveIds];
      return ids.length > limit ? { overLimit: true } : { overLimit: false, ids };
    },
    readChanges: (driveId, cursor, pageSize) => session.readChanges({ driveId }, cursor, pageSize),
    batchRead: (driveId, ids) => session.batchRead({ driveId }, ids),
    batchCheck: (driveId, ids) => session.batchCheck({ driveId }, ids),
    recentItems: null,
  };
}

function chunked<T>(items: readonly T[], size: number): T[][] {
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += size) out.push(items.slice(i, i + size));
  return out;
}

/** Work one handing out. Never throws: every way it can end is a WorkResult. */
export async function processWork(work: Work, deps: SyncDeps, tagState: TagState): Promise<WorkResult> {
  try {
    return await new WorkRun(work, deps, tagState).run();
  } catch (err) {
    if (err instanceof Halt) return err.result;
    console.error('[indexSync] a work ended on an error:', err instanceof Error ? err.name : 'error');
    return { outcome: 'dropped', why: 'error', backOffMs: 0 };
  }
}

class WorkRun {
  private readonly receivedAt: number;
  private readonly deadline: number;
  private readonly sourcesDeadline: number;
  private fields!: WorkFields;
  /** The person's grant, for a mailbox's work only. */
  private session: MailboxSession | null = null;
  private reader!: Reader;
  private tags: TagListOnWrite | null = null;
  private listUpdate: ListUpdateOnWrite | null = null;
  private tagRead: SyncTagRead = { kind: 'off' };
  private written = 0;
  private checked = 0;
  private presenceAnswer: { asked: number; stored: number } | null = null;

  constructor(private readonly work: Work, private readonly deps: SyncDeps, private readonly tagState: TagState) {
    this.receivedAt = deps.now();
    const holdEnd = Math.min(this.receivedAt + WRITER_LIMITS.holdSeconds * 1000, Date.parse(work.heldUntil));
    this.deadline = holdEnd - HOLD_MARGIN_MS;
    // The list has its own, shorter limit, but never outlives the hold: a heldUntil earlier than usual ends both.
    this.sourcesDeadline = Math.min(
      this.deadline,
      this.receivedAt + (WRITER_LIMITS.sourceListSeconds - WRITER_LIMITS.sourcePartSeconds) * 1000 - SOURCES_MARGIN_MS,
    );
  }

  /** Before every read and every call: the loop stopping, the switch, the setting and the hold. */
  private async step(by: number = this.deadline): Promise<void> {
    if (this.deps.stopped()) throw new Halt({ outcome: 'halted', why: 'stopping' });
    if (!this.deps.enabled()) throw new Halt({ outcome: 'halted', why: 'disabled' });
    const state = await this.deps.readSwitch();
    // A stop that lands while the switch read is pending still ends the work before the next call.
    if (this.deps.stopped()) throw new Halt({ outcome: 'halted', why: 'stopping' });
    if (state !== 'running') throw new Halt({ outcome: 'halted', why: 'switch' });
    if (this.deps.now() >= by) throw new Halt({ outcome: 'halted', why: 'hold' });
  }

  /** What a refused or failed call means for the work. Returns only for a result. */
  private async expect<T>(outcome: Outcome<T>, call: string): Promise<T> {
    if (outcome.ok) return outcome.result;
    if ('unavailable' in outcome) throw new Halt({ outcome: 'dropped', why: `${call}:unavailable`, backOffMs: 0 });
    const code = outcome.refusal.code;
    const result: WorkResult = { outcome: 'dropped', why: `${call}:${code}` };
    // Busy, or a wait named on any refusal: the next ask waits, rather than following at once.
    const wait = retryAfterMs(outcome);
    if (wait !== null || isTryLater(outcome)) result.backOffMs = wait ?? 0;
    if (code === 'target_stopped' && this.session) {
      // A stop holds on both sides: end the matching grant here, covering this opt-in. A chosen site's
      // row is the console's, which the sync copy can only read: the index's stop holds there.
      try {
        await this.deps.recordIndexStop(this.session.ownerId, this.work.optInRecord + 1);
      } catch (err) {
        console.error('[indexSync] could not record the stop the index reported:', err instanceof Error ? err.name : 'error');
      }
    }
    throw new Halt(result);
  }

  /** Opens the grant or the chosen site. Returns a result when nothing may be read. */
  private async open(): Promise<WorkResult | null> {
    const { work, deps } = this;
    await this.step();
    if (work.partition.kind === 'site') {
      if (!deps.openSite) return { outcome: 'not_read', why: 'site' };
      const siteId = work.partition.site;
      let site: SiteWorkSession;
      try {
        site = await deps.openSite(siteId, work.optInRecord, this.deadline);
      } catch (err) {
        if (err instanceof SiteRefused) return { outcome: 'not_read', why: `site:${err.reason}` };
        throw err;
      }
      // Belt and braces: the session must be this site's, under the number the index named.
      if (site.siteId !== siteId || site.optInNumber !== work.optInRecord) return { outcome: 'not_read', why: 'site:mismatch' };
      this.reader = siteReader(site);
      return null;
    }
    const owner = work.partition.owner;
    let session: MailboxSession;
    try {
      session = await deps.openGrant(owner, work.optInRecord);
    } catch (err) {
      if (err instanceof GrantRefused) return { outcome: 'not_read', why: `grant:${err.reason}` };
      throw err;
    }
    // Belt and braces: the session must be this person's, under the number the index named.
    if (session.ownerId !== owner || session.optInNumber !== work.optInRecord) return { outcome: 'not_read', why: 'grant:mismatch' };
    this.session = session;
    this.reader = mailboxReader(session);
    return null;
  }

  async run(): Promise<WorkResult> {
    const { work, deps } = this;
    const refused = await this.open();
    if (refused) return refused;

    this.fields = workFields(work, await deps.policyRevision());

    await this.step();
    // The list is read only now, after the work was handed out (never one read before it).
    this.tagRead = await deps.readTags();

    let listed = false;
    let walked = false;
    try {
      const folders = await this.sendSources();
      listed = true;
      await this.checkPass(new Set(folders));
      await this.walk(folders);
      walked = true;
      // The sync succeeded whatever comes of the presence check after it.
      await this.noteSuccess();
      if (work.presenceCheck) await this.presence(folders);
    } catch (err) {
      // A large mailbox takes many works: one that ran out of hold after the index took its list still synced.
      if (listed && !walked && err instanceof Halt && err.result.outcome === 'halted' && err.result.why === 'hold') await this.noteSuccess();
      throw err;
    }
    const result: WorkResult = { outcome: 'done', written: this.written, checked: this.checked };
    if (this.presenceAnswer) result.presence = this.presenceAnswer;
    return result;
  }

  /** A sync succeeded: the 14 days without one, after which a grant ends, count from now. A chosen site has no such rule. */
  private async noteSuccess(): Promise<void> {
    if (!this.session) return;
    try {
      await this.deps.noteSucceeded(this.session.ownerId, this.session.grantId);
    } catch (err) {
      console.error('[indexSync] could not record a successful sync:', err instanceof Error ? err.name : 'error');
    }
  }

  // ── 3. The source list ──

  private async sendSources(): Promise<string[]> {
    await this.step(this.sourcesDeadline);
    let list: Awaited<ReturnType<Reader['listSources']>>;
    try {
      // Every page of the list passes the same step, so a hold or stop ends it before its next read.
      list = await this.reader.listSources(WRITER_LIMITS.sourcesPerList, () => this.step(this.sourcesDeadline));
    } catch (err) {
      if (err instanceof Halt) throw err;
      const why = refusedWhy(err);
      if (why) throw new Halt({ outcome: 'dropped', why });
      // Mail off for the person, or for everyone: the mailbox has nothing to walk.
      if (err instanceof ChangeFeedRefused && err.reason === 'source-refused') list = { overLimit: false, ids: [] };
      else throw new Halt({ outcome: 'dropped', why: err instanceof ChangeFeedRefused ? `sources:${err.reason}` : 'sources:graph' });
    }
    if (list.overLimit) {
      await this.step(this.sourcesDeadline);
      await this.expect(await this.deps.writer.sources(this.fields, 0, true, true, []), 'sources');
      return [];
    }
    const parts = list.ids.length === 0 ? [[]] : chunked(list.ids, WRITER_LIMITS.sourcesPerPart);
    for (let part = 0; part < parts.length; part++) {
      // eslint-disable-next-line security/detect-object-injection -- part is a numeric index into a local array
      const sources: SourceRef[] = parts[part].map((id) => this.reader.sourceRef(id));
      for (let attempt = 0; ; attempt++) {
        await this.step(this.sourcesDeadline);
        const sent = await this.deps.writer.sources(this.fields, part, part === parts.length - 1, false, sources);
        if (attempt < SOURCE_PART_RETRIES && isTryLater(sent)) {
          // The index commits a part within its limit or answers unavailable. The same part goes again
          // at once, or after the wait the index named when that still leaves time to finish the list.
          // Throttled with no wait named isn't sent again in this work: the loop backs off instead.
          const wait = retryAfterMs(sent);
          const busy = !sent.ok && 'refusal' in sent && sent.refusal.code === 'throttled';
          if (wait !== null ? this.deps.now() + wait < this.sourcesDeadline : !busy) {
            // A wait the loop's stop cut short ends the work: the part isn't sent before the wait is over.
            if (wait && !(await this.deps.sleep(wait))) throw new Halt({ outcome: 'halted', why: 'stopping' });
            continue;
          }
        }
        await this.expect(sent, 'sources');
        break;
      }
    }
    return list.ids;
  }

  // ── 4. The check pass ──

  private async checkPass(folders: ReadonlySet<string>): Promise<void> {
    // The whole list, in groups of at most one check result each. A group is answered
    // before the next is read, so a hold that runs out part way leaves the earlier groups confirmed.
    for (const group of chunked(this.work.check, WRITER_LIMITS.batchItems)) await this.checkGroup(group, folders);
  }

  private async checkGroup(asked: readonly ItemRef[], folders: ReadonlySet<string>): Promise<void> {
    const confirmedAt = new Date(this.deps.now()).toISOString();
    const answers = new Map<string, 'allowed' | 'removed' | 'try_again'>();
    const key = (i: ItemRef) => `${sourceKey(i.source)}\u0000${i.itemId}`;
    const bySource = new Map<string, ItemRef[]>();
    for (const item of asked) {
      const k = sourceKey(item.source);
      bySource.set(k, [...(bySource.get(k) ?? []), item]);
    }
    for (const items of bySource.values()) {
      const id = this.reader.idOf(items[0].source);
      if (id === null || !folders.has(id)) {
        // A folder or drive no longer on the list after policy, or another kind's: nothing in it is allowed.
        for (const i of items) answers.set(key(i), 'removed');
        continue;
      }
      await this.step();
      let outcomes: CheckOutcome[];
      try {
        outcomes = await this.reader.batchCheck(id, items.map((i) => i.itemId));
      } catch (err) {
        const why = refusedWhy(err);
        if (why) throw new Halt({ outcome: 'dropped', why });
        outcomes = [];
      }
      const byId = new Map(outcomes.map((o) => [o.itemId, o.outcome]));
      for (const i of items) answers.set(key(i), byId.get(i.itemId) ?? 'try_again');
    }
    await this.step();
    const sent = await this.deps.writer.checkResults(this.fields, confirmedAt, asked.map((i) => ({ ...i, outcome: answers.get(key(i)) ?? 'try_again' })));
    const result = await this.expect(sent, 'check_results');
    this.checked += result.confirmed + result.removed;
  }

  // ── 5. The walk ──

  /**
   * The tags a write carries, and the list update the first write carries when the list changed.
   * `unavailable` when the list couldn't be read whole; `lost` when the work is pinned to a version
   * whose list the loop no longer keeps and can't read back.
   */
  private prepareTags(): 'ready' | 'unavailable' | 'lost' {
    const read = this.tagRead;
    if (read.kind === 'unavailable') return 'unavailable';
    const pinned = this.work.pinned;
    const last = this.tagState.lastAccepted;
    // Pinned work too: a list that changed since the version the index last accepted rides on the
    // first write, while every write in the walk still carries the pinned version.
    const owed = read.kind === 'list' && last?.digest !== read.digest;
    this.listUpdate = owed ? read.update(last) : null;
    if (pinned) {
      // A site write carries no entries, so a site's pinned walk needs no list kept for it.
      const entries = this.work.partition.kind === 'site' ? [] : pinnedEntries(this.tagState, pinned, read);
      if (entries === null) return 'lost';
      this.tags = { version: pinned, entries: entriesFor(this.work.partition, entries) };
      return 'ready';
    }
    if (read.kind === 'off') {
      this.tags = null;
      return 'ready';
    }
    this.tags = { version: owed ? null : last, entries: entriesFor(this.work.partition, read.entries) };
    return 'ready';
  }

  /** The pinned version's list is gone: the index cuts the walk pinned to it short, and nothing is written. */
  private async pinnedListLost(pinned: TagVersion): Promise<never> {
    await this.step();
    await this.expect(await this.deps.writer.pinnedListLost(this.fields, pinned), 'pinned_list_lost');
    throw new Halt({ outcome: 'dropped', why: 'pinned_list_lost' });
  }

  private async walk(folders: readonly string[]): Promise<void> {
    const ready = this.prepareTags();
    if (ready === 'unavailable') return;
    if (ready === 'lost' && this.work.pinned) await this.pinnedListLost(this.work.pinned);
    // For pinned work these are the cursors stored during the walk pinned to the same version: a
    // walk longer than one hold carries on from where the last accepted page left it.
    const cursors = new Map(this.work.cursors.map((c) => [sourceKey(c.source), c.cursor]));
    const keyOf = (id: string) => sourceKey(this.reader.sourceRef(id));
    // Folders or drives the index already follows first: they are cheap. Walks from the start after.
    const ordered = [...folders].sort((a, b) => Number(!cursors.has(keyOf(a))) - Number(!cursors.has(keyOf(b))));
    for (const id of ordered) {
      await this.walkFolder(id, cursors.get(keyOf(id)) ?? null);
    }
  }

  private async mayWalkFromStart(id: string): Promise<boolean> {
    await this.step();
    const verdict = await this.deps.claimFullWalk({ partition: partitionKey(this.work.partition), source: sourceKey(this.reader.sourceRef(id)) });
    return verdict === 'allowed';
  }

  /** Follows one folder or drive. */
  private async walkFolder(folderId: string, handle: string | null): Promise<void> {
    const source = this.reader.sourceRef(folderId);
    let from = handle;
    if (from === null && !(await this.mayWalkFromStart(folderId))) return;
    for (;;) {
      await this.step();
      let page: ChangePage;
      try {
        page = await this.reader.readChanges(folderId, from ?? undefined, WRITER_LIMITS.batchItems);
      } catch (err) {
        const why = refusedWhy(err);
        if (why) throw new Halt({ outcome: 'dropped', why });
        if (err instanceof ChangeFeedRefused) {
          if (err.reason === 'disabled') throw new Halt({ outcome: 'halted', why: 'disabled' });
          // Not a handle the feed issued for this grant and source: another source's, another grant's, or a URL.
          // It isn't followed, and a walk from the start in its place would write the source on the index's mistake.
          if (err.reason === 'cursor-invalid') {
            console.warn('[indexSync] the index sent a cursor the change feed did not issue for that source; the source is left for this step');
            return;
          }
          const dead = err.reason === 'cursor-expired' || err.reason === 'resync-required' || err.reason === 'link-refused';
          if (dead && from !== null && (await this.mayWalkFromStart(folderId))) {
            from = null;
            continue;
          }
        }
        // Refused or failed for now: the cursor stays where it is and the next work tries again.
        return;
      }
      const items = await this.readPage(folderId, page);
      if (items === null) return;
      const batches = items.length === 0 ? [[]] : chunked(items, WRITER_LIMITS.batchItems);
      for (let i = 0; i < batches.length; i++) {
        const last = i === batches.length - 1;
        // A page larger than a write is sent as a chain on one cursor: only the last says whether more waits.
        // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
        await this.sendWrite({ source, fromCursor: i === 0 ? from : page.cursor, cursor: page.cursor, more: last ? !page.complete : true, items: batches[i] });
      }
      from = page.cursor;
      if (page.complete) return;
    }
  }

  /**
   * The page's items, read as clean chunks. Null when any changed item has no
   * verdict yet: the page isn't sent, so the cursor never moves past an item
   * that was neither sent nor removed.
   */
  private async readPage(folderId: string, page: ChangePage): Promise<WriteItem[] | null> {
    const upserts = page.changes.filter((c) => c.change === 'upsert').map((c) => c.id);
    const read = new Map<string, ReadOutcome>();
    for (const ids of chunked(upserts, WRITER_LIMITS.batchItems)) {
      await this.step();
      let outcomes: ReadOutcome[];
      try {
        outcomes = await this.reader.batchRead(folderId, ids);
      } catch (err) {
        const why = refusedWhy(err);
        if (why) throw new Halt({ outcome: 'dropped', why });
        return null;
      }
      for (const o of outcomes) read.set(o.itemId, o);
    }
    const items: WriteItem[] = [];
    const seen = new Set<string>();
    for (const change of page.changes) {
      if (seen.has(change.id)) continue;
      seen.add(change.id);
      if (change.change === 'removed') {
        items.push({ change: 'removed', itemId: change.id });
        continue;
      }
      const o = read.get(change.id);
      if (!o || o.outcome === 'try_again') return null;
      if (o.outcome === 'removed') {
        items.push({ change: 'removed', itemId: change.id });
        continue;
      }
      if (o.chunks.length === 0) {
        items.push({ change: 'without_text', itemId: o.itemId, contentVersion: o.contentVersion, itemDate: o.itemDate, reason: o.tooLarge ? 'too_large' : 'no_text' });
        continue;
      }
      const names: { title?: string; subject?: string; path?: string } = {};
      if (o.names.subject !== undefined) names.subject = o.names.subject;
      if (o.names.title !== undefined) names.title = o.names.title;
      if (o.names.path !== undefined) names.path = o.names.path;
      const item: Extract<WriteItem, { change: 'changed' }> = { change: 'changed', itemId: o.itemId, contentVersion: o.contentVersion, itemDate: o.itemDate, names, chunks: o.chunks.map((c) => ({ number: c.number, text: c.text })) };
      // A file's library column text, as read. Never on mail, where the index refuses it.
      if (this.reader.sourceRef(folderId).kind === 'drive' && o.columns && o.columns.length > 0) item.columns = [...o.columns];
      items.push(item);
    }
    return items;
  }

  // ── 6. The weekly presence check ──

  /**
   * Picks up to 20 items that changed between an hour and 30 days ago, that
   * policy allows and that have text, and asks the index which it stores.
   * Folders are looked in in the source list's order, at most
   * PRESENCE_FOLDERS of them, the newest changes in each first, and every
   * candidate goes through the batch read, which applies the same policy as
   * the walk: the service switches, the folder deny-list, blocked labels and
   * the grant's window. Only an item read with text is picked; one removed or
   * without text is left out, so it never counts as missing.
   *
   * A pick the loop couldn't make whole isn't sent: a listing or read that
   * failed, or an item with no verdict yet, leaves the check unanswered and
   * still due, so the next work makes it. Sending a short pick instead would
   * tell the index all was well when it had only been asked about less.
   * A mailbox with nothing in the window sends an empty pick, which answers
   * the check.
   */
  private async presence(folders: readonly string[]): Promise<void> {
    const recentItems = this.reader.recentItems;
    if (!recentItems) {
      console.warn('[indexSync] a site has no listing of recent files yet; its presence check stays due');
      return;
    }
    const now = this.deps.now();
    const window: ChangeWindow = {
      changedAfter: new Date(now - WRITER_LIMITS.presenceChangedWithinDays * 86_400_000).toISOString(),
      changedBefore: new Date(now - WRITER_LIMITS.presenceChangedAfterHours * 3_600_000).toISOString(),
    };
    const picked: ItemRef[] = [];
    for (const folderId of folders.slice(0, PRESENCE_FOLDERS)) {
      const need = WRITER_LIMITS.presenceItems - picked.length;
      if (need <= 0) break;
      await this.step();
      let ids: string[];
      try {
        ids = await recentItems(folderId, window, need);
      } catch (err) {
        const why = refusedWhy(err);
        if (why) throw new Halt({ outcome: 'dropped', why });
        console.warn('[indexSync] the presence check could not list a folder; it stays due:', err instanceof Error ? err.name : 'error');
        return;
      }
      if (ids.length === 0) continue;
      await this.step();
      let read: ReadOutcome[];
      try {
        read = await this.reader.batchRead(folderId, ids);
      } catch (err) {
        const why = refusedWhy(err);
        if (why) throw new Halt({ outcome: 'dropped', why });
        console.warn('[indexSync] the presence check could not read its pick; it stays due:', err instanceof Error ? err.name : 'error');
        return;
      }
      const byId = new Map(read.map((o) => [o.itemId, o]));
      for (const itemId of ids) {
        const o = byId.get(itemId);
        if (!o || o.outcome === 'try_again') {
          console.warn('[indexSync] the presence check has an item with no verdict yet; it stays due');
          return;
        }
        if (o.outcome === 'changed' && o.chunks.length > 0) picked.push({ source: this.reader.sourceRef(folderId), itemId });
      }
    }
    await this.step();
    const answer = await this.expect(await this.deps.writer.presence(this.fields, picked), 'presence');
    this.presenceAnswer = { asked: picked.length, stored: answer.stored.length };
    if (answer.stored.length < picked.length) console.warn(`[indexSync] presence check: the index stores ${answer.stored.length} of ${picked.length} items asked about`);
  }

  private async sendWrite(page: { source: SourceRef; fromCursor: string | null; cursor: string; more: boolean; items: WriteItem[] }): Promise<void> {
    for (let attempt = 0; ; attempt++) {
      await this.step();
      const sent = await this.deps.writer.write(this.fields, { ...page, tags: this.tags, ...(this.listUpdate ? { listUpdate: this.listUpdate } : {}) });
      if (!sent.ok && 'refusal' in sent && sent.refusal.code === 'tag_list_stale' && this.tagRead.kind === 'list') {
        // The index holds another newest version: send the list again as replacing that one, before anything else.
        // Kept for the next work too, so a stale refusal that ends this one isn't met again there.
        this.tagState.lastAccepted = sent.refusal.newest ?? null;
        if (attempt === 0) {
          // A wait named on the refusal holds here too: the replacement goes after it while the hold
          // leaves time, and otherwise the work ends and the loop backs off for it.
          const wait = retryAfterMs(sent);
          if (wait === null || this.deps.now() + wait < this.deadline) {
            if (wait !== null) await this.deps.sleep(wait);
            // The list may have changed since the work read it: the replacement is the list as it reads now.
            await this.step();
            this.tagRead = await this.deps.readTags();
            const ready = this.prepareTags();
            if (ready === 'unavailable') throw new Halt({ outcome: 'dropped', why: 'tags:unavailable' });
            if (ready === 'lost' && this.work.pinned) await this.pinnedListLost(this.work.pinned);
            continue;
          }
        }
      }
      const result = await this.expect(sent, 'write');
      if (this.listUpdate && result.tagList) {
        this.tagState.lastAccepted = result.tagList;
        if (this.tagRead.kind === 'list') keepVersion(this.tagState, result.tagList, this.tagRead.entries);
        // A pinned walk goes on at its pinned version; other work writes at the one the index gave.
        if (this.tags && !this.work.pinned) this.tags = { ...this.tags, version: result.tagList };
        this.listUpdate = null;
      }
      this.written += result.written;
      return;
    }
  }
}
