/**
 * The index contract kit (src/contract), copied in whole, and the sync loop
 * held to it (docs/index-sync.md, "The contract").
 *
 * The kit is the index's: every message both sides exchange, its ceilings,
 * and the conformance cases each side passes. This file checks that the copy
 * is unedited and is the version this server speaks, that the limits the loop
 * holds the index to are the kit's, and runs the kit's m365-mcp cases against
 * the real sync loop.
 *
 * The side handed to the suite is this server's own: SyncLoop.once and
 * processWork, the WriterClient and its answer checks, unchanged. Only what
 * sits behind a grant is a double: the tenant below answers the grant
 * session's folder list, change feed, batch read and batch check from the
 * kit's synthetic fixture, the way Graph and the policy checks behind them
 * would. Each step runs a fresh SyncLoop sharing one tag state, as one long
 * run of the loop would after its ended-grant list was read again.
 *
 * The cases this build doesn't pass yet are listed in NOT_YET with the reason,
 * and run as expected failures: one that starts passing fails the build until
 * it is taken off the list.
 */
import { join } from 'path';
import { createHash } from 'crypto';
import { LIMITS, type PartitionRef } from '../contract/schema';
import { CONTRACT_VERSION, expectContractVersion } from '../contract/version';
import { verifyKit } from '../contract/verify';
import { mcpConformance } from '../contract/conformance/mcp-side';
import { FIXTURE } from '../contract/conformance/fixture';
import type { Caller, Fixture, FixtureTag, ItemAt, McpHarness, McpSide } from '../contract/conformance/sides';
import type { IndexOp } from '../contract/schema';
import type { ChangePage, FeedChange } from '../services/changeFeed/changeFeed.js';
import { ChangeFeedRefused } from '../services/changeFeed/config.js';
import { GrantRefused } from '../services/indexGrants/config.js';
import type { CheckOutcome, ReadOutcome } from '../services/indexBatch.js';
import { SyncLoop, type LoopHooks } from '../services/indexSync/loop.js';
import { sendCheckAsks, type CheckAskQueue } from '../services/indexSync/checkNow.js';
import { planCheckAsks, type AskSettlement, type CheckTarget } from '../services/indexChanges/checkAsks.js';
import { describeRead, newTagState, type TagState } from '../services/indexSync/tags.js';
import type { MailboxSession, SyncDeps } from '../services/indexSync/work.js';
import { WRITER_LIMITS, WriterClient, type ItemRef, type SyncCall } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';

const KIT = join(__dirname, '..', 'contract');

describe('the contract kit', () => {
  it('is the index\'s copy, unedited', () => {
    expect(verifyKit(KIT)).toEqual([]);
  });

  it('is the version this server speaks', () => {
    expect(() => expectContractVersion(INDEX_PROTOCOL_VERSION)).not.toThrow();
    expect(INDEX_PROTOCOL_VERSION).toBe(CONTRACT_VERSION);
  });

  it('fixes the limits the loop holds the index to', () => {
    expect(WRITER_LIMITS.batchItems).toBe(LIMITS.batchItems);
    expect(WRITER_LIMITS.checkItems).toBe(LIMITS.checkItems);
    expect(WRITER_LIMITS.holdSeconds).toBe(LIMITS.holdSeconds);
    expect(WRITER_LIMITS.sourceListSeconds).toBe(LIMITS.sourceListSeconds);
    expect(WRITER_LIMITS.sourcePartSeconds).toBe(LIMITS.sourcePartSeconds);
    expect(WRITER_LIMITS.sourcesPerPart).toBe(LIMITS.sourcesPerPart);
    expect(WRITER_LIMITS.sourcesPerList).toBe(LIMITS.sourcesPerList);
    expect(WRITER_LIMITS.endedGrants).toBe(LIMITS.endedGrants);
    expect(WRITER_LIMITS.checkNowItems).toBe(LIMITS.checkNowItems);
  });
});

// ── A tenant behind the grant session ──

/** The kit's scripted index holds every work until this time. The loop's clock starts each step ten minutes before it. */
const HELD_UNTIL = Date.parse('2026-12-01T08:10:00Z');
const GRACE_MS = LIMITS.cursorGraceDays * 86_400_000;
const DIGEST_KEY = Buffer.alloc(32, 7);

interface Item {
  readonly itemId: string;
  readonly folderId: string;
  readonly itemDate: string;
  readonly names: { subject?: string; title?: string; path?: string };
  labels: Set<string>;
  chunks: string[];
  version: number;
  /** When the item last changed, as Graph's lastModifiedDateTime: its date in the fixture, the tenant's clock once touched. */
  changedAt: number;
  deleted: boolean;
  transient: boolean;
  textless: 'no_text' | 'too_large' | 'unreadable' | null;
}

interface Handle {
  readonly owner: string;
  readonly folderId: string;
  /** How far into the folder's log this handle has reported. */
  readonly position: number;
  /** Changes of a walk or a long page still to hand out before following the log. */
  readonly pending: readonly FeedChange[];
  readonly predecessor: string | null;
  successorUsedAt: number | null;
  expired: boolean;
}

interface Grant {
  optIn: number;
  ended: boolean;
}

function grantKey(ref: PartitionRef): string {
  return ref.kind === 'mailbox' ? `mailbox:${ref.owner}` : `site:${ref.site}`;
}

/** Mail only: this build's loop reads no site, so a site's items are kept only for the harness to touch. */
class Tenant {
  /** By owner, then folder, then item id. */
  private readonly mail = new Map<string, Map<string, Map<string, Item>>>();
  /** Each folder's log of changed item ids, and whether the feed reported them. */
  private readonly logs = new Map<string, Array<{ itemId: string; hidden: boolean }>>();
  private readonly handles = new Map<string, Handle>();
  readonly grants = new Map<string, Grant>();
  private readonly blocked = new Set<string>();
  tags: Map<number, FixtureTag> | null;
  revision = 1;
  silent = false;
  /** The tenant's own clock, which the harness moves. Cursor grace runs on it. */
  now = Date.parse('2026-12-01T08:00:00Z');
  /** Where the tenant's clock started, which is where the loop's stays: see recentItems. */
  private readonly start = this.now;
  private handleCount = 0;

  constructor(fixture: Fixture) {
    for (const box of fixture.mailboxes) {
      const folders = new Map<string, Map<string, Item>>();
      for (const f of box.folders) {
        const items = new Map<string, Item>();
        for (const it of f.items) {
          items.set(it.itemId, { itemId: it.itemId, folderId: f.folderId, itemDate: it.itemDate, names: { ...it.names }, labels: new Set(it.labels), chunks: [...it.chunks], version: 1, changedAt: Date.parse(it.itemDate), deleted: false, transient: false, textless: null });
        }
        folders.set(f.folderId, items);
        this.logs.set(`${box.owner}|${f.folderId}`, []);
      }
      this.mail.set(box.owner, folders);
    }
    this.tags = fixture.tags === null ? null : new Map(fixture.tags.map((t) => [t.number, t]));
  }

  private item(owner: string, folderId: string, itemId: string): Item | undefined {
    return this.mail.get(owner)?.get(folderId)?.get(itemId);
  }

  private allowed(item: Item | undefined): item is Item {
    if (!item || item.deleted) return false;
    for (const l of item.labels) if (this.blocked.has(l)) return false;
    return true;
  }

  /** The item a harness call names, or undefined for a site's, which the loop never reads. */
  find(at: ItemAt): Item | undefined {
    if (at.grant.kind !== 'mailbox' || at.source.kind !== 'mail_folder') return undefined;
    const item = this.item(at.grant.owner, at.source.folderId, at.itemId);
    if (!item) throw new Error('no such item in the fixture');
    return item;
  }

  touch(at: ItemAt, change: (item: Item) => void): void {
    const item = this.find(at);
    if (!item || at.grant.kind !== 'mailbox') return;
    change(item);
    item.changedAt = this.now;
    this.logs.get(`${at.grant.owner}|${item.folderId}`)?.push({ itemId: item.itemId, hidden: this.silent });
  }

  block(label: string): void {
    this.blocked.add(label);
    this.revision += 1;
  }

  addFolders(owner: string, count: number): void {
    const folders = this.mail.get(owner);
    if (!folders) return;
    const existing = folders.size;
    for (let i = 0; i < count; i++) {
      const folderId = `folder-added-${existing + i}`;
      folders.set(folderId, new Map());
      this.logs.set(`${owner}|${folderId}`, []);
    }
  }

  expireHandles(): void {
    for (const h of this.handles.values()) h.expired = true;
  }

  session(owner: string, optIn: number): MailboxSession {
    const folders = (): Map<string, Map<string, Item>> => this.mail.get(owner) ?? new Map();
    return {
      grantId: `grant-${owner}`,
      ownerId: owner,
      optInNumber: optIn,
      listFolders: async (limit, beforePage) => {
        await beforePage?.();
        const ids = [...folders().keys()];
        return ids.length > limit ? { overLimit: true } : { overLimit: false, folderIds: ids };
      },
      readChanges: async (folder, cursor, pageSize = LIMITS.batchItems): Promise<ChangePage> => {
        const log = this.logs.get(`${owner}|${folder.folderId}`) ?? [];
        let pending: FeedChange[];
        let position: number;
        if (cursor === undefined) {
          // From the start: every item there now, as Graph's delta lists it. Policy is the batch read's.
          pending = [...(folders().get(folder.folderId)?.values() ?? [])].filter((i) => !i.deleted).map((i) => ({ id: i.itemId, change: 'upsert' }));
          position = log.length;
        } else {
          const h = this.handles.get(cursor);
          if (!h || h.owner !== owner || h.folderId !== folder.folderId) throw new ChangeFeedRefused('cursor-invalid', 'not a handle for this grant and folder');
          if (h.expired || (h.successorUsedAt !== null && this.now - h.successorUsedAt > GRACE_MS)) throw new ChangeFeedRefused('cursor-expired', 'expired');
          const before = h.predecessor ? this.handles.get(h.predecessor) : undefined;
          if (before && before.successorUsedAt === null) before.successorUsedAt = this.now;
          if (h.pending.length > 0) {
            pending = [...h.pending];
            position = h.position;
          } else {
            const touched = new Set(log.slice(h.position).filter((e) => !e.hidden).map((e) => e.itemId));
            pending = [...touched].map((id) => ({ id, change: this.item(owner, folder.folderId, id)?.deleted ? 'removed' : 'upsert' }));
            position = log.length;
          }
        }
        const rest = pending.slice(pageSize);
        const handle = `cf-${createHash('sha256').update(`${owner}|${folder.folderId}|${++this.handleCount}`).digest('hex').slice(0, 24)}`;
        this.handles.set(handle, { owner, folderId: folder.folderId, position, pending: rest, predecessor: cursor ?? null, successorUsedAt: null, expired: false });
        return { changes: pending.slice(0, pageSize), cursor: handle, complete: rest.length === 0, policyRevision: this.revision };
      },
      batchRead: async (folder, ids) =>
        ids.map((itemId): ReadOutcome => {
          const item = this.item(owner, folder.folderId, itemId);
          if (!this.allowed(item)) return { itemId, outcome: 'removed' };
          if (item.transient) return { itemId, outcome: 'try_again', reason: 'throttled' };
          const base = { itemId, outcome: 'changed' as const, contentVersion: `v${item.version}`, itemDate: item.itemDate, names: { ...item.names } };
          if (item.textless === 'too_large') return { ...base, chunks: [], tooLarge: true };
          if (item.textless !== null) return { ...base, chunks: [] };
          return { ...base, chunks: item.chunks.map((text, number) => ({ number, text })) };
        }),
      batchCheck: async (folder, ids) =>
        ids.map((itemId): CheckOutcome => {
          const item = this.item(owner, folder.folderId, itemId);
          if (!this.allowed(item)) return { itemId, outcome: 'removed' };
          return item.transient ? { itemId, outcome: 'try_again', reason: 'throttled' } : { itemId, outcome: 'allowed' };
        }),
      recentItems: async (folder, window, top) => {
        // The scripted index holds every work until HELD_UNTIL, so the loop's clock starts each step at
        // the same time and can't follow the tenant's. The window is the loop's, moved by however far
        // the harness has moved the tenant's clock, as Graph would read it on one clock.
        const shift = this.now - this.start;
        const after = Date.parse(window.changedAfter) + shift;
        const before = Date.parse(window.changedBefore) + shift;
        // Ids only, newest change first, as the listing asks Graph. Policy is the batch read's.
        return [...(folders().get(folder.folderId)?.values() ?? [])]
          .filter((i) => !i.deleted && i.changedAt >= after && i.changedAt <= before)
          .sort((a, b) => b.changedAt - a.changedAt)
          .slice(0, top)
          .map((i) => i.itemId);
      },
    };
  }
}

// ── The side ──

const CALLS: ReadonlySet<string> = new Set<SyncCall>(['due', 'sources', 'write', 'check_results', 'pinned_list_lost', 'policy_revision', 'presence', 'check_now']);

async function makeSide(fixture: Fixture): Promise<McpSide> {
  const tenant = new Tenant(fixture);
  let tagState: TagState = newTagState();
  let loopNow = HELD_UNTIL - LIMITS.holdSeconds * 1000;
  // The asks the webhook keeps, as IndexCheckAsks holds them: planned into check_now calls and waiting until settled.
  const asks: Array<{ partition: PartitionRef; items: ItemRef[] | null; state: AskSettlement['state'] }> = [];
  const checkAsks: CheckAskQueue = {
    enabled: () => true,
    waiting: async () =>
      asks
        .filter((a) => a.state === 'waiting')
        .map((a) => ({
          partition: a.partition,
          items: a.items,
          claim: async () => a.state === 'waiting',
          settle: async (outcome: AskSettlement) => {
            a.state = outcome.state;
          },
          release: async () => undefined,
        })),
    liveGrant: async (partition) => {
      const g = tenant.grants.get(grantKey(partition));
      return g !== undefined && !g.ended;
    },
  };

  const deps = (index: Caller<IndexOp>): SyncDeps => ({
    writer: new WriterClient(async (call, body) => {
      if (!CALLS.has(call)) throw new Error('not a sync call');
      return index(call as IndexOp, body);
    }),
    openGrant: async (ownerId, optInNumber) => {
      const g = tenant.grants.get(grantKey({ kind: 'mailbox', owner: ownerId }));
      if (!g) throw new GrantRefused('not-found', 'no grant');
      if (g.ended) throw new GrantRefused('stopped', 'ended');
      if (g.optIn !== optInNumber) throw new GrantRefused('opt-in-mismatch', 'another number');
      return tenant.session(ownerId, g.optIn);
    },
    noteSucceeded: async () => undefined,
    recordIndexStop: async (ownerId) => {
      const g = tenant.grants.get(grantKey({ kind: 'mailbox', owner: ownerId }));
      if (g) g.ended = true;
    },
    policyRevision: async () => tenant.revision,
    endedOwners: async () => [...tenant.grants.entries()].filter(([k, g]) => g.ended && k.startsWith('mailbox:')).map(([k]) => k.slice('mailbox:'.length)),
    readSwitch: async () => 'running',
    claimFullWalk: async () => 'allowed',
    readTags: async () =>
      tenant.tags === null
        ? { kind: 'off' }
        : describeRead([...tenant.tags.values()].map((t) => ({ number: t.number, name: t.name, otherNames: [...t.otherNames], type: t.type, description: t.description })), DIGEST_KEY),
    enabled: () => true,
    now: () => loopNow,
    sleep: async (ms) => {
      loopNow += ms;
      return true;
    },
    stopped: () => false,
    checkAsks,
  });

  const hooks: LoopHooks = {
    sleep: async (ms) => {
      loopNow += ms;
    },
    random: () => 0.5,
  };

  const harness: McpHarness = {
    grant: async (ref, optInRecord) => {
      tenant.grants.set(grantKey(ref), { optIn: optInRecord, ended: false });
    },
    endGrant: async (ref) => {
      const g = tenant.grants.get(grantKey(ref));
      if (g) g.ended = true;
    },
    hasLiveGrant: async (ref) => {
      const g = tenant.grants.get(grantKey(ref));
      return g !== undefined && !g.ended;
    },
    editItem: async (at, chunks) =>
      tenant.touch(at, (i) => {
        i.chunks = [...chunks];
        i.version += 1;
      }),
    deleteItem: async (at) =>
      tenant.touch(at, (i) => {
        i.deleted = true;
      }),
    labelItem: async (at, label) =>
      tenant.touch(at, (i) => {
        i.labels.add(label);
      }),
    blockLabel: async (label) => tenant.block(label),
    failItemTransiently: async (at) => {
      const item = tenant.find(at);
      if (item) item.transient = true;
    },
    silenceFeed: async (on) => {
      tenant.silent = on;
    },
    expireCursors: async () => tenant.expireHandles(),
    renameTag: async (number, name) => {
      const tag = tenant.tags?.get(number);
      if (!tag) throw new Error('no such tag in the fixture');
      tenant.tags?.set(number, { ...tag, name });
    },
    putTag: async (tag) => {
      tenant.tags ??= new Map();
      tenant.tags.set(tag.number, tag);
    },
    deleteTag: async (number) => {
      tenant.tags?.delete(number);
    },
    withoutText: async (at, reason) =>
      tenant.touch(at, (i) => {
        i.textless = reason;
        i.version += 1;
      }),
    addSources: async (ref, count) => {
      if (ref.kind === 'mailbox') tenant.addFolders(ref.owner, count);
    },
    restart: async () => {
      tagState = newTagState();
    },
    advanceClock: async (seconds) => {
      tenant.now += seconds * 1000;
    },
  };

  return {
    syncStep: async (index) => {
      // Every step is a new hold: the scripted index hands each work out until HELD_UNTIL.
      loopNow = HELD_UNTIL - LIMITS.holdSeconds * 1000;
      await new SyncLoop(deps(index), 1, hooks, tagState).once();
    },
    showOptIn: () => Promise.reject(new Error('the opt-in screen is the answering copy\'s console, not the sync loop')),
    checkNow: async (index, ask) => {
      // What the webhook keeps for a check, planned by the same code, then the sync copy's send as at the start of a step.
      const targets: CheckTarget[] =
        ask.kind === 'partition'
          ? [{ kind: 'partition', partition: ask.partition }]
          : ask.items.map((at) => ({ kind: 'item', partition: at.grant, source: at.source, itemId: at.itemId }));
      for (const planned of planCheckAsks(targets)) asks.push({ ...planned, state: 'waiting' });
      await sendCheckAsks(checkAsks, deps(index).writer, () => false);
    },
    harness,
  };
}

/**
 * The m365-mcp cases this build doesn't pass, each with why. They run as
 * expected failures, so one that starts passing fails until it comes off.
 */
const SITES = 'this build reads no site: a site\'s work is dropped (docs/index-sync.md, "Not built")';
const NO_ENTRIES = 'a mailbox write carries no tag entries until it is decided how to learn which entries a person can open';
const NOT_YET: ReadonlyMap<string, string> = new Map<string, string>([
  ['sends its policy revision, asks what is due, and sends nothing more when nothing is', 'the loop makes no policy_revision call: the revision travels on due and every call after it'],
  ['sends a raised revision first and on everything after, walks past what the rule blocks, and checks it as removed', SITES],
  // The mailbox half passes; the case goes on to a site.
  ['answers one result per item it was handed, in order, and never confirms an id under a folder or drive it is not in', SITES],
  ['writes each file under the drive it is in, when two drives of one site hold the same id, and never under the other', SITES],
  ['never follows a handle it did not issue for that grant and that folder or drive: another source\'s, another grant\'s, or a URL', SITES],
  ['sends with each write the tag list its grant\'s holder can open, and a rename keeps the number', `${NO_ENTRIES}; and ${SITES}`],
  ['after a stale refusal reads the list again and sends it as replacing the newest version the index named, before any other write', `the replacement describes the list read at the start of the work, not a new read; and ${NO_ENTRIES}`],
  ['sends the text of the library columns named for tags with files, and none with mail', SITES],
  ['sends an item it can read about but get no text from with its reason, and one policy refuses as removed, never with a reason', SITES],
  // The mailbox half passes; the case goes on to a site's ended grant.
  ['names every partition whose grant has ended each time it asks what is due', SITES],
  ['walks pinned work from the start where no cursor is listed and carries on from one that is, with the list kept for its version, and says the list is lost when it can\'t read that version back', `no list is kept for a pinned version, so pinned_list_lost is never sent; and ${NO_ENTRIES}`],
  ['sends one empty last part for a partition with nothing to walk, and writes nothing', SITES],
  ['sends a list of 5,001 sources as two parts, in order, before any write', SITES],
  ['sends a list of exactly 50,000 sources as 10 parts, and for 50,001 sends only the over-limit marker, writes nothing and keeps the grant', SITES],
  // The check_now half passes; the case goes on to check a site's work.
  ['marks a whole mailbox or site with one check_now naming no items, nothing for one without a live grant, and checks what due hands out as for any check', SITES],
  ['reads the newest record number from status when it shows the opt-in screen and sends that number when the person agrees, however the record has grown since; after a refusal for good it sends nothing until the screen is shown again, which reads the number again', 'the opt-in screen is the answering copy\'s console, not the sync loop, and is not wired to this harness'],
]);

describe('contract conformance: the sync loop as m365-mcp', () => {
  const cases = mcpConformance();

  it('the kit names the batched check case this version is for, and every case listed as not yet', () => {
    expect(cases.some((c) => c.name.startsWith('answers a list to check longer than a batch'))).toBe(true);
    const names = new Set(cases.map((c) => c.name));
    expect([...NOT_YET.keys()].filter((n) => !names.has(n))).toEqual([]);
  });

  for (const c of cases) {
    const why = NOT_YET.get(c.name);
    if (why === undefined) it(c.name, async () => c.run(await makeSide(FIXTURE)));
    else it.failing(`${c.name} [not yet: ${why}]`, async () => c.run(await makeSide(FIXTURE)));
  }
});

