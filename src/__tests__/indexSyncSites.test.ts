/**
 * Chosen sites in the sync loop (services/indexSync/sites.ts and the site
 * half of work.ts).
 *
 * What these tests hold:
 *  - a site's work reads the site's own drives through the site session:
 *    the drives go to the index as the source list, each page under its
 *    drive, and the weekly presence check stays due;
 *  - a site the cycle or the chosen list refuses is never read, and a site
 *    chosen under another opt-in number is refused before it is opened;
 *  - a refusal part way through a work ends it, and nothing more is sent;
 *  - every worker shares one cycle while it lasts past the work, a new one
 *    starts otherwise, a cycle that couldn't start isn't tried again for
 *    CYCLE_RETRY_MS, and a refusal about the cycle drops it;
 *  - chosen sites whose lifetime ran out are named to the index as ended.
 */
import type { ChangePage } from '../services/changeFeed/changeFeed.js';
import type { CheckOutcome, ReadOutcome } from '../services/indexBatch.js';
import { newLoopState, SyncLoop, type LoopHooks } from '../services/indexSync/loop.js';
import { CYCLE_RETRY_MS, endedChosenSites, SiteCycles, type SiteCyclesDeps } from '../services/indexSync/sites.js';
import { newTagState } from '../services/indexSync/tags.js';
import { processWork, type SiteWorkSession, type SyncDeps } from '../services/indexSync/work.js';
import { WriterClient, type Work } from '../services/indexSync/writer.js';
import { INDEX_PROTOCOL_VERSION } from '../services/meaningBackend.js';
import { SiteRefused } from '../services/siteIndex/config.js';
import type { SiteCycle, SiteSession } from '../services/siteIndex/siteUse.js';

const T0 = Date.parse('2026-12-22T09:00:00Z');
const SITE = 'contoso.sharepoint.com,11111111-1111-4111-8111-111111111111,22222222-2222-4222-8222-222222222222';
const HOUR = 3_600_000;

interface Call {
  call: string;
  body: Record<string, unknown>;
}

/** An index that takes everything it is sent, and can refuse one call by name. */
function writer(calls: Call[], refuse: Map<string, string> = new Map()): WriterClient {
  return new WriterClient(async (call, body) => {
    calls.push({ call, body: JSON.parse(JSON.stringify(body)) as Record<string, unknown> });
    const code = refuse.get(call);
    if (code) return { contract: INDEX_PROTOCOL_VERSION, ok: false, refusal: { code, kind: 'refused' } };
    const b = body as Record<string, unknown>;
    const result: Record<string, unknown> =
      call === 'due' ? { work: null }
      : call === 'policy_revision' ? { revision: b.revision }
      : call === 'sources' ? { part: b.part, ...(b.last ? { firstPass: 'running' } : {}) }
      : call === 'write' ? { written: (b.items as unknown[]).length, removed: 0 }
      : call === 'check_results' ? { confirmed: (b.items as unknown[]).length, removed: 0 }
      : call === 'presence' ? { stored: [] }
      : {};
    return { contract: INDEX_PROTOCOL_VERSION, ok: true, ...result };
  });
}

/** A site with two drives, each holding files, read as the site identity would. */
function site(reads: string[], optInNumber = 4, drives: Record<string, string[]> = { 'drive-a': ['f1', 'f2'], 'drive-b': ['f3'] }): SiteWorkSession {
  return {
    siteId: SITE,
    optInNumber,
    driveIds: Object.keys(drives),
    async readChanges(drive, cursor): Promise<ChangePage> {
      reads.push(`changes:${drive.driveId}`);
      const ids = cursor ? [] : drives[drive.driveId] ?? [];
      return { changes: ids.map((id) => ({ id, change: 'upsert' })), cursor: `h-${drive.driveId}`, complete: true, policyRevision: 3 };
    },
    async batchRead(drive, ids): Promise<ReadOutcome[]> {
      reads.push(`read:${drive.driveId}`);
      return ids.map((itemId) => ({ itemId, outcome: 'changed', contentVersion: 'v1', itemDate: '2026-12-01T00:00:00Z', names: { title: itemId }, chunks: [{ number: 0, text: `text of ${itemId}` }] }));
    },
    async batchCheck(drive, ids): Promise<CheckOutcome[]> {
      reads.push(`check:${drive.driveId}`);
      return ids.map((itemId) => ({ itemId, outcome: 'allowed' }));
    },
  };
}

function work(over: Partial<Work> = {}): Work {
  return { partition: { kind: 'site', site: SITE }, epoch: 1, optInRecord: 4, cursors: [], check: [], pinned: null, presenceCheck: false, lease: 'lease-1', heldUntil: new Date(T0 + 600_000).toISOString(), ...over };
}

function deps(calls: Call[], open: SyncDeps['openSite'], extra: Partial<SyncDeps> = {}): SyncDeps & { stops: number; successes: number } {
  const d = {
    stops: 0,
    successes: 0,
    writer: writer(calls),
    openGrant: async () => {
      throw new Error('a site work opened a grant');
    },
    openSite: open,
    async noteSucceeded() {
      d.successes += 1;
    },
    async recordIndexStop() {
      d.stops += 1;
    },
    policyRevision: async () => 3,
    endedOwners: async () => [],
    readSwitch: async () => 'running' as const,
    claimFullWalk: async () => 'allowed' as const,
    readTags: async () => ({ kind: 'off' as const }),
    enabled: () => true,
    now: () => T0,
    sleep: async () => true,
    stopped: () => false,
    ...extra,
  };
  return d;
}

describe('a site\'s work', () => {
  it('sends the site\'s drives as the source list and each page under its drive, and leaves the presence check due', async () => {
    const calls: Call[] = [];
    const reads: string[] = [];
    let until = 0;
    const d = deps(calls, async (siteId, optIn, u) => {
      until = u;
      expect([siteId, optIn]).toEqual([SITE, 4]);
      return site(reads);
    });
    const result = await processWork(work({ presenceCheck: true, check: [{ source: { kind: 'drive', driveId: 'drive-a' }, itemId: 'f1' }, { source: { kind: 'mail_folder', folderId: 'inbox' }, itemId: 'm1' }] }), d, newTagState());
    expect(result).toEqual({ outcome: 'done', written: 3, checked: 2 });
    // The cycle has to last to the work's own deadline: the hold, less the margin.
    expect(until).toBe(T0 + 540_000);

    const sources = calls.filter((c) => c.call === 'sources');
    expect(sources).toHaveLength(1);
    expect(sources[0].body.sources).toEqual([{ kind: 'drive', driveId: 'drive-a' }, { kind: 'drive', driveId: 'drive-b' }]);
    expect(calls.findIndex((c) => c.call === 'sources')).toBeLessThan(calls.findIndex((c) => c.call === 'write'));
    const writes = calls.filter((c) => c.call === 'write');
    expect(writes.map((w) => [w.body.source, (w.body.items as Array<{ itemId: string }>).map((i) => i.itemId)])).toEqual([
      [{ kind: 'drive', driveId: 'drive-a' }, ['f1', 'f2']],
      [{ kind: 'drive', driveId: 'drive-b' }, ['f3']],
    ]);
    // A mail folder named under a site is another kind's source: removed, never checked.
    const answered = calls.find((c) => c.call === 'check_results')!.body.items as Array<{ itemId: string; outcome: string }>;
    expect(answered.map((i) => [i.itemId, i.outcome])).toEqual([['f1', 'allowed'], ['m1', 'removed']]);
    expect(reads.filter((r) => r.startsWith('check:'))).toEqual(['check:drive-a']);
    // No listing of recent files yet, so the check stays due; and a site has no 14-day rule to note.
    expect(calls.some((c) => c.call === 'presence')).toBe(false);
    expect(d.successes).toBe(0);
  });

  it('is not read without a site reader', async () => {
    const calls: Call[] = [];
    expect(await processWork(work(), deps(calls, undefined), newTagState())).toEqual({ outcome: 'not_read', why: 'site' });
    expect(calls).toEqual([]);
  });

  it('is not read when the cycle or the chosen list refuses the site', async () => {
    for (const reason of ['tripped', 'alerts-not-live', 'site-not-chosen', 'opt-in-mismatch', 'site-not-granted'] as const) {
      const calls: Call[] = [];
      const d = deps(calls, async () => {
        throw new SiteRefused(reason, 'refused');
      });
      expect(await processWork(work(), d, newTagState())).toEqual({ outcome: 'not_read', why: `site:${reason}` });
      expect(calls).toEqual([]);
    }
  });

  it('is not read when the session is another number\'s', async () => {
    const calls: Call[] = [];
    const reads: string[] = [];
    expect(await processWork(work(), deps(calls, async () => site(reads, 5)), newTagState())).toEqual({ outcome: 'not_read', why: 'site:mismatch' });
    expect(calls).toEqual([]);
    expect(reads).toEqual([]);
  });

  it('ends at a refusal part way through, and nothing more is read or sent', async () => {
    const calls: Call[] = [];
    const reads: string[] = [];
    const session = site(reads);
    const d = deps(calls, async () => ({
      ...session,
      async readChanges(drive, cursor) {
        if (drive.driveId === 'drive-b') throw new SiteRefused('cycle-ended', 'too old');
        return session.readChanges(drive, cursor);
      },
    }));
    expect(await processWork(work(), d, newTagState())).toEqual({ outcome: 'dropped', why: 'site:cycle-ended' });
    expect(calls.filter((c) => c.call === 'write').map((w) => w.body.source)).toEqual([{ kind: 'drive', driveId: 'drive-a' }]);
    expect(reads.filter((r) => r.endsWith('drive-b'))).toEqual([]);
  });

  it('a stop the index reports ends the work and records no grant stop: the chosen row is the console\'s', async () => {
    const calls: Call[] = [];
    const d = deps(calls, async () => site([]));
    d.writer = writer(calls, new Map([['sources', 'target_stopped']]));
    expect(await processWork(work(), d, newTagState())).toEqual({ outcome: 'dropped', why: 'sources:target_stopped' });
    expect(d.stops).toBe(0);
  });
});

// ── The cycle ──

interface CycleRig {
  clock: { now: number };
  started: number;
  opened: string[];
  chosen: Map<string, number>;
  startFails: SiteRefused | null;
  openFails: SiteRefused | null;
  /** Thrown by the next change feed read of any session. */
  readFails: SiteRefused | null;
  cycles: SiteCycles;
}

function cycleRig(): CycleRig {
  const r: CycleRig = { clock: { now: T0 }, started: 0, opened: [], chosen: new Map([[SITE, 4]]), startFails: null, openFails: null, readFails: null, cycles: undefined as unknown as SiteCycles };
  const d: SiteCyclesDeps = {
    async startCycle(): Promise<SiteCycle> {
      r.started += 1;
      await new Promise((res) => setImmediate(res));
      if (r.startFails) throw r.startFails;
      const n = r.started;
      const startedAt = r.clock.now;
      return {
        startedAt,
        endsAt: startedAt + HOUR,
        async openSite(siteId): Promise<SiteSession> {
          r.opened.push(`${n}:${siteId}`);
          if (r.openFails) throw r.openFails;
          const s = site([]);
          const readChanges = async (dr: { driveId: string }, c?: string) => {
            const fail = r.readFails;
            r.readFails = null;
            if (fail) throw fail;
            return s.readChanges(dr, c);
          };
          return { siteId, driveIds: s.driveIds, readChanges, batchRead: (dr, ids) => s.batchRead(dr, ids), batchCheck: (dr, ids) => s.batchCheck(dr, ids) };
        },
      };
    },
    chosenOptIn: async (siteId) => r.chosen.get(siteId) ?? null,
    now: () => r.clock.now,
  };
  r.cycles = new SiteCycles(d);
  return r;
}

describe('the sync cycle', () => {
  it('is shared by every worker while it lasts past the work, and one starts for workers that ask together', async () => {
    const r = cycleRig();
    const [a, b] = await Promise.all([r.cycles.open(SITE, 4, T0 + 600_000), r.cycles.open(SITE, 4, T0 + 600_000)]);
    expect(r.started).toBe(1);
    expect([a.siteId, a.optInNumber, b.optInNumber]).toEqual([SITE, 4, 4]);
    r.clock.now += 40 * 60_000;
    await r.cycles.open(SITE, 4, r.clock.now + 10 * 60_000);
    expect(r.started).toBe(1);
  });

  it('starts again, running the tripwire again, when the current one would end before the work', async () => {
    const r = cycleRig();
    await r.cycles.open(SITE, 4, T0 + 600_000);
    r.clock.now += 55 * 60_000;
    await r.cycles.open(SITE, 4, r.clock.now + 9 * 60_000);
    expect(r.started).toBe(2);
    expect(r.opened).toEqual([`1:${SITE}`, `2:${SITE}`]);
  });

  it('that couldn\'t start isn\'t tried again until CYCLE_RETRY_MS has passed', async () => {
    const r = cycleRig();
    r.startFails = new SiteRefused('alerts-not-live', 'the Entra rule has not fired');
    await expect(r.cycles.open(SITE, 4, T0 + 600_000)).rejects.toMatchObject({ reason: 'alerts-not-live' });
    r.clock.now += CYCLE_RETRY_MS - 1;
    await expect(r.cycles.open(SITE, 4, r.clock.now + 600_000)).rejects.toMatchObject({ reason: 'alerts-not-live' });
    expect(r.started).toBe(1);
    r.startFails = null;
    r.clock.now += 1;
    await r.cycles.open(SITE, 4, r.clock.now + 600_000);
    expect(r.started).toBe(2);
  });

  it('opens no site that isn\'t chosen, or is chosen under another number', async () => {
    const r = cycleRig();
    await expect(r.cycles.open(SITE, 5, T0 + 600_000)).rejects.toMatchObject({ reason: 'opt-in-mismatch' });
    r.chosen.clear();
    await expect(r.cycles.open(SITE, 4, T0 + 600_000)).rejects.toMatchObject({ reason: 'site-not-chosen' });
    expect(r.opened).toEqual([]);
  });

  it('is dropped after a refusal about the cycle, and kept after one about a site', async () => {
    const r = cycleRig();
    r.openFails = new SiteRefused('site-not-granted', 'not granted');
    await expect(r.cycles.open(SITE, 4, T0 + 600_000)).rejects.toMatchObject({ reason: 'site-not-granted' });
    r.openFails = null;
    const session = await r.cycles.open(SITE, 4, T0 + 600_000);
    expect(r.started).toBe(1);

    r.openFails = new SiteRefused('label-proof-missing', 'a label was blocked');
    await expect(r.cycles.open(SITE, 4, T0 + 600_000)).rejects.toMatchObject({ reason: 'label-proof-missing' });
    r.openFails = null;
    await r.cycles.open(SITE, 4, T0 + 600_000);
    expect(r.started).toBe(2);

    // An operation's refusal judges the same way: one about the drive keeps the cycle, one about the cycle drops it.
    r.readFails = new SiteRefused('drive-refused', 'not the site\'s own');
    await expect(session.readChanges({ driveId: 'drive-a' })).rejects.toMatchObject({ reason: 'drive-refused' });
    await r.cycles.open(SITE, 4, T0 + 600_000);
    expect(r.started).toBe(2);
    const current = await r.cycles.open(SITE, 4, T0 + 600_000);
    r.readFails = new SiteRefused('tripped', 'the tripwire opened something');
    await expect(current.readChanges({ driveId: 'drive-a' })).rejects.toMatchObject({ reason: 'tripped' });
    await r.cycles.open(SITE, 4, T0 + 600_000);
    expect(r.started).toBe(3);
  });
});

describe('ended chosen sites', () => {
  it('are named to the index with the ended grants', async () => {
    const calls: Call[] = [];
    const d = deps(calls, async () => site([]), { endedOwners: async () => ['0b0e5a1c-0000-4000-8000-00000000000a'], endedSites: async () => [SITE] });
    const hooks: LoopHooks = { sleep: async () => undefined, random: () => 0.5 };
    await new SyncLoop(d, 1, hooks, newLoopState()).once();
    const due = calls.find((c) => c.call === 'due')!;
    expect(due.body.endedGrants).toEqual([{ kind: 'mailbox', owner: '0b0e5a1c-0000-4000-8000-00000000000a' }, { kind: 'site', site: SITE }]);
  });

  it('are none while chosen sites are off', async () => {
    const before = process.env.MCP_SITE_INDEX_ENABLED;
    delete process.env.MCP_SITE_INDEX_ENABLED;
    try {
      expect(await endedChosenSites()).toEqual([]);
    } finally {
      if (before !== undefined) process.env.MCP_SITE_INDEX_ENABLED = before;
    }
  });
});
