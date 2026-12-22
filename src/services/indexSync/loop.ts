/**
 * The sync loop (docs/index-sync.md): asks the index writer what is due and
 * works what it is handed, one partition at a time per worker.
 *
 * It runs only in the sync copy, which has no address and answers nobody, so
 * nothing it does can slow anyone's own request. Each replica runs
 * MCP_INDEX_SYNC_WORKERS workers. The index holds each partition it hands out
 * for one caller at a time, so workers and replicas never share one, and the
 * grant's own lease keeps any two from reading one mailbox at once even if a
 * hold were to overlap (changeFeed/grantLease.ts).
 *
 * The firm-wide switch and the loop setting are read before every ask and
 * every step of a work. While either says stop, workers read nothing and
 * call nothing; they look again every few seconds. Stopping the loop ends a
 * work at its next step too, so nothing more is read or sent once stop() is
 * called.
 *
 * Before each ask the loop sends the policy revision as a call of its own
 * when it has risen past the last one the index acknowledged. It remembers
 * that one in memory only, so after a restart the first ask sends it again.
 * `due` and every call under a work carry the revision as well, so a
 * revision the index didn't acknowledge still reaches it there, and the loop
 * asks anyway.
 */

import { getPolicyRevision } from '../changeFeed/policyRevision.js';
import { endedGrantOwners, noteGrantSyncSucceeded, recordIndexStop } from '../indexGrants/grantStore.js';
import { openGrantForSync } from '../indexGrants/grantUse.js';
import { tableCheckAskQueue, sendCheckAsks } from './checkNow.js';
import { endedChosenSites, SiteCycles } from './sites.js';
import { claimFullWalk, readSwitch } from './control.js';
import { syncLoopEnabled, type SyncLoopSettings } from './config.js';
import { newTagState, readSyncTagList, type TagState } from './tags.js';
import { processWork, type SyncDeps, type WorkResult } from './work.js';
import { httpsWriterTransport, RETRY_AFTER_MAX_MS, retryAfterMs, WRITER_LIMITS, WriterClient, type PartitionRef } from './writer.js';

/** How long a worker waits when nothing is due, give or take a fifth. */
export const IDLE_WAIT_MS = 60_000;
/** How long a worker waits while the loop is switched off. */
export const SWITCHED_OFF_WAIT_MS = 10_000;
/** Backoff after the index couldn't answer, doubling to the cap. */
export const UNAVAILABLE_WAIT_MS = 15_000;
export const UNAVAILABLE_WAIT_MAX_MS = 5 * 60_000;
/** The list of ended grants is read again after this long. */
export const ENDED_REFRESH_MS = 10 * 60_000;

/**
 * What one ask leaves the worker to do: wait this many milliseconds, or back
 * off, for at least `backOffMs` when the index named a wait (writer.ts bounds it).
 */
export type NextAsk = number | { backOffMs: number };

export interface LoopHooks {
  /** Waits `ms`, or less when the loop is stopped. */
  sleep(ms: number, stopped: () => boolean): Promise<void>;
  /** A number in [0, 1), for spreading waits. */
  random(): number;
  /** Told about each work as it ends. For tests and logs. */
  onWork?(result: WorkResult, partition: PartitionRef): void;
}

const realHooks: LoopHooks = {
  async sleep(ms, stopped) {
    const until = Date.now() + ms;
    while (!stopped() && Date.now() < until) await new Promise((r) => setTimeout(r, Math.min(1000, until - Date.now())));
  },
  random: Math.random,
};

/** What the loop remembers across asks and works in this process. */
export interface LoopState extends TagState {
  /** The highest policy revision the index acknowledged from this process, or null before the first. */
  revisionAcked: number | null;
  /** The policy_revision call one worker has out, which the others wait on rather than sending their own. */
  revisionSending: { revision: number; done: Promise<unknown> } | null;
}

export function newLoopState(): LoopState {
  return { ...newTagState(), revisionAcked: null, revisionSending: null };
}

export class SyncLoop {
  private stopped = false;
  private running: Promise<void>[] = [];
  private ended: { at: number; list: PartitionRef[] } | null = null;
  /**
   * `state` is what the loop remembers across works, the tag list and the
   * acknowledged revision, in memory only. A test that builds a loop per step
   * hands the same one to each.
   */
  constructor(
    private readonly deps: SyncDeps,
    private readonly workers: number,
    private readonly hooks: LoopHooks = realHooks,
    private readonly state: LoopState = newLoopState(),
  ) {}

  start(): void {
    if (this.running.length > 0) return;
    this.stopped = false;
    for (let i = 0; i < this.workers; i++) this.running.push(this.worker());
  }

  /** Stop asking for work and wait for every worker to finish its step. */
  async stop(): Promise<void> {
    this.stopped = true;
    await Promise.all(this.running);
    this.running = [];
  }

  private async endedGrants(): Promise<PartitionRef[] | null> {
    const now = this.deps.now();
    if (this.ended && now - this.ended.at < ENDED_REFRESH_MS) return this.ended.list;
    try {
      const owners = await this.deps.endedOwners();
      const sites = this.deps.endedSites ? await this.deps.endedSites() : [];
      const all: PartitionRef[] = [
        ...owners.map((owner): PartitionRef => ({ kind: 'mailbox', owner })),
        ...sites.map((site): PartitionRef => ({ kind: 'site', site })),
      ];
      if (all.length > WRITER_LIMITS.endedGrants) console.warn(`[indexSync] ${all.length} ended grants; sending the first ${WRITER_LIMITS.endedGrants}`);
      const list = all.slice(0, WRITER_LIMITS.endedGrants);
      this.ended = { at: now, list };
      return list;
    } catch {
      // Without the list the index would count ended grants as stale; don't ask until it can be read.
      return null;
    }
  }

  /** The setting and the switch allow an ask, and the loop wasn't stopped while the switch was read. */
  private async mayAsk(): Promise<boolean> {
    if (this.stopped || !this.deps.enabled()) return false;
    const state = await this.deps.readSwitch();
    return !this.stopped && state === 'running';
  }

  /** One ask and, if work came back, the work. Returns how long to wait before the next ask. */
  async once(): Promise<NextAsk> {
    if (!(await this.mayAsk())) return SWITCHED_OFF_WAIT_MS;
    // Other systems' asks to check now go first, so the due below can hand their items out.
    if (this.deps.checkAsks && (await sendCheckAsks(this.deps.checkAsks, this.deps.writer, () => this.stopped)) > 0) {
      if (!(await this.mayAsk())) return SWITCHED_OFF_WAIT_MS;
    }
    const ended = await this.endedGrants();
    if (!ended) return UNAVAILABLE_WAIT_MS;
    let revision: number;
    try {
      revision = await this.deps.policyRevision();
    } catch {
      return UNAVAILABLE_WAIT_MS;
    }
    // Checked again just before the calls: reading the lists above takes time.
    if (!(await this.mayAsk())) return SWITCHED_OFF_WAIT_MS;
    // A stop or the switch can land while the revision is with the writer: look again before asking.
    if ((await this.sendRevision(revision)) && !(await this.mayAsk())) return SWITCHED_OFF_WAIT_MS;
    const due = await this.deps.writer.due(revision, ended);
    if (!due.ok) return { backOffMs: retryAfterMs(due) ?? 0 };
    if (!due.result.work) return IDLE_WAIT_MS;
    const work = due.result.work;
    // A wait inside a work ends early when the loop stops, and says so, so the work ends rather than going on.
    const deps: SyncDeps = {
      ...this.deps,
      stopped: () => this.stopped,
      sleep: async (ms) => {
        await this.hooks.sleep(ms, () => this.stopped);
        return !this.stopped;
      },
    };
    const result = await processWork(work, deps, this.state);
    this.hooks.onWork?.(result, work.partition);
    if (result.outcome !== 'done') console.log(`[indexSync] work ${result.outcome}: ${'why' in result ? result.why : ''}`);
    // The index was busy or named a wait part way through: don't ask for the next work at once.
    if (result.outcome === 'dropped' && result.backOffMs !== undefined) return { backOffMs: result.backOffMs };
    return 0;
  }

  /**
   * Send the revision when it rose past the last one the index acknowledged. Due carries it whatever comes of this.
   * Says whether a call went out or was waited on, so the caller knows time passed since the switch was read.
   *
   * Workers share the acknowledged revision, so only one sends at a time: a worker that finds a call out for this
   * revision or a higher one waits for it instead of sending the same one again. A call that was refused or went
   * unanswered is sent again before the next ask, as when one worker runs.
   */
  private async sendRevision(revision: number): Promise<boolean> {
    let waited = false;
    for (let out = this.state.revisionSending; out; out = this.state.revisionSending) {
      await out.done.catch(() => undefined);
      waited = true;
      if (out.revision >= revision) return true;
    }
    const acked = this.state.revisionAcked;
    if (acked !== null && revision <= acked) return waited;
    const done = this.deps.writer.policyRevision(revision);
    const out = { revision, done };
    this.state.revisionSending = out;
    let sent: Awaited<typeof done>;
    try {
      sent = await done;
    } finally {
      if (this.state.revisionSending === out) this.state.revisionSending = null;
    }
    if (!sent.ok) {
      console.warn(`[indexSync] policy_revision ${'refusal' in sent ? `refused: ${sent.refusal.code}` : 'unavailable'}; due carries it`);
      return true;
    }
    // The answer names the highest the index has been sent, at least this one (the writer reads a lower one as
    // unavailable), and never lowers what's remembered.
    this.state.revisionAcked = Math.max(this.state.revisionAcked ?? 0, sent.result.revision);
    return true;
  }

  private async worker(): Promise<void> {
    let backoff = UNAVAILABLE_WAIT_MS;
    while (!this.stopped) {
      let next: NextAsk;
      try {
        next = await this.once();
      } catch (err) {
        console.error('[indexSync] a step failed:', err instanceof Error ? err.name : 'error');
        next = { backOffMs: 0 };
      }
      let wait: number;
      if (typeof next === 'number') {
        wait = Math.round(next * (0.8 + 0.4 * this.hooks.random()));
        backoff = UNAVAILABLE_WAIT_MS;
      } else {
        // Never sooner than the index asked. Spread above its wait, so workers it turned away together
        // don't all come back on the same second, and never past the bound.
        const r = this.hooks.random();
        const spread = Math.max(backoff * (0.8 + 0.4 * r), next.backOffMs * (1 + 0.2 * r));
        wait = Math.round(Math.max(next.backOffMs, Math.min(RETRY_AFTER_MAX_MS, spread)));
        backoff = Math.min(backoff * 2, UNAVAILABLE_WAIT_MAX_MS);
      }
      if (wait > 0) await this.hooks.sleep(wait, () => this.stopped);
    }
  }
}

/** The loop with this server's own storage, grants, chosen sites and Graph behind it. */
export function productionDeps(settings: SyncLoopSettings): SyncDeps {
  const sites = new SiteCycles();
  return {
    writer: new WriterClient(httpsWriterTransport(settings.writer)),
    openGrant: (ownerId, optInNumber) => openGrantForSync({ ownerId, optInNumber }),
    openSite: (siteId, optInNumber, until) => sites.open(siteId, optInNumber, until),
    endedSites: () => endedChosenSites(),
    noteSucceeded: (ownerId, grantId) => noteGrantSyncSucceeded(undefined, ownerId, grantId),
    recordIndexStop: async (ownerId, recordNumber) => {
      await recordIndexStop(undefined, ownerId, recordNumber);
    },
    policyRevision: () => getPolicyRevision(),
    endedOwners: () => endedGrantOwners(),
    readSwitch: () => readSwitch(),
    claimFullWalk: (scope) => claimFullWalk(scope),
    readTags: () => readSyncTagList(),
    enabled: () => syncLoopEnabled(),
    checkAsks: tableCheckAskQueue(),
    now: () => Date.now(),
    // The loop replaces these two with ones that follow its own stop.
    sleep: (ms) => new Promise((r) => setTimeout(() => r(true), ms)),
    stopped: () => false,
  };
}
