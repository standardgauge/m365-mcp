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
 * call nothing; they look again every few seconds.
 */

import { getPolicyRevision } from '../changeFeed/policyRevision.js';
import { endedGrantOwners, noteGrantSyncSucceeded, recordIndexStop } from '../indexGrants/grantStore.js';
import { openGrantForSync } from '../indexGrants/grantUse.js';
import { claimFullWalk, readSwitch } from './control.js';
import { syncLoopEnabled, type SyncLoopSettings } from './config.js';
import { newTagState, readSyncTagList, type TagState } from './tags.js';
import { processWork, type SyncDeps, type WorkResult } from './work.js';
import { httpsWriterTransport, WRITER_LIMITS, WriterClient, type PartitionRef } from './writer.js';

/** How long a worker waits when nothing is due, give or take a fifth. */
export const IDLE_WAIT_MS = 60_000;
/** How long a worker waits while the loop is switched off. */
export const SWITCHED_OFF_WAIT_MS = 10_000;
/** Backoff after the index couldn't answer, doubling to the cap. */
export const UNAVAILABLE_WAIT_MS = 15_000;
export const UNAVAILABLE_WAIT_MAX_MS = 5 * 60_000;
/** The list of ended grants is read again after this long. */
export const ENDED_REFRESH_MS = 10 * 60_000;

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

export class SyncLoop {
  private stopped = false;
  private running: Promise<void>[] = [];
  private ended: { at: number; list: PartitionRef[] } | null = null;
  private readonly tagState: TagState = newTagState();

  constructor(private readonly deps: SyncDeps, private readonly workers: number, private readonly hooks: LoopHooks = realHooks) {}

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
      if (owners.length > WRITER_LIMITS.endedGrants) console.warn(`[indexSync] ${owners.length} ended grants; sending the first ${WRITER_LIMITS.endedGrants}`);
      const list: PartitionRef[] = owners.slice(0, WRITER_LIMITS.endedGrants).map((owner) => ({ kind: 'mailbox', owner }));
      this.ended = { at: now, list };
      return list;
    } catch {
      // Without the list the index would count ended grants as stale; don't ask until it can be read.
      return null;
    }
  }

  /** One ask and, if work came back, the work. Returns how long to wait before the next ask. */
  async once(): Promise<number> {
    if (!this.deps.enabled() || (await this.deps.readSwitch()) !== 'running') return SWITCHED_OFF_WAIT_MS;
    const ended = await this.endedGrants();
    if (!ended) return UNAVAILABLE_WAIT_MS;
    let revision: number;
    try {
      revision = await this.deps.policyRevision();
    } catch {
      return UNAVAILABLE_WAIT_MS;
    }
    // Checked again just before the call: reading the lists above takes time.
    if (!this.deps.enabled() || (await this.deps.readSwitch()) !== 'running') return SWITCHED_OFF_WAIT_MS;
    const due = await this.deps.writer.due(revision, ended);
    if (!due.ok) return -1;
    if (!due.result.work) return IDLE_WAIT_MS;
    const work = due.result.work;
    const result = await processWork(work, this.deps, this.tagState);
    this.hooks.onWork?.(result, work.partition);
    if (result.outcome !== 'done') console.log(`[indexSync] work ${result.outcome}: ${'why' in result ? result.why : ''}`);
    return 0;
  }

  private async worker(): Promise<void> {
    let backoff = UNAVAILABLE_WAIT_MS;
    while (!this.stopped) {
      let wait: number;
      try {
        wait = await this.once();
      } catch (err) {
        console.error('[indexSync] a step failed:', err instanceof Error ? err.name : 'error');
        wait = -1;
      }
      if (wait < 0) {
        wait = backoff;
        backoff = Math.min(backoff * 2, UNAVAILABLE_WAIT_MAX_MS);
      } else {
        backoff = UNAVAILABLE_WAIT_MS;
      }
      if (wait > 0) await this.hooks.sleep(Math.round(wait * (0.8 + 0.4 * this.hooks.random())), () => this.stopped);
    }
  }
}

/** The loop with this server's own storage, grants and Graph behind it. */
export function productionDeps(settings: SyncLoopSettings): SyncDeps {
  return {
    writer: new WriterClient(httpsWriterTransport(settings.writer)),
    openGrant: (ownerId, optInNumber) => openGrantForSync({ ownerId, optInNumber }),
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
    now: () => Date.now(),
  };
}
