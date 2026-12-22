/**
 * Sending other systems' asks to check items now (docs/index-changes.md,
 * "check"; docs/index-sync.md, "Checking now").
 *
 * The webhook keeps each ask in `IndexCheckAsks` (indexChanges/checkAsks.ts),
 * already split into check_now calls: one partition, and up to 200 items or
 * none for the whole partition. At the start of each step, before it asks
 * what is due, the loop sends the waiting ones:
 *
 *  - no live grant for the partition: nothing is sent, and the ask is
 *    settled `skipped`;
 *  - the index takes it: `marked`, with the count it answered;
 *  - refused for good: `dropped`;
 *  - refused as try again, or no usable answer: it stays waiting and is sent
 *    again, the same request, at the start of the next step.
 *
 * Every worker of every replica reads the same table, so each ask is claimed
 * before anything is done with it, and only the sender holding the claim
 * sends and settles it (checkAsks.ts, claimCheckAsk). A worker that loses
 * the claim leaves the ask alone. A claim left by a sender that died goes
 * stale and the ask is taken over.
 *
 * Only while the webhook is on in the sync copy too: its own
 * MCP_INDEX_CHANGES_ENABLED, with index grants, read before the table and
 * again before each ask. Off, the table isn't read, no ask is settled and
 * nothing is sent; asks already waiting stay waiting.
 *
 * check_now hides and removes nothing. The items it marks come back in a
 * later due's list to check, and a refused item leaves the index only as a
 * `removed` check result under that work's lease, as for any check.
 */

import { grantTenant } from '../indexGrants/config.js';
import { describeGrant, grantExpiresAtMs } from '../indexGrants/grantStore.js';
import { coveringStop, readStops } from '../indexGrants/stopRecord.js';
import { listChosenSites, siteExpired } from '../indexConsole/chosenSites.js';
import { claimCheckAsk, newAskClaimToken, releaseCheckAsk, settleCheckAsk, waitingCheckAsks, type AskSettlement } from '../indexChanges/checkAsks.js';
import { indexChangesEnabled } from '../indexChanges/config.js';
import type { ItemRef, PartitionRef, WriterClient } from './writer.js';

/** Most asks sent in one step, so a burst of them can't starve the step's own work. */
export const ASKS_PER_STEP = 20;
/** With nothing waiting at the last look, the table is read again after this long. */
export const ASK_POLL_MS = 30_000;

export interface PendingAsk {
  partition: PartitionRef;
  items: ItemRef[] | null;
  /**
   * Take the ask for this sender. True when it alone may now send and settle
   * it; false when another sender has it or it was settled since it was read,
   * and nothing is to be done with it. Never throws: unknown is false.
   */
  claim(): Promise<boolean>;
  /** Record what happened, only while this sender holds the claim, and let it go. Never throws to the caller. */
  settle(outcome: AskSettlement): Promise<void>;
  /** Let the claim go without sending or counting a try. Never throws to the caller. */
  release(): Promise<void>;
}

export interface CheckAskQueue {
  /** True while the webhook is on here. Read before the table and before each ask, never cached. */
  enabled(): boolean;
  /** The asks waiting to be sent, oldest first. Throws when they can't be read. */
  waiting(): Promise<PendingAsk[]>;
  /** True when this server holds a live grant for the partition: a mailbox's grant, or a chosen site's. */
  liveGrant(partition: PartitionRef): Promise<boolean>;
}

/**
 * Send what is waiting, once each, and answer how many asks were taken up.
 * An ask another sender claimed first is not sent here and not counted.
 * Never throws: an ask that can't be sent or settled waits for the next step.
 */
export async function sendCheckAsks(queue: CheckAskQueue, writer: WriterClient, stopped: () => boolean): Promise<number> {
  if (!queue.enabled()) return 0;
  let asks: PendingAsk[];
  try {
    asks = await queue.waiting();
  } catch (err) {
    console.warn('[indexSync] asks to check now could not be read:', err instanceof Error ? err.name : 'error');
    return 0;
  }
  let taken = 0;
  for (const ask of asks.slice(0, ASKS_PER_STEP)) {
    // Switched off part way through: what is left stays waiting, unread by the index.
    if (stopped() || !queue.enabled()) return taken;
    // Claimed before the grant is read, so a skip is settled by its one sender too.
    if (!(await ask.claim())) continue;
    taken++;
    let live: boolean;
    try {
      live = await queue.liveGrant(ask.partition);
    } catch {
      // Unknown: send nothing, and look again next step.
      await ask.release();
      continue;
    }
    if (!live) {
      await ask.settle({ state: 'skipped' });
      continue;
    }
    const outcome = await writer.checkNow(ask.partition, ask.items);
    if (outcome.ok) await ask.settle({ state: 'marked', marked: outcome.result.marked });
    else if ('refusal' in outcome && outcome.refusal.kind === 'refused') await ask.settle({ state: 'dropped', code: outcome.refusal.code });
    else await ask.settle({ state: 'waiting', code: 'refusal' in outcome ? outcome.refusal.code : 'unavailable' });
  }
  return taken;
}

/** A mailbox grant that hasn't run out or been stopped here, or a chosen site that hasn't run out. */
export async function hasLiveGrant(partition: PartitionRef, now: number = Date.now()): Promise<boolean> {
  const tenantId = grantTenant();
  if (partition.kind === 'site') {
    return (await listChosenSites(tenantId)).some((s) => s.siteId === partition.site && !siteExpired(s, now));
  }
  const grant = await describeGrant(tenantId, partition.owner);
  if (!grant) return false;
  const expiry = grantExpiresAtMs(grant);
  if (expiry !== null && now >= expiry) return false;
  return coveringStop(await readStops(tenantId, partition.owner), grant.optInNumber) === null;
}

/**
 * The queue over `IndexCheckAsks`. The table is read at most every
 * ASK_POLL_MS while it has been empty, and at every step while asks are
 * waiting, so an ask refused as try again goes again in the next step.
 * `enabled` is the webhook's own setting in this copy unless a test says otherwise.
 */
export function tableCheckAskQueue(now: () => number = Date.now, enabled: () => boolean = () => indexChangesEnabled()): CheckAskQueue {
  let nextLook = 0;
  return {
    enabled,
    async waiting() {
      if (!enabled() || now() < nextLook) return [];
      const tenantId = grantTenant();
      let rows: Awaited<ReturnType<typeof waitingCheckAsks>>;
      try {
        rows = await waitingCheckAsks(tenantId, ASKS_PER_STEP, now());
      } catch (err) {
        // No table yet: an install whose template predates the webhook, which can't have asks.
        if ((err as { statusCode?: number } | null)?.statusCode !== 404) throw err;
        rows = [];
      }
      nextLook = rows.length === 0 ? now() + ASK_POLL_MS : 0;
      return rows.map((row) => {
        const token = newAskClaimToken();
        return {
          partition: row.partition,
          items: row.items,
          claim: async () => {
            try {
              return await claimCheckAsk(tenantId, row, token, now());
            } catch (err) {
              console.warn('[indexSync] an ask to check now could not be claimed:', err instanceof Error ? err.name : 'error');
              return false;
            }
          },
          settle: async (outcome: AskSettlement) => {
            try {
              // False when the claim was taken over: the sender that holds it now settles it.
              await settleCheckAsk(tenantId, row.askId, token, outcome);
            } catch (err) {
              console.warn('[indexSync] an ask to check now could not be settled:', err instanceof Error ? err.name : 'error');
            }
          },
          release: async () => {
            try {
              await releaseCheckAsk(tenantId, row.askId, token);
            } catch {
              // Left claimed: it goes stale and is taken up then.
            }
          },
        };
      });
    },
    liveGrant: (partition) => hasLiveGrant(partition),
  };
}
