/**
 * Chosen sites for the sync loop (docs/index-sync.md, "A chosen site's work").
 *
 * The loop reads a chosen site only inside a sync cycle (siteIndex/siteUse.ts):
 * chosen sites on, the sync copy without a session store key, the tripwire
 * never opened and passing now, both permission alert rules live, and label
 * support proved while any label is blocked. Every worker shares one cycle.
 * A work takes the current cycle only when it lasts past the work's own
 * deadline, so a cycle never ends part way through a work; otherwise a new one
 * starts, which runs the tripwire again. A cycle that couldn't start isn't
 * tried again for CYCLE_RETRY_MS: the tripwire and the alert checks are Graph
 * and Resource Manager calls, and a refusal there is an administrator's to fix,
 * not something the next work would see differently.
 *
 * Before the site is opened its chosen row has to carry the opt-in number the
 * index named, as a grant's does. The cycle then checks the site is chosen
 * under that number, within its lifetime, on the allow-list and granted, and
 * checks all of it again before every operation (siteUse.ts), so a renewal
 * while the work runs refuses its next read as `opt-in-mismatch`. A refusal that is about the cycle rather than
 * one site (the chosen-sites switch, the copy, the tripwire, the label proof, the cycle's
 * age) drops the cycle, so the next work starts a new one. An administrator's
 * suspend refuses every open and operation as `suspended` and keeps the cycle,
 * since each of them reads the switch again; a cycle that couldn't start
 * because of it is tried again at the next work rather than after
 * CYCLE_RETRY_MS, so Resume brings sync back at once.
 */

import { activeChosenSite, expiredChosenSites } from '../siteIndex/chosenSites.js';
import { siteIndexEnabled, SiteRefused, type SiteRefusal } from '../siteIndex/config.js';
import { startSiteCycle, type SiteCycle, type SiteSession } from '../siteIndex/siteUse.js';
import type { SiteWorkSession } from './work.js';

/** How long after a cycle couldn't start the loop waits before it tries to start one again. */
export const CYCLE_RETRY_MS = 5 * 60_000;

/** Refusals about one site or one read. Any other refusal is about the cycle, which is dropped. */
const SITE_REFUSALS: ReadonlySet<SiteRefusal> = new Set<SiteRefusal>([
  'site-not-chosen',
  'opt-in-mismatch',
  'suspended',
  'held',
  'site-not-granted',
  'site-not-allowed',
  'drive-refused',
  'path-refused',
  'record-unavailable',
  'audit-unavailable',
]);

export interface SiteCyclesDeps {
  startCycle(): Promise<SiteCycle>;
  /** The opt-in number the site is chosen under while it is chosen and within its lifetime, or null. */
  chosenOptIn(siteId: string, now: number): Promise<number | null>;
  now(): number;
}

/** This server's own cycle and chosen list, on `now`. */
export function productionSiteDeps(now: () => number = Date.now): SiteCyclesDeps {
  return {
    startCycle: () => startSiteCycle({ now }),
    chosenOptIn: async (siteId, at) => (await activeChosenSite(siteId, at))?.optInNumber ?? null,
    now,
  };
}

export class SiteCycles {
  private current: Promise<SiteCycle> | null = null;
  private failed: { err: unknown; until: number } | null = null;

  constructor(private readonly deps: SiteCyclesDeps = productionSiteDeps()) {}

  /** A cycle that lasts past `until`: the current one, or a new one. Throws what starting one threw. */
  private async cycle(until: number): Promise<SiteCycle> {
    for (let fresh = false; ; ) {
      const pending = this.current;
      if (pending) {
        let cycle: SiteCycle;
        try {
          cycle = await pending;
        } catch (err) {
          if (this.current === pending) this.current = null;
          throw err;
        }
        if (cycle.endsAt > until) return cycle;
        if (this.current === pending) this.current = null;
        // A cycle just started that doesn't reach the deadline never will: don't start another at once.
        if (fresh) throw new SiteRefused('cycle-ended', 'a new cycle would end before the work does');
        continue;
      }
      if (this.failed && this.deps.now() < this.failed.until) throw this.failed.err;
      this.failed = null;
      const started = this.deps.startCycle().catch((err: unknown) => {
        // Suspended costs one storage read to check again, and Resume should bring sync back at once.
        if (!(err instanceof SiteRefused && err.reason === 'suspended')) this.failed = { err, until: this.deps.now() + CYCLE_RETRY_MS };
        throw err;
      });
      this.current = started;
      fresh = true;
    }
  }

  /** Forget the cycle after a refusal about the cycle itself, so the next work starts a new one. */
  private judge(err: unknown, cycle: Promise<SiteCycle> | null): void {
    if (err instanceof SiteRefused && !SITE_REFUSALS.has(err.reason) && this.current === cycle) this.current = null;
  }

  /**
   * Open a chosen site for one work. Throws SiteRefused, without reading the
   * site, when no cycle can run, when the site isn't chosen under the number
   * the index named, or when the cycle refuses the site.
   */
  async open(siteId: string, optInNumber: number, until: number): Promise<SiteWorkSession> {
    const cycle = await this.cycle(until);
    const held = this.current;
    const chosen = await this.deps.chosenOptIn(siteId, this.deps.now());
    if (chosen === null) throw new SiteRefused('site-not-chosen', 'the site is not chosen, or its lifetime has run out');
    if (chosen !== optInNumber) throw new SiteRefused('opt-in-mismatch', 'the site is chosen under another opt-in number');
    let session: SiteSession;
    try {
      session = await cycle.openSite(siteId, optInNumber);
    } catch (err) {
      this.judge(err, held);
      throw err;
    }
    const watch = async <T>(op: () => Promise<T>): Promise<T> => {
      try {
        return await op();
      } catch (err) {
        this.judge(err, held);
        throw err;
      }
    };
    return {
      siteId: session.siteId,
      optInNumber: chosen,
      driveIds: session.driveIds,
      readChanges: (drive, cursor, pageSize) => watch(() => session.readChanges(drive, cursor, pageSize)),
      batchRead: (drive, ids) => watch(() => session.batchRead(drive, ids)),
      batchCheck: (drive, ids) => watch(() => session.batchCheck(drive, ids)),
    };
  }
}

/**
 * The chosen sites whose lifetime has run out, for the index's list of ended
 * grants. None while chosen sites are off on this copy, or index grants are
 * off with them. Throws when the chosen list can't be read, so the loop doesn't
 * ask with a short list.
 */
export async function endedChosenSites(now: number = Date.now()): Promise<string[]> {
  if (!siteIndexEnabled()) return [];
  try {
    return await expiredChosenSites(now);
  } catch (err) {
    if (err instanceof SiteRefused && err.reason === 'disabled') return [];
    throw err;
  }
}
