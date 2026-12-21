import { indexGrantsEnabled } from '../indexGrants/config.js';
import { endEveryGrantWhileOff } from '../indexGrants/grantStore.js';
import { removeEveryChosenSiteWhileOff } from './chosenSites.js';
import { setIndexEnrolment } from '../meaningSearch.js';
import { consoleEnrolment } from './enrolment.js';
import { retryWaiting, RETRY_INTERVAL_MS } from './requests.js';

/**
 * Started once in the copy that answers people, when its console routes load.
 *
 * With grants on, it does two things: search reads enrolment from the
 * console's own records (enrolment.ts), and every minute each clear still
 * waiting for the index is sent again (requests.ts).
 *
 * With grants off, enrolment answers nothing, and turning the feature off
 * ends every grant and removes every chosen site (threat review C8; C10, no
 * grants while off): at start, and every minute until it has once succeeded,
 * the tick ends any grant and site it finds. A deployment that never turned
 * the feature on has no tables, so nothing is created or written.
 */

export const OFF_ALERT_MARKER = 'ALERT grants not ended with the feature off';

let timer: ReturnType<typeof setInterval> | null = null;
let running = false;
let offSwept = false;

async function sweepWhileOff(): Promise<void> {
  try {
    const grants = await endEveryGrantWhileOff();
    const sites = await removeEveryChosenSiteWhileOff();
    offSwept = true;
    if (grants || sites) console.warn(`[indexConsole] index grants are off: ended ${grants} grants and removed ${sites} chosen sites`);
  } catch (err) {
    console.error(`[indexConsole] ${OFF_ALERT_MARKER}, trying again in a minute:`, err instanceof Error ? err.message : String(err));
  }
}

export async function tick(): Promise<void> {
  if (running) return;
  if (!indexGrantsEnabled()) {
    if (offSwept) return;
    running = true;
    try {
      await sweepWhileOff();
    } finally {
      running = false;
    }
    return;
  }
  // On again: the next time it is turned off, sweep again.
  offSwept = false;
  running = true;
  try {
    await retryWaiting();
  } catch (err) {
    console.error('[indexConsole] retry round failed:', err instanceof Error ? err.message : String(err));
  } finally {
    running = false;
  }
}

export function startIndexConsole(): void {
  setIndexEnrolment(consoleEnrolment);
  if (!indexGrantsEnabled()) void tick();
  if (timer) return;
  timer = setInterval(() => void tick(), RETRY_INTERVAL_MS);
  // Never what keeps the process alive.
  timer.unref?.();
}

/** Test hook. */
export function stopIndexConsoleForTests(): void {
  if (timer) clearInterval(timer);
  timer = null;
  offSwept = false;
}
