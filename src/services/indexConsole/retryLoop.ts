import { indexGrantsEnabled } from '../indexGrants/config.js';
import { setIndexEnrolment } from '../meaningSearch.js';
import { consoleEnrolment } from './enrolment.js';
import { retryWaiting, RETRY_INTERVAL_MS } from './requests.js';

/**
 * Started once in the copy that answers people, when its console routes load.
 *
 * It does two things: search reads enrolment from the console's own records
 * (enrolment.ts), and every minute each clear still waiting for the index is
 * sent again (requests.ts). With grants off, enrolment answers nothing and
 * the minute's tick returns before touching storage, so nothing changes.
 */

let timer: ReturnType<typeof setInterval> | null = null;
let running = false;

export async function tick(): Promise<void> {
  if (!indexGrantsEnabled() || running) return;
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
  if (timer) return;
  timer = setInterval(() => void tick(), RETRY_INTERVAL_MS);
  // Never what keeps the process alive.
  timer.unref?.();
}

/** Test hook. */
export function stopIndexConsoleForTests(): void {
  if (timer) clearInterval(timer);
  timer = null;
}
