import { grantTenant, indexGrantsEnabled } from '../indexGrants/config.js';
import { sweepNonces } from '../indexChanges/auth.js';
import { alertStaleAsks } from '../indexChanges/checkAsks.js';
import { indexChangesEnabled } from '../indexChanges/config.js';
import { listSystems } from '../indexChanges/systems.js';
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
 * waiting for the index is sent again (requests.ts). With the webhook on too,
 * the minute also alerts on asks to check that haven't been sent and sweeps
 * old nonces (docs/index-changes.md).
 *
 * With grants off, enrolment answers nothing, and turning the feature off
 * ends every grant and removes every chosen site (threat review C8; C10, no
 * grants while off): at start, and every minute for as long as it stays off,
 * the tick ends any grant and site it finds. It keeps sweeping after a sweep
 * that succeeded, because a copy still running with the feature on, during a
 * rollout, can write a grant or a site after it. A deployment that never
 * turned the feature on has no tables, so nothing is created or written.
 */

export const OFF_ALERT_MARKER = 'ALERT grants not ended with the feature off';

let timer: ReturnType<typeof setInterval> | null = null;
let running = false;

async function sweepWhileOff(): Promise<void> {
  try {
    const grants = await endEveryGrantWhileOff();
    const sites = await removeEveryChosenSiteWhileOff();
    if (grants || sites) console.warn(`[indexConsole] index grants are off: ended ${grants} grants and removed ${sites} chosen sites`);
  } catch (err) {
    console.error(`[indexConsole] ${OFF_ALERT_MARKER}, trying again in a minute:`, err instanceof Error ? err.message : String(err));
  }
}

export async function tick(): Promise<void> {
  if (running) return;
  if (!indexGrantsEnabled()) {
    running = true;
    try {
      await sweepWhileOff();
    } finally {
      running = false;
    }
    return;
  }
  running = true;
  try {
    await retryWaiting();
  } catch (err) {
    console.error('[indexConsole] retry round failed:', err instanceof Error ? err.message : String(err));
  }
  try {
    if (indexChangesEnabled()) await changesRound();
  } catch (err) {
    console.error('[indexConsole] webhook round failed:', err instanceof Error ? err.message : String(err));
  } finally {
    running = false;
  }
}

/**
 * The webhook's share of the minute (docs/index-changes.md): alert on asks to
 * check that the sync copy hasn't sent, and sweep signed requests' nonces
 * once their timestamps have left the window.
 */
async function changesRound(): Promise<void> {
  const tenantId = grantTenant();
  await alertStaleAsks(tenantId);
  await sweepNonces((await listSystems(tenantId)).map((s) => s.systemId));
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
}
