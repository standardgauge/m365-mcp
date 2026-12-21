/**
 * Starting the sync loop in the sync copy (docs/index-sync.md).
 *
 * The function loader calls startIndexSyncLoop in the sync copy only. It does
 * nothing unless MCP_INDEX_SYNC_LOOP_ENABLED is `true`. The image's startup
 * check has already refused to start on bad settings or a writer address
 * that isn't private (src/startup/checkKeys.ts); the address is checked again
 * here before the first ask, and every connection checks it once more.
 */

import { syncLoopEnabled, syncLoopSettings } from './config.js';
import { SyncLoop, productionDeps } from './loop.js';
import { checkWriterAddress } from './privateAddress.js';

/** The log line an operator alerts on when the loop is on and can't start. */
export const LOOP_NOT_STARTED_MARKER = 'ALERT index sync loop not started';
const RECHECK_MS = 60_000;

let loop: SyncLoop | null = null;

/** Start the loop when the settings turn it on. Returns whether it is starting. */
export function startIndexSyncLoop(env: NodeJS.ProcessEnv = process.env): boolean {
  if (!syncLoopEnabled(env) || loop) return false;
  const settings = syncLoopSettings(env);
  const attempt = (): void => {
    checkWriterAddress(settings.writer.url).then(
      () => {
        loop = new SyncLoop(productionDeps(settings), settings.workers);
        loop.start();
        console.log(`[indexSync] sync loop started with ${settings.workers} worker(s)`);
      },
      (err: unknown) => {
        console.error(`${LOOP_NOT_STARTED_MARKER}: ${err instanceof Error ? err.message : 'the writer address could not be checked'}; trying again in a minute`);
        setTimeout(attempt, RECHECK_MS).unref();
      },
    );
  };
  attempt();
  return true;
}
