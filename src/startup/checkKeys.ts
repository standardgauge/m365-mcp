import { cryptoKeyProblems } from '../services/credentialCrypto.js';
import { resolveRunMode, RunModeError } from '../services/runMode.js';
import {
  GrantRefused,
  INDEX_GRANTS_ENV,
  dailyOperationCap,
  grantKey,
  grantRegistration,
  indexGrantsEnabled,
  mailWindowDays,
} from '../services/indexGrants/config.js';

/**
 * Container startup gate for the application keys.
 *
 * credentialCrypto reads MCP_SESSION_HMAC_KEY and MCP_DATA_ENCRYPTION_KEY on
 * first use, so an instance missing either one used to boot, pass /health, and
 * fail on the first session write. The image's CMD runs this before the
 * Functions host (see Dockerfile): a bad key exits non-zero, the replica never
 * becomes ready, and the new revision fails to provision while the previous
 * one keeps serving.
 *
 * It also checks MCP_RUN_MODE (src/services/runMode.ts) and refuses a value it
 * does not know. The sync copy loads no route that uses the keys and is
 * deployed without them, so in that mode they are not required. The sync copy
 * exists only to fill the index from index grants, so it refuses to start
 * while grants are off (MCP_INDEX_GRANTS_ENABLED; threat review C10): with
 * the feature off, the image never runs as a sync copy. It needs the grant key
 * instead (MCP_INDEX_GRANT_KEY), and refuses one grantKey() would refuse, so a
 * copy that could open no grant and read no cursor never becomes ready. For
 * the same reason it refuses the other settings openGrantForSync reads before
 * anything else: the grant registration (AZURE_TENANT_ID,
 * MCP_INDEX_GRANT_CLIENT_ID, MCP_INDEX_GRANT_CLIENT_SECRET), the mail window
 * (MCP_INDEX_MAIL_WINDOW_DAYS) and the daily cap when one is set. Without them
 * every open would be refused `misconfigured`.
 *
 * Lives outside src/functions so the Functions host never loads it as an entry
 * point, and so tests can call it without spawning a process.
 */
export function runStartupKeyCheck(
  env: NodeJS.ProcessEnv,
  log: (line: string) => void,
): number {
  try {
    if (resolveRunMode(env) === 'sync') {
      if (!indexGrantsEnabled(env)) {
        log(`[startup] FATAL: MCP_RUN_MODE is sync but ${INDEX_GRANTS_ENV} is not true. The sync copy only runs with index grants on.`);
        log('[startup] Refusing to start.');
        return 1;
      }
      try {
        grantKey(env);
      } catch (err) {
        if (!(err instanceof GrantRefused)) throw err;
        log(`[startup] FATAL: ${err.message}`);
        log('[startup] Refusing to start. Generate a key with `openssl rand -hex 32`; see docs/sync-copy.md.');
        return 1;
      }
      try {
        grantRegistration(env);
        mailWindowDays(env);
        dailyOperationCap(env);
      } catch (err) {
        if (!(err instanceof GrantRefused)) throw err;
        log(`[startup] FATAL: ${err.message}`);
        log('[startup] Refusing to start. See "Settings" in docs/index-grants.md.');
        return 1;
      }
      log('[startup] MCP_RUN_MODE is sync: grant key and grant settings validated, session store keys not required');
      return 0;
    }
  } catch (err) {
    if (!(err instanceof RunModeError)) throw err;
    log(`[startup] FATAL: ${err.message}`);
    log('[startup] Refusing to start.');
    return 1;
  }
  const problems = cryptoKeyProblems(env);
  if (problems.length === 0) {
    log('[startup] MCP_SESSION_HMAC_KEY and MCP_DATA_ENCRYPTION_KEY validated');
    return 0;
  }
  for (const problem of problems) log(`[startup] FATAL: ${problem}`);
  log('[startup] Refusing to start. Generate a key with `openssl rand -hex 32`; see "Application keys" in docs/operations-runbook.md.');
  return 1;
}

if (require.main === module) {
  process.exitCode = runStartupKeyCheck(process.env, (line) => console.error(line));
}
