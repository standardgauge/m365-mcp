/**
 * Settings for the sync loop (docs/index-sync.md).
 *
 * The loop runs only in the sync copy (MCP_RUN_MODE=sync), and only when
 * MCP_INDEX_SYNC_LOOP_ENABLED is `true`. Off by default: with it unset nothing
 * here runs, no table is read and no call is made. The copy that answers
 * people never starts the loop, whatever its settings say.
 */

import { isChangeFeedEnabled } from '../changeFeed/config.js';
import { indexSyncEnabled, indexTagColumns, TagColumnsError } from '../indexBatch.js';
import { indexGrantsEnabled } from '../indexGrants/config.js';
import { resolveRunMode } from '../runMode.js';
import { privateLiteralProblem } from './privateAddress.js';

export const SYNC_LOOP_ENV = 'MCP_INDEX_SYNC_LOOP_ENABLED';
export const WRITER_URL_ENV = 'MCP_INDEX_WRITER_URL';
export const WRITER_AUDIENCE_ENV = 'MCP_INDEX_WRITER_AUDIENCE';
export const WRITER_IDENTITY_ENV = 'MCP_INDEX_WRITER_IDENTITY_CLIENT_ID';
export const SYNC_WORKERS_ENV = 'MCP_INDEX_SYNC_WORKERS';
export const SYNC_GRAPH_IDENTITY_ENV = 'MCP_SYNC_GRAPH_IDENTITY_CLIENT_ID';

/** Partitions one replica works on at once. Each is a different mailbox: the index never hands one out twice. */
export const DEFAULT_WORKERS = 1;
export const MAX_WORKERS = 4;

/** True when MCP_INDEX_SYNC_LOOP_ENABLED is `true`. Read on every step, so the setting is never cached. */
export function syncLoopEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  return (env.MCP_INDEX_SYNC_LOOP_ENABLED ?? '').trim().toLowerCase() === 'true';
}

export interface WriterSettings {
  /** The index writer's base URL, https, at a private address. */
  url: URL;
  /** The Entra audience the index writer checks tokens against. */
  audience: string;
  /** The client id of the user-assigned identity the sync copy calls the index writer with. */
  identityClientId: string;
}

export interface SyncLoopSettings {
  writer: WriterSettings;
  workers: number;
}

export class SyncLoopConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'SyncLoopConfigError';
  }
}

const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/**
 * The loop's settings, checked. Throws SyncLoopConfigError naming the first
 * problem. Checks only what can be checked without the network: a host given
 * as an address must be a private one. A host given as a name is resolved by
 * checkWriterAddress, at startup and on every connection.
 */
export function syncLoopSettings(env: NodeJS.ProcessEnv = process.env): SyncLoopSettings {
  if (resolveRunMode(env) !== 'sync') throw new SyncLoopConfigError(`the sync loop runs only in the sync copy (MCP_RUN_MODE=sync)`);
  if (!indexGrantsEnabled(env)) throw new SyncLoopConfigError('the sync loop needs MCP_INDEX_GRANTS_ENABLED=true');
  if (!isChangeFeedEnabled(env)) throw new SyncLoopConfigError('the sync loop needs MCP_CHANGE_FEED_ENABLED=true');
  if (!indexSyncEnabled(env)) throw new SyncLoopConfigError('the sync loop needs INDEX_SYNC_ENABLED=true');

  const rawUrl = env.MCP_INDEX_WRITER_URL?.trim();
  if (!rawUrl) throw new SyncLoopConfigError(`${WRITER_URL_ENV} is not set`);
  let url: URL;
  try {
    url = new URL(rawUrl);
  } catch {
    throw new SyncLoopConfigError(`${WRITER_URL_ENV} is not a URL`);
  }
  // A token never travels in clear text, even on a private network.
  if (url.protocol !== 'https:') throw new SyncLoopConfigError(`${WRITER_URL_ENV} must be https`);
  if (url.username || url.password || url.search || url.hash) throw new SyncLoopConfigError(`${WRITER_URL_ENV} must carry no user info, query or fragment`);
  const literal = privateLiteralProblem(url.hostname);
  if (literal) throw new SyncLoopConfigError(`${WRITER_URL_ENV}: ${literal}`);

  const audience = env.MCP_INDEX_WRITER_AUDIENCE?.trim();
  if (!audience) throw new SyncLoopConfigError(`${WRITER_AUDIENCE_ENV} is not set`);
  const identityClientId = env.MCP_INDEX_WRITER_IDENTITY_CLIENT_ID?.trim();
  if (!identityClientId || !GUID.test(identityClientId)) {
    throw new SyncLoopConfigError(`${WRITER_IDENTITY_ENV} must be the client id of the identity the sync copy calls the index with`);
  }

  const rawWorkers = env.MCP_INDEX_SYNC_WORKERS?.trim();
  const workers = rawWorkers ? Number(rawWorkers) : DEFAULT_WORKERS;
  if (!Number.isSafeInteger(workers) || workers < 1 || workers > MAX_WORKERS) {
    throw new SyncLoopConfigError(`${SYNC_WORKERS_ENV} must be a whole number from 1 to ${MAX_WORKERS}`);
  }
  // Read again on every batch; checked here so a bad name stops the image instead of holding back every file.
  try {
    indexTagColumns(env);
  } catch (err) {
    if (err instanceof TagColumnsError) throw new SyncLoopConfigError(err.message);
    throw err;
  }
  return { writer: { url, audience, identityClientId }, workers };
}

/** The client id of the sync copy's Graph identity, which reads the tag list, or undefined when unset. */
export function syncGraphIdentityClientId(env: NodeJS.ProcessEnv = process.env): string | undefined {
  const raw = env.MCP_SYNC_GRAPH_IDENTITY_CLIENT_ID?.trim();
  return raw && GUID.test(raw) ? raw : undefined;
}
