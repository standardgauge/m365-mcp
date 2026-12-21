/**
 * The change feed is off unless a deployment turns it on. With it off, nothing
 * in services/changeFeed runs: no Graph call, no table, no revision number.
 *
 * It is not a tool or a route. Only the server's own index sync calls it, so
 * an agent, a browser or a script outside the process has no way to reach it.
 */

export const CHANGE_FEED_ENV = 'MCP_CHANGE_FEED_ENABLED';

export function isChangeFeedEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  // eslint-disable-next-line security/detect-object-injection -- CHANGE_FEED_ENV is a constant
  return (env[CHANGE_FEED_ENV] ?? '').trim().toLowerCase() === 'true';
}

/**
 * Why the feed refused a call. Every refusal is whole: no ids come back, and a
 * refused cursor is not advanced.
 *
 *  - `disabled`: the feed is off on this instance.
 *  - `cursor-invalid`: the cursor is not a handle this grant was issued for
 *    this source (a URL, a forged string, another grant's or another source's).
 *  - `cursor-expired`: its successor was used more than the retention ago.
 *  - `link-refused`: the Graph link the cursor stands for is not on Graph's
 *    host or not the delta path of the bound source.
 *  - `source-refused`: policy refuses the whole source (service off, site not
 *    on the allow-list, folder deny-listed, mail indexing off for the owner).
 *  - `policy-unavailable`: a policy could not be read, so nothing is judged.
 *  - `resync-required`: Graph no longer recognises the feed's position.
 *    Start the source again with no cursor.
 *  - `grant-busy`: another server process is reading this grant, or this one
 *    lost its hold on the grant mid-page (grantLease.ts). Try the same cursor
 *    later.
 *  - `graph-malformed`: Graph answered a listing with a page or row this
 *    server can't read whole (no `value` array, a folder with no id or name).
 *    Nothing from that listing is used, because a list short by one row reads
 *    to the index as that row gone.
 */
export type ChangeFeedRefusal =
  | 'disabled'
  | 'cursor-invalid'
  | 'cursor-expired'
  | 'link-refused'
  | 'source-refused'
  | 'policy-unavailable'
  | 'resync-required'
  | 'grant-busy'
  | 'graph-malformed';

export class ChangeFeedRefused extends Error {
  constructor(readonly reason: ChangeFeedRefusal, detail: string) {
    super(`Change feed refused (${reason}): ${detail}`);
    this.name = 'ChangeFeedRefused';
  }
}
