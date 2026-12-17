/**
 * Which copy of the server this process is.
 *
 * The image runs in one of two modes, chosen by MCP_RUN_MODE:
 *
 *   answer  The default, and what every deployment ran before the setting
 *           existed. Every route, tool, the console and sign-in.
 *   sync    A copy that answers nobody. The Functions host registers GET
 *           /health and nothing else: no MCP endpoint, no tool, no REST route,
 *           no console, no sign-in, no installer. It is deployed as a second
 *           Container App with no ingress and its own managed identity, so an
 *           identity that may read content without a person's sign-in is never
 *           attached to anything that answers people (docs/sync-copy.md).
 *
 * An unset or empty value is `answer`, so a deployment that never sets it is
 * unchanged. Any other value is refused rather than defaulted: a typo in a
 * sync copy's setting must not start the answering copy next to the sync
 * copy's identity. The image's startup check (src/startup/checkKeys.ts) exits
 * on it before the host starts, and the function loader
 * (src/startup/functions.ts) throws on it as a backstop.
 */

export type RunMode = 'answer' | 'sync';

export const RUN_MODE_ENV = 'MCP_RUN_MODE';

export class RunModeError extends Error {
  constructor(value: string) {
    super(`${RUN_MODE_ENV} is '${value}'. Use 'answer' (the default) or 'sync', or leave it unset.`);
    this.name = 'RunModeError';
  }
}

/** Read the run mode from the environment. Throws RunModeError on an unknown value. */
export function resolveRunMode(env: NodeJS.ProcessEnv = process.env): RunMode {
  const raw = env.MCP_RUN_MODE;
  if (raw === undefined) return 'answer';
  const value = raw.trim();
  if (value === '' || value === 'answer') return 'answer';
  if (value === 'sync') return 'sync';
  throw new RunModeError(raw);
}
