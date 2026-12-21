import { readdirSync } from 'fs';
import { extname, join, relative, sep } from 'path';
import { resolveRunMode, type RunMode } from '../services/runMode.js';
import { INDEX_GRANTS_ENV, indexGrantsEnabled } from '../services/indexGrants/config.js';

/**
 * Loads the Functions worker's routes. main.ts, the worker's entry point
 * (package.json `main`), calls loadFunctions; this file has no side effects so
 * tests can import it.
 *
 * Every file under functions/ registers its routes when it is loaded. In the
 * answering copy this loads all of them, which is what the worker did when
 * `main` was a glob over every .js file under dist/functions. In the sync copy
 * it loads the health check alone, so no other route exists in the host's
 * route table at all, rather than existing and refusing
 * (src/services/runMode.ts).
 *
 * Files are loaded in sorted order. The extension is this file's own, so the
 * same code walks dist/ (.js) in the image and src/ (.ts) under ts-jest.
 */

const SYNC_FUNCTIONS = ['health'];

/** Every function module under `dir`, relative and without extension, sorted. */
export function allFunctionModules(dir: string, ext: string = extname(__filename)): string[] {
  // eslint-disable-next-line security/detect-non-literal-fs-filename -- dir is the build's own functions/ directory, never caller input
  return (readdirSync(dir, { recursive: true }) as string[])
    .filter((f) => extname(f) === ext && !f.endsWith(`.d${ext}`))
    .map((f) => f.slice(0, -ext.length).split(sep).join('/'))
    .sort();
}

/** The function modules this mode loads. */
export function functionModulesFor(mode: RunMode, dir: string, ext: string = extname(__filename)): string[] {
  const all = allFunctionModules(dir, ext);
  if (mode === 'answer') return all;
  for (const name of SYNC_FUNCTIONS) {
    if (!all.includes(name)) throw new Error(`sync copy: function module '${name}' not found under ${relative(process.cwd(), dir)}`);
  }
  return [...SYNC_FUNCTIONS];
}

/** Load the function modules for the mode in `env`. Returns what it loaded. */
export function loadFunctions(env: NodeJS.ProcessEnv = process.env, dir: string = join(__dirname, '..', 'functions')): string[] {
  const mode = resolveRunMode(env);
  // Backstop for the startup check (checkKeys.ts): no sync copy with grants off.
  if (mode === 'sync' && !indexGrantsEnabled(env)) throw new Error(`sync copy: ${INDEX_GRANTS_ENV} is not true; refusing to load`);
  const modules = functionModulesFor(mode, dir);
  for (const name of modules) {
    require(join(dir, name));
  }
  if (mode === 'sync') {
    console.log(`[startup] sync copy: registered ${modules.join(', ')} only`);
    // The sync loop is no route: it runs in the background of the sync copy alone, when turned on.
    // Loaded here and only here, so the copy that answers people never loads the loop's code.
    (require('../services/indexSync/start.js') as typeof import('../services/indexSync/start.js')).startIndexSyncLoop(env);
  }
  return modules;
}
