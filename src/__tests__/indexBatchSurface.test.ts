/**
 * The index batch read and check add no tool and no route (indexBatch.ts).
 *
 * They are internal functions for the server's own sync. Covered:
 *
 *   - loading them registers nothing with the Functions host: no HTTP route,
 *     no timer, no trigger of any kind;
 *   - they sit outside the Functions entry points (package.json `main`, the
 *     loader in startup/functions.ts), so the host never loads them as a
 *     function app module;
 *   - no route, tool, admin, CLI or startup module imports them, so nothing a
 *     caller can reach runs them. A sync loop that does import them is a
 *     deliberate change and updates ALLOWED_IMPORTERS here, in review;
 *   - the advertised tool list is the same with INDEX_SYNC_ENABLED on and off.
 */

import { jest } from '@jest/globals';
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, relative, sep } from 'node:path';
import { functionModulesFor } from '../startup/functions.js';

const registrations: string[] = [];
jest.mock('@azure/functions', () => ({
  app: new Proxy({}, {
    get: (_t, prop: string) => (name: string) => {
      registrations.push(`${prop}:${name}`);
    },
  }),
}));

const SRC = join(__dirname, '..');
const MODULES = ['indexBatch', 'indexChunks', 'indexMailText'];
/**
 * Files allowed to import the index modules: each other, and the live read
 * behind search_by_meaning, which cuts text the same way so a chunk number
 * means the same words at both ends (meaningLiveRead.ts).
 */
// grantUse.ts is the sync copy's grant session, which runs the batch read and
// check with the grant's own bounds; siteUse.ts is the sync copy's chosen-site
// session, which runs them on one chosen site's own drives. Nothing a request
// reaches imports either (indexGrantsNoSurface, siteIndexNoSurface).
// The sync loop (services/indexSync) reads its setting and its outcome types;
// indexSyncSurface.test.ts holds that nothing a request reaches imports the loop.
const ALLOWED_IMPORTERS = new Set([
  'services/indexBatch.ts',
  'services/indexMailText.ts',
  'services/meaningLiveRead.ts',
  'services/indexGrants/grantUse.ts',
  'services/siteIndex/siteUse.ts',
  'services/indexSync/config.ts',
  'services/indexSync/work.ts',
]);

function sourceFiles(dir: string): string[] {
  const out: string[] = [];
  for (const name of readdirSync(dir)) {
    const path = join(dir, name);
    if (statSync(path).isDirectory()) {
      if (name !== '__tests__' && name !== 'node_modules') out.push(...sourceFiles(path));
    } else if (/\.(ts|tsx|js)$/.test(name)) {
      out.push(path);
    }
  }
  return out;
}

describe('index batch surface', () => {
  it('registers nothing with the Functions host when loaded', async () => {
    await import('../services/indexBatch.js');
    await import('../services/indexChunks.js');
    await import('../services/indexMailText.js');
    expect(registrations).toEqual([]);
  });

  it('is not a Functions entry point', () => {
    const pkg = JSON.parse(readFileSync(join(SRC, '..', 'package.json'), 'utf8')) as { main: string };
    // `main` is the loader, which loads the files under functions/ and
    // nothing else (startup/functions.ts).
    expect(pkg.main).toBe('dist/startup/main.js');
    const loaded = functionModulesFor('answer', join(SRC, 'functions'), '.ts');
    expect(loaded.length).toBeGreaterThan(0);
    for (const m of MODULES) {
      expect(statSync(join(SRC, 'services', `${m}.ts`)).isFile()).toBe(true);
      expect(loaded.filter((f) => f.split('/').pop() === m)).toEqual([]);
    }
  });

  it('is imported by no route, tool, admin, CLI or startup module', () => {
    const importers = sourceFiles(SRC)
      .filter((file) => {
        const text = readFileSync(file, 'utf8');
        return MODULES.some((m) => new RegExp(`from\\s+['"][^'"]*/${m}(\\.js)?['"]|import\\(\\s*['"][^'"]*/${m}(\\.js)?['"]`).test(text));
      })
      .map((file) => relative(SRC, file).split(sep).join('/'));
    expect(importers.sort()).toEqual([...ALLOWED_IMPORTERS].sort());
  });

  it('advertises the same tools with the sync on and off', () => {
    const load = (): { names: string[]; manifest: unknown } => {
      let out: { names: string[]; manifest: unknown } = { names: [], manifest: null };
      jest.isolateModules(() => {
        const m = require('../mcp/toolManifest.js') as typeof import('../mcp/toolManifest.js');
        out = { names: m.TOOLS.map((t) => t.name), manifest: m.getManifest() };
      });
      return out;
    };
    delete process.env.INDEX_SYNC_ENABLED;
    const off = load();
    process.env.INDEX_SYNC_ENABLED = 'true';
    const on = load();
    delete process.env.INDEX_SYNC_ENABLED;
    expect(on).toEqual(off);
    expect(off.names.length).toBeGreaterThan(0);
  });
});
