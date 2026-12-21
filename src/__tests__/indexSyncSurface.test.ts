/**
 * The sync loop is no route and no tool, and it runs only in the sync copy.
 *
 *  1. No function module and no MCP module, nor anything they import, reaches
 *     the loop's code, followed through every relative import. So turning the
 *     loop on can't change a route or the advertised tool list.
 *  2. The function loader starts the loop in the sync copy when the setting
 *     is on, and never in the copy that answers people, whatever its
 *     settings say. With the setting off it isn't loaded at all.
 */
import { jest } from '@jest/globals';
import { mkdtempSync, readdirSync, readFileSync, statSync, existsSync, writeFileSync } from 'fs';
import { tmpdir } from 'os';
import { dirname, join, relative, resolve } from 'path';

const SRC = join(__dirname, '..');

function walk(dir: string, out: string[] = []): string[] {
  for (const name of readdirSync(dir)) {
    const p = join(dir, name);
    if (statSync(p).isDirectory()) {
      if (name === '__tests__') continue;
      walk(p, out);
    } else if (/\.tsx?$/.test(name)) out.push(p);
  }
  return out;
}

function importsOf(file: string): string[] {
  const text = readFileSync(file, 'utf8');
  const out: string[] = [];
  for (const m of text.matchAll(/(?:from\s+|import\s*\(\s*|import\s+|require\(\s*)['"](\.{1,2}\/[^'"]+)['"]/g)) {
    const base = resolve(dirname(file), m[1].replace(/\.js$/, ''));
    for (const candidate of [`${base}.ts`, `${base}.tsx`, join(base, 'index.ts')]) {
      if (existsSync(candidate)) { out.push(candidate); break; }
    }
  }
  return out;
}

describe('no route or tool reaches the sync loop', () => {
  it('no function or MCP module imports it, directly or through anything it imports', () => {
    const entries = [...walk(join(SRC, 'functions')), ...walk(join(SRC, 'mcp'))];
    const seen = new Set<string>();
    const stack = [...entries];
    while (stack.length) {
      const f = stack.pop()!;
      if (seen.has(f)) continue;
      seen.add(f);
      stack.push(...importsOf(f));
    }
    const reached = [...seen].map((f) => relative(SRC, f));
    expect(reached.length).toBeGreaterThan(entries.length);
    expect(reached.filter((f) => f.startsWith('services/indexSync/') || f === 'services/changeFeed/mailSources.ts')).toEqual([]);
  });
});

describe('the function loader', () => {
  const dir = mkdtempSync(join(tmpdir(), 'fns-'));
  writeFileSync(join(dir, 'health.ts'), 'export {};\n');

  function load(env: NodeJS.ProcessEnv): { started: NodeJS.ProcessEnv[]; loaded: boolean } {
    const started: NodeJS.ProcessEnv[] = [];
    let loaded = false;
    jest.isolateModules(() => {
      jest.doMock('../services/indexSync/start.js', () => {
        loaded = true;
        return { startIndexSyncLoop: (e: NodeJS.ProcessEnv) => void started.push(e) };
      });
      const { loadFunctions } = jest.requireActual<typeof import('../startup/functions.js')>('../startup/functions.js');
      jest.spyOn(console, 'log').mockImplementation(() => undefined);
      loadFunctions(env, dir);
    });
    return { started, loaded };
  }

  const loopOn = { MCP_INDEX_GRANTS_ENABLED: 'true', MCP_INDEX_SYNC_LOOP_ENABLED: 'true' };

  it('never loads the loop in the copy that answers people', () => {
    expect(load({ ...loopOn })).toEqual({ started: [], loaded: false });
    expect(load({ ...loopOn, MCP_RUN_MODE: 'answer' })).toEqual({ started: [], loaded: false });
  });

  it('hands the sync copy\'s settings to the loop, which starts only when they turn it on', () => {
    const env = { ...loopOn, MCP_RUN_MODE: 'sync' };
    const { started, loaded } = load(env);
    expect(loaded).toBe(true);
    expect(started).toEqual([env]);
  });
});

describe('starting the loop', () => {
  it('does nothing with the setting off', () => {
    const { startIndexSyncLoop } = jest.requireActual<typeof import('../services/indexSync/start.js')>('../services/indexSync/start.js');
    expect(startIndexSyncLoop({ MCP_RUN_MODE: 'sync', MCP_INDEX_GRANTS_ENABLED: 'true' })).toBe(false);
    expect(startIndexSyncLoop({})).toBe(false);
  });
});
