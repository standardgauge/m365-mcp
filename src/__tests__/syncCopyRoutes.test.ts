/**
 * The sync copy answers nothing but its health check.
 *
 * MCP_RUN_MODE=sync runs the image as a copy that fills an outside index and
 * answers nobody (docs/sync-copy.md). The function loader
 * (src/startup/functions.ts) then loads functions/health and nothing else, so
 * no other route is ever registered with the host. These tests load the real
 * function files through the real loader, in both modes, against a mock of
 * `@azure/functions` that records every registration of any kind, and check:
 *
 *   - the answering copy still registers every route, the MCP endpoint
 *     included, and loads every file under functions/ as the old glob did;
 *   - the sync copy registers GET /health and nothing else: every route the
 *     answering copy registers, other than health, is absent, and no tool
 *     manifest, MCP, sign-in or console module is loaded;
 *   - an unknown mode is refused before anything is registered.
 */
import { jest } from '@jest/globals';
import { randomBytes } from 'crypto';
import { readFileSync } from 'fs';
import { join, sep } from 'path';

interface Registration {
  kind: string;
  name: string;
  route?: string;
  methods?: string[];
  authLevel?: string;
}

const registrations: Registration[] = [];

// Every member of `app` records the call, so a timer, a hook or any other
// trigger a future file adds is caught as well as app.http.
jest.mock('@azure/functions', () => ({
  app: new Proxy(
    {},
    {
      get: (_t, kind: string) => (name: unknown, opts?: Record<string, unknown>) => {
        registrations.push({
          kind,
          name: String(name),
          route: opts?.route as string | undefined,
          methods: opts?.methods as string[] | undefined,
          authLevel: opts?.authLevel as string | undefined,
        });
      },
    },
  ),
}));

// functions/index/indexConsole starts the console's retry loop when it loads.
// With grants off its first sweep reaches for storage and logs after this file
// has finished, and run in band (one worker, as on a two-core runner) that late
// log fails the whole run with every test passing. The loop is not what this
// file checks.
jest.mock('../services/indexConsole/retryLoop.js', () => ({
  ...jest.requireActual<object>('../services/indexConsole/retryLoop.js'),
  startIndexConsole: () => undefined,
}));

const functionsDir = join(__dirname, '..', 'functions');
const srcDir = join(__dirname, '..');

const KEYS = ['MCP_SESSION_HMAC_KEY', 'MCP_DATA_ENCRYPTION_KEY'] as const;

/**
 * Load the functions for `env` in a fresh module registry. Modules read the
 * keys from process.env (functions/startupKeyGuard), so the keys in `env`, or
 * their absence, are mirrored there while it runs.
 */
function load(env: NodeJS.ProcessEnv): { modules: string[]; regs: Registration[]; loaded: string[] } {
  registrations.length = 0;
  let modules: string[] = [];
  let loaded: string[] = [];
  const saved = KEYS.map((k) => process.env[k]);
  const setKeys = (values: (string | undefined)[]): void =>
    KEYS.forEach((k, i) => {
      if (values[i] === undefined) delete process.env[k];
      else process.env[k] = values[i];
    });
  setKeys(KEYS.map((k) => env[k]));
  try {
    jest.isolateModules(() => {
      const loader = require('../startup/functions.js') as typeof import('../startup/functions.js');
      modules = loader.loadFunctions(env, functionsDir);
      loaded = Object.keys(require.cache)
        .filter((p) => p.startsWith(srcDir + sep) && !p.includes(`${sep}__tests__${sep}`))
        .map((p) => p.slice(srcDir.length + 1).split(sep).join('/'));
    });
  } finally {
    setKeys(saved);
  }
  return { modules, regs: [...registrations], loaded };
}

// The answering copy needs its keys: functions/startupKeyGuard throws without them.
const answerEnv = (): NodeJS.ProcessEnv => ({
  MCP_SESSION_HMAC_KEY: randomBytes(32).toString('hex'),
  MCP_DATA_ENCRYPTION_KEY: randomBytes(32).toString('hex'),
});

describe('function loader', () => {
  const answer = load(answerEnv());
  const syncEnv = (): NodeJS.ProcessEnv => ({ MCP_RUN_MODE: 'sync', MCP_INDEX_GRANTS_ENABLED: 'true' });
  const sync = load(syncEnv());

  describe('answering copy (default)', () => {
    it('loads every file under functions/, as the glob it replaces did', () => {
      const { allFunctionModules } = jest.requireActual<typeof import('../startup/functions.js')>('../startup/functions.js');
      const all = allFunctionModules(functionsDir, '.ts');
      expect(all.length).toBeGreaterThan(50);
      expect(answer.modules).toEqual(all);
      for (const name of all) expect(answer.loaded).toContain(`functions/${name}.ts`);
    });

    it('registers every app.http name that appears in the source', () => {
      // Read the names straight from the files so a route added later is
      // checked here without editing this test.
      const declared = answer.modules.flatMap((m) =>
        [...readFileSync(join(functionsDir, `${m}.ts`), 'utf8').matchAll(/app\.http\('([^']+)'/g)].map((x) => x[1]),
      );
      expect(declared.length).toBeGreaterThan(80);
      expect(answer.regs.map((r) => r.name).sort()).toEqual([...declared].sort());
    });

    it('treats an unset, empty or explicit answer mode the same', () => {
      const names = answer.regs.map((r) => r.name);
      expect(load({ ...answerEnv(), MCP_RUN_MODE: '' }).regs.map((r) => r.name)).toEqual(names);
      expect(load({ ...answerEnv(), MCP_RUN_MODE: 'answer' }).regs.map((r) => r.name)).toEqual(names);
    });

    it('includes the MCP endpoint, sign-in, the console and the installer', () => {
      const names = answer.regs.map((r) => r.name);
      for (const n of ['mcpEndpoint', 'login', 'callback', 'serveAdmin', 'installLanding', 'health']) {
        expect(names).toContain(n);
      }
    });
  });

  describe('sync copy', () => {
    it('registers GET /health, anonymous, and nothing else of any kind', () => {
      expect(sync.modules).toEqual(['health']);
      expect(sync.regs).toEqual([
        { kind: 'http', name: 'health', route: 'health', methods: ['GET'], authLevel: 'anonymous' },
      ]);
    });

    // One case per route the answering copy serves, so the report names any
    // route that leaks into the sync copy.
    const answerRoutes = answer.regs.filter((r) => r.name !== 'health');
    it.each(answerRoutes.map((r) => [r.name, r.route ?? '']))('has no %s (%s)', (name, route) => {
      expect(sync.regs.find((r) => r.name === name)).toBeUndefined();
      expect(sync.regs.find((r) => r.route === route)).toBeUndefined();
    });

    it('loads no function module but health, and no MCP, tool, sign-in or console code', () => {
      const functionFiles = sync.loaded.filter((p) => p.startsWith('functions/'));
      expect(functionFiles).toEqual(['functions/health.ts']);
      for (const prefix of ['mcp/', 'functions/mcp/', 'functions/auth/', 'functions/admin/', 'functions/install/']) {
        expect(sync.loaded.filter((p) => p.startsWith(prefix))).toEqual([]);
      }
      for (const file of ['services/authMiddleware.ts', 'services/tokenCache.ts', 'services/consoleSession.ts', 'services/graphClient.ts']) {
        expect(sync.loaded).not.toContain(file);
      }
    });

    it('does not need the application keys', () => {
      // load() above ran with no keys at all; startupKeyGuard would have thrown.
      expect(sync.loaded).not.toContain('functions/startupKeyGuard.ts');
    });

    it('tolerates surrounding whitespace in the setting', () => {
      expect(load({ ...syncEnv(), MCP_RUN_MODE: ' sync\n' }).modules).toEqual(['health']);
    });
  });

  it('refuses to load the sync copy while index grants are off, registering nothing (C10)', () => {
    registrations.length = 0;
    expect(() => load({ MCP_RUN_MODE: 'sync' })).toThrow(/MCP_INDEX_GRANTS_ENABLED/);
    expect(registrations).toEqual([]);
  });

  describe('unknown mode', () => {
    it.each(['Sync', 'SYNC', 'sync-only', 'answering', 'true'])('refuses %p and registers nothing', (value) => {
      registrations.length = 0;
      expect(() => load({ ...answerEnv(), MCP_RUN_MODE: value })).toThrow(/MCP_RUN_MODE/);
      expect(registrations).toEqual([]);
    });
  });
});

describe('worker entry point', () => {
  it('package.json main is the loader entry, not a glob', () => {
    const pkg = JSON.parse(readFileSync(join(__dirname, '..', '..', 'package.json'), 'utf8')) as { main: string };
    expect(pkg.main).toBe('dist/startup/main.js');
  });

  it('main.ts does nothing but load the functions', () => {
    const src = readFileSync(join(__dirname, '..', 'startup', 'main.ts'), 'utf8');
    expect(src).toMatch(/^loadFunctions\(\);$/m);
  });
});
