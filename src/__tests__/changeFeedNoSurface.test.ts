/**
 * The change feed is internal. It adds no MCP tool and no HTTP route, and
 * nothing a request can reach leads to it.
 *
 *  1. No function module, and nothing they import, reaches the feed or its
 *     cursor store, followed through every relative import.
 *  2. Every function registers the same names, routes and methods with the
 *     feed on as with it off.
 *  3. tools/list advertises the same tools with the feed on as with it off.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import { readdirSync, readFileSync, statSync, existsSync } from 'fs';
import { dirname, join, relative, resolve } from 'path';
import { randomBytes } from 'crypto';
import { CHANGE_FEED_ENV } from '../services/changeFeed/config.js';

// Some function modules check their keys when they load.
process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
process.env.AZURE_TENANT_ID = 'tenant-a';

const SRC = join(__dirname, '..');
const FEED_MODULES = ['services/changeFeed/changeFeed.ts', 'services/changeFeed/cursorStore.ts', 'services/changeFeed/feedLink.ts'];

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
  for (const m of text.matchAll(/(?:from\s+|import\s*\(\s*|import\s+)['"](\.{1,2}\/[^'"]+)['"]/g)) {
    const base = resolve(dirname(file), m[1].replace(/\.js$/, ''));
    for (const candidate of [`${base}.ts`, `${base}.tsx`, join(base, 'index.ts')]) {
      if (existsSync(candidate)) { out.push(candidate); break; }
    }
  }
  return out;
}

describe('no route or tool reaches the change feed', () => {
  it('no function module imports the feed, directly or through anything it imports', () => {
    const entries = walk(join(SRC, 'functions'));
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
    for (const m of FEED_MODULES) expect(reached).not.toContain(m);
  });

  async function surface(feedOn: boolean): Promise<{ routes: string[]; tools: string[] }> {
    if (feedOn) process.env[CHANGE_FEED_ENV] = 'true';
    else delete process.env[CHANGE_FEED_ENV];
    const registrations: string[] = [];
    let mcpHandler: ((req: HttpRequest, ctx: InvocationContext) => Promise<{ jsonBody?: unknown }>) | undefined;
    await jest.isolateModulesAsync(async () => {
      const record = (kind: string) => (name: string, opts: { route?: string; methods?: string[]; handler?: unknown }) => {
        registrations.push(`${kind} ${name} ${opts?.route ?? ''} ${(opts?.methods ?? []).join(',')}`);
        if (name === 'mcpEndpoint') mcpHandler = opts.handler as typeof mcpHandler;
      };
      const app = new Proxy({}, { get: (_t, kind: string) => (kind === 'setup' ? () => undefined : record(kind)) });
      jest.doMock('@azure/functions', () => ({ app }));
      jest.doMock('../services/telemetry.js', () => ({}));
      jest.doMock('../services/authMiddleware.js', () => ({
        authenticateRequest: async () => ({ userId: 'u', session: { userId: 'u', tenantId: 't', email: 'u@fabrikam.com' } }),
      }));
      // functions/index/indexConsole starts the console's retry loop when it
      // loads. With grants off its first sweep reaches for storage and logs
      // after this file has finished, and run in band (one worker, as on a
      // two-core runner) that late log fails the whole run with every test
      // passing. The loop is not what this file checks.
      jest.doMock('../services/indexConsole/retryLoop.js', () => ({
        ...jest.requireActual<object>('../services/indexConsole/retryLoop.js'),
        startIndexConsole: () => undefined,
      }));
      for (const f of walk(join(SRC, 'functions'))) await import(f);
    });
    if (!mcpHandler) throw new Error('mcpEndpoint was not registered');
    const req = {
      method: 'POST',
      headers: new Map<string, string>(),
      json: () => Promise.resolve({ jsonrpc: '2.0', id: 1, method: 'tools/list', params: {} }),
      text: () => Promise.resolve(JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list', params: {} })),
    } as unknown as HttpRequest;
    const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;
    const res = await mcpHandler(req, ctx);
    const tools = ((res.jsonBody as { result?: { tools?: Array<{ name: string }> } }).result?.tools ?? []).map((t) => t.name);
    return { routes: registrations.sort(), tools: tools.sort() };
  }

  it('registers the same routes and lists the same tools with the feed on as off', async () => {
    const off = await surface(false);
    const on = await surface(true);
    delete process.env[CHANGE_FEED_ENV];
    expect(off.tools.length).toBeGreaterThan(20);
    expect(off.routes.length).toBeGreaterThan(20);
    expect(on.tools).toEqual(off.tools);
    expect(on.routes).toEqual(off.routes);
    // The index changes webhook takes calls from other systems and reaches none of the feed's code (the
    // import walk above); its path is fixed by the index's design. These two exact routes are the exception.
    const WEBHOOK = new Set(['http indexChanges api/index/changes POST', 'http indexChangesStatus api/index/changes/{changeId} GET']);
    for (const r of [...on.routes, ...on.tools]) if (!WEBHOOK.has(r.trim())) expect(r).not.toMatch(/change|delta|cursor|reconcile/i);
  }, 120_000);
});
