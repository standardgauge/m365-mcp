/**
 * Chosen sites add no way to the site identity. It has no route, no tool and
 * no bearer, and nothing a request can reach uses it.
 *
 *  1. No function module, and nothing they import, reaches the code that holds
 *     or uses the identity (siteUse, siteGraph, the tripwire, the alert gate,
 *     the label proof), followed through every relative import. The console
 *     route reaches the chosen list and the settings, and nothing more.
 *  2. The code that uses the identity never loads the session store, its MSAL
 *     cache or the sign-in registration's client.
 *  3. Every function registers the same names, routes and methods with chosen
 *     sites on as with them off, and tools/list advertises the same tools.
 *  4. With chosen sites off the console route answers 404 before it reads
 *     anything, the same as a route that doesn't exist.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import { readdirSync, readFileSync, statSync, existsSync } from 'fs';
import { dirname, join, relative, resolve } from 'path';
import { randomBytes } from 'crypto';
import { SITE_INDEX_ENV } from '../services/siteIndex/config.js';

process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
process.env.AZURE_TENANT_ID = 'tenant-a';

const SRC = join(__dirname, '..');
const USE_MODULES = [
  'services/siteIndex/siteUse.ts',
  'services/siteIndex/siteGraph.ts',
  'services/siteIndex/tripwire.ts',
  'services/siteIndex/alertGate.ts',
  'services/siteIndex/labelProof.ts',
];
const SESSION_MODULES = ['services/tableStorage.ts', 'services/tokenCache.ts', 'services/graphClient.ts', 'services/authMiddleware.ts', 'services/agentKeys.ts'];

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

function reachedFrom(entries: string[]): string[] {
  const seen = new Set<string>();
  const stack = [...entries];
  while (stack.length) {
    const f = stack.pop()!;
    if (seen.has(f)) continue;
    seen.add(f);
    stack.push(...importsOf(f));
  }
  return [...seen].map((f) => relative(SRC, f));
}

describe('no route or tool reaches the site identity', () => {
  it('no function module reaches the code that holds or uses the identity', () => {
    const entries = walk(join(SRC, 'functions'));
    const reached = reachedFrom(entries);
    expect(reached.length).toBeGreaterThan(entries.length);
    for (const m of USE_MODULES) expect(reached).not.toContain(m);
    expect(reached.filter((f) => f.startsWith('services/siteIndex/')).sort()).toEqual([
      'services/siteIndex/chosenSites.ts',
      'services/siteIndex/config.ts',
    ]);
  });

  it('the code that uses the identity never loads the session store', () => {
    const reached = reachedFrom([join(SRC, 'services/siteIndex/siteUse.ts')]);
    expect(reached).toContain('services/changeFeed/changeFeed.ts');
    expect(reached).toContain('services/indexBatch.ts');
    for (const m of SESSION_MODULES) expect(reached).not.toContain(m);
  });

  async function surface(on: boolean): Promise<{ routes: string[]; tools: string[] }> {
    if (on) process.env[SITE_INDEX_ENV] = 'true';
    else delete process.env[SITE_INDEX_ENV];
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
      for (const f of walk(join(SRC, 'functions'))) await import(f);
    });
    if (!mcpHandler) throw new Error('mcpEndpoint was not registered');
    const body = { jsonrpc: '2.0', id: 1, method: 'tools/list', params: {} };
    const req = {
      method: 'POST',
      headers: new Map<string, string>(),
      json: () => Promise.resolve(body),
      text: () => Promise.resolve(JSON.stringify(body)),
    } as unknown as HttpRequest;
    const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;
    const res = await mcpHandler(req, ctx);
    const tools = ((res.jsonBody as { result?: { tools?: Array<{ name: string }> } }).result?.tools ?? []).map((t) => t.name);
    return { routes: registrations.sort(), tools: tools.sort() };
  }

  it('registers the same routes and lists the same tools with chosen sites on as off', async () => {
    const off = await surface(false);
    const on = await surface(true);
    delete process.env[SITE_INDEX_ENV];
    expect(off.tools.length).toBeGreaterThan(20);
    expect(off.routes.length).toBeGreaterThan(20);
    expect(on.tools).toEqual(off.tools);
    expect(on.routes).toEqual(off.routes);
    for (const t of on.tools) expect(t).not.toMatch(/site.?identity|indexed.?site/i);
  }, 120_000);

  it('with chosen sites off, the console route answers 404 and reads nothing', async () => {
    delete process.env[SITE_INDEX_ENV];
    let handler: ((req: HttpRequest, ctx: InvocationContext) => Promise<{ status?: number; jsonBody?: unknown }>) | undefined;
    const authenticate = jest.fn();
    await jest.isolateModulesAsync(async () => {
      const app = { http: (_name: string, opts: { handler: typeof handler }) => { handler = opts.handler; } };
      jest.doMock('@azure/functions', () => ({ app }));
      jest.doMock('../services/telemetry.js', () => ({}));
      jest.doMock('../services/authMiddleware.js', () => ({ authenticateConsoleRequest: authenticate, authorizeAdmin: authenticate }));
      await import('../functions/admin/manageIndexedSites.js');
    });
    for (const method of ['GET', 'POST', 'DELETE']) {
      const req = { method, headers: new Map<string, string>(), query: new URLSearchParams(), json: () => Promise.resolve({}) } as unknown as HttpRequest;
      const res = await handler!(req, { error: jest.fn() } as unknown as InvocationContext);
      expect(res.status).toBe(404);
      expect(res.jsonBody).toBeUndefined();
    }
    expect(authenticate).not.toHaveBeenCalled();
  });
});
