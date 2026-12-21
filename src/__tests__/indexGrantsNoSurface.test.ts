/**
 * Index grants add no way in. A grant has no route, no tool and no bearer,
 * and nothing a request can reach uses one.
 *
 *  1. No function module, and nothing they import, reaches the code that uses
 *     a grant (grantUse.ts) or counts its operations, followed through every
 *     relative import. The logout route and the index console reach the
 *     grant store, to end a grant and to create one from a person's consent,
 *     and the read-only count of today's operations the console shows, and
 *     nothing more.
 *  2. The code that uses a grant never loads the session store, its MSAL
 *     cache or the sign-in registration's client, so the sync copy has no code
 *     path to a person's session.
 *  3. Every function registers the same names, routes and methods with grants
 *     on as with them off, and tools/list advertises the same tools.
 */
import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import { readdirSync, readFileSync, statSync, existsSync } from 'fs';
import { dirname, join, relative, resolve } from 'path';
import { randomBytes } from 'crypto';
import { INDEX_GRANTS_ENV } from '../services/indexGrants/config.js';

process.env.MCP_SESSION_HMAC_KEY = randomBytes(32).toString('hex');
process.env.MCP_DATA_ENCRYPTION_KEY = randomBytes(32).toString('hex');
process.env.AZURE_TENANT_ID = 'tenant-a';

const SRC = join(__dirname, '..');
const USE_MODULES = ['services/indexGrants/grantUse.ts', 'services/indexGrants/usage.ts'];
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

describe('no route or tool reaches a grant', () => {
  it('no function module reaches the code that uses a grant', () => {
    const entries = walk(join(SRC, 'functions'));
    const reached = reachedFrom(entries);
    expect(reached.length).toBeGreaterThan(entries.length);
    for (const m of USE_MODULES) expect(reached).not.toContain(m);
    // Logout and the console reach the store, the stop record and the read-only count; nothing that opens a grant.
    expect(reached.filter((f) => f.startsWith('services/indexGrants/')).sort()).toEqual([
      'services/indexGrants/config.ts',
      'services/indexGrants/grantRegistration.ts',
      'services/indexGrants/grantStore.ts',
      'services/indexGrants/stopRecord.ts',
      'services/indexGrants/usageCount.ts',
    ]);
  });

  it('the code that uses a grant never loads the session store', () => {
    const reached = reachedFrom([join(SRC, 'services/indexGrants/grantUse.ts')]);
    expect(reached).toContain('services/changeFeed/changeFeed.ts');
    for (const m of SESSION_MODULES) expect(reached).not.toContain(m);
  });

  async function surface(on: boolean): Promise<{ routes: string[]; tools: string[] }> {
    if (on) process.env[INDEX_GRANTS_ENV] = 'true';
    else delete process.env[INDEX_GRANTS_ENV];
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

  it('registers the same routes and lists the same tools with grants on as off', async () => {
    const off = await surface(false);
    const on = await surface(true);
    delete process.env[INDEX_GRANTS_ENV];
    expect(off.tools.length).toBeGreaterThan(20);
    expect(off.routes.length).toBeGreaterThan(20);
    expect(on.tools).toEqual(off.tools);
    expect(on.routes).toEqual(off.routes);
    for (const r of [...on.routes, ...on.tools]) expect(r).not.toMatch(/grant/i);
  }, 120_000);
});
