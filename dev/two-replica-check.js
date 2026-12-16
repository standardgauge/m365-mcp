#!/usr/bin/env node
/**
 * Two-replica check: sign-in, device-code sign-in, logout and agent-key
 * revocation with consecutive requests landing on different replicas, then one
 * replica killed while requests are running.
 *
 * Local development only. It runs two copies of the compiled server (dist/)
 * as separate processes that share nothing but Table Storage, the way two
 * Container Apps replicas do, behind a round-robin proxy that sends each
 * request to the replica the previous one did not use. Entra and Graph are a
 * shared fake (src/__tests__/fixtures/fakeEntra.ts behind a small HTTP
 * server), so MSAL itself runs unmodified in each replica.
 *
 *   npm ci && npm run build
 *   npx azurite-table --inMemoryPersistence --silent &   # or Azurite on 127.0.0.1:10002
 *   npm run check:two-replica                           # node dev/two-replica-check.js
 *
 * azurite is a pinned devDependency, so `npx azurite-table` runs the copy in
 * node_modules. CI runs the same three steps (the two-replica job in
 * .github/workflows/ci.yml).
 *
 * Prints a report and exits non-zero if a check fails. It is a check of the
 * design, not of Container Apps: the proxy stands in for the platform ingress,
 * and its passive ejection of a dead replica (on a refused connection) is a
 * simplification of what the platform does.
 */
'use strict';

const http = require('http');
const net = require('net');
const { spawn } = require('child_process');
const { randomBytes } = require('crypto');
const { readFileSync } = require('fs');
const { join } = require('path');
const Module = require('module');

const ROOT = join(__dirname, '..');
const MODE = process.argv[2] ?? 'run';
const FRONTEND = 'https://mcp.example.com';

// ── FakeEntra, transpiled from the test fixture so there is one copy ─────────
function loadFakeEntra() {
  const ts = require('typescript');
  const file = join(ROOT, 'src', '__tests__', 'fixtures', 'fakeEntra.ts');
  const out = ts.transpileModule(readFileSync(file, 'utf8'), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
  }).outputText;
  const m = new Module(file);
  m.paths = Module._nodeModulePaths(ROOT);
  m._compile(out, file);
  return m.exports;
}

function readBody(req) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => resolve(Buffer.concat(chunks)));
    req.on('error', reject);
  });
}

function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json' });
  res.end(JSON.stringify(body));
}

// ── Mode: entra — one fake identity platform and Graph for both replicas ─────
async function runEntra() {
  const fx = loadFakeEntra();
  const entra = new fx.FakeEntra();
  entra.devicePendingPolls = Number.MAX_SAFE_INTEGER; // pending until /_ctl/approve
  entra.accessTokenLifetimeSeconds = 3600;
  const grants = {};

  const server = http.createServer(async (req, res) => {
    try {
      const body = (await readBody(req)).toString('utf8');
      const url = new URL(req.url, 'http://entra');
      if (url.pathname === '/msal') {
        const { method, url: target, options, replica } = JSON.parse(body);
        if (method === 'POST' && new URL(target).pathname.endsWith('/oauth2/v2.0/token')) {
          const g = `${new URLSearchParams(options?.body ?? '').get('grant_type')}@${replica}`;
          grants[g] = (grants[g] ?? 0) + 1;
        }
        const r = method === 'GET'
          ? await entra.sendGetRequestAsync(target, options)
          : await entra.sendPostRequestAsync(target, options);
        // The fixture answers interval 0 so the unit suite is fast; one
        // second keeps a long pending poll from spinning.
        if (r.body && typeof r.body === 'object' && 'device_code' in r.body) r.body.interval = 1;
        return sendJson(res, 200, r);
      }
      if (url.pathname === '/_ctl/authorize') {
        const { codeChallenge, nonce } = JSON.parse(body);
        entra.codeChallenge = codeChallenge;
        entra.authorizeNonce = nonce;
        return sendJson(res, 200, { ok: true });
      }
      if (url.pathname === '/_ctl/approve') {
        entra.devicePendingPolls = 0;
        return sendJson(res, 200, { ok: true });
      }
      if (url.pathname === '/_ctl/hold') {
        entra.devicePendingPolls = Number.MAX_SAFE_INTEGER;
        return sendJson(res, 200, { ok: true });
      }
      if (url.pathname === '/_ctl/stats') return sendJson(res, 200, { grants });
      if (url.pathname === '/graph/v1.0/me') {
        return sendJson(res, 200, {
          id: fx.FAKE_USER_OID,
          displayName: 'Adele Vance',
          mail: fx.FAKE_UPN,
          userPrincipalName: fx.FAKE_UPN,
        });
      }
      if (url.pathname === '/graph/v1.0/me/transitiveMemberOf') return sendJson(res, 200, { value: [] });
      return sendJson(res, 404, { error: { code: 'NotFound', message: `fake graph: ${url.pathname}` } });
    } catch (err) {
      return sendJson(res, 500, { error: String(err && err.stack || err) });
    }
  });
  server.listen(Number(process.env.PORT), '127.0.0.1', () => process.send?.('ready'));
}

// ── Mode: replica — the compiled Functions app served by plain node http ─────
async function runReplica() {
  const NAME = process.env.REPLICA;
  const ENTRA = process.env.ENTRA_URL;
  const routes = [];

  const entraPost = async (payload) => {
    const r = await fetch(`${ENTRA}/msal`, { method: 'POST', body: JSON.stringify({ ...payload, replica: NAME }) });
    return r.json();
  };
  const networkClient = {
    sendGetRequestAsync: (url, options) => entraPost({ method: 'GET', url, options }),
    sendPostRequestAsync: (url, options) => entraPost({ method: 'POST', url, options }),
  };

  // Graph goes to the fake too; the SDK calls the global fetch.
  const realFetch = globalThis.fetch;
  globalThis.fetch = (input, init) => {
    const url = typeof input === 'string' ? input : input.url;
    if (url.startsWith('https://graph.microsoft.com/')) {
      const u = new URL(url);
      return realFetch(`${ENTRA}/graph${u.pathname}${u.search}`, init ?? (typeof input === 'string' ? undefined : input));
    }
    return realFetch(input, init);
  };

  const origLoad = Module._load;
  let msal;
  Module._load = function (request, parent, isMain) {
    const m = origLoad.call(this, request, parent, isMain);
    if (request === '@azure/msal-node') {
      if (!msal) {
        const withNet = (c) => ({ ...c, system: { ...c.system, networkClient } });
        class ConfidentialClientApplication extends m.ConfidentialClientApplication {
          constructor(c) { super(withNet(c)); }
        }
        class PublicClientApplication extends m.PublicClientApplication {
          constructor(c) { super(withNet(c)); }
        }
        msal = { ...m, ConfidentialClientApplication, PublicClientApplication };
      }
      return msal;
    }
    if (request === '@azure/functions' && !m.app.__twoReplica) {
      m.app.http = (name, opts) => routes.push({ name, ...opts });
      m.app.__twoReplica = true;
    }
    return m;
  };

  const { HttpRequest, InvocationContext, HttpResponse } = require('@azure/functions');
  const glob = (dir) => require('fs').readdirSync(dir, { withFileTypes: true }).flatMap((e) =>
    e.isDirectory() ? glob(join(dir, e.name)) : e.name.endsWith('.js') ? [join(dir, e.name)] : []);
  for (const f of glob(join(ROOT, 'dist', 'functions'))) require(f);

  const compiled = routes.map((r) => {
    const names = [];
    const src = r.route.split('/').map((seg) => {
      const m = seg.match(/^\{(\*?)(\w+)(\??)\}$/);
      if (!m) return seg.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      names.push(m[2]);
      return m[1] ? '(.*)' : '([^/]+)';
    }).join('/');
    return { ...r, re: new RegExp(`^/${src}$`), names };
  });
  // Literal routes before the SPA catch-all.
  compiled.sort((a, b) => (a.route.includes('{*') ? 1 : 0) - (b.route.includes('{*') ? 1 : 0));

  const server = http.createServer(async (req, res) => {
    const body = await readBody(req);
    const url = new URL(req.url, `http://${req.headers.host}`);
    const route = compiled.find((r) => r.re.test(url.pathname) && (r.methods ?? ['GET']).includes(req.method));
    if (!route) return sendJson(res, 404, { error: 'no route' });
    const params = {};
    const m = url.pathname.match(route.re);
    route.names.forEach((n, i) => { params[n] = m[i + 1]; });
    const headers = {};
    for (const [k, v] of Object.entries(req.headers)) headers[k] = Array.isArray(v) ? v.join(', ') : v;
    const request = new HttpRequest({
      method: req.method,
      url: url.toString(),
      headers,
      params,
      body: body.length ? { string: body.toString('utf8') } : undefined,
    });
    const context = new InvocationContext({
      functionName: route.name,
      invocationId: randomBytes(8).toString('hex'),
      logHandler: (level, ...args) => {
        if (level === 'error' || level === 'warning') console.error(`[${NAME}] ${level}:`, ...args);
      },
    });
    let out;
    try {
      out = await route.handler(request, context);
    } catch (err) {
      return sendJson(res, 500, { error: String(err) });
    }
    if (out instanceof HttpResponse) {
      const text = await out.text();
      const h = Object.fromEntries(out.headers.entries());
      h['x-replica'] = NAME;
      const cookies = out.cookies ?? [];
      if (cookies.length) h['set-cookie'] = cookies.map((c) => `${c.name}=${c.value}`);
      res.writeHead(out.status, h);
      return res.end(text);
    }
    const h = {};
    const src = out.headers ?? {};
    for (const [k, v] of typeof src.entries === 'function' ? src.entries() : Object.entries(src)) h[k.toLowerCase()] = v;
    let payload = out.body ?? '';
    if (out.jsonBody !== undefined) {
      payload = JSON.stringify(out.jsonBody);
      h['content-type'] ??= 'application/json';
    }
    if (out.cookies?.length) {
      h['set-cookie'] = out.cookies.map((c) => `${c.name}=${c.value}${c.maxAge !== undefined ? `; Max-Age=${c.maxAge}` : ''}`);
    }
    h['x-replica'] = NAME;
    res.writeHead(out.status ?? 200, h);
    res.end(typeof payload === 'string' || Buffer.isBuffer(payload) ? payload : JSON.stringify(payload));
  });
  server.listen(Number(process.env.PORT), '127.0.0.1', () => process.send?.('ready'));
}

// ── Mode: run — orchestrator, proxy and the checks ───────────────────────────
function startChild(mode, env, label) {
  const child = spawn(process.execPath, [__filename, mode], {
    env: { ...process.env, ...env },
    stdio: ['ignore', 'inherit', 'pipe', 'ipc'],
  });
  child.stderr.on('data', (d) => { if (process.env.VERBOSE) process.stderr.write(`[${label}] ${d}`); });
  return new Promise((resolve, reject) => {
    child.once('message', (m) => (m === 'ready' ? resolve(child) : reject(new Error(m))));
    child.once('exit', (code) => reject(new Error(`${label} exited ${code} before it was ready`)));
  });
}

// Every replica keeps its state in Table Storage, so with no emulator they all
// fail to start and the report says nothing useful. Say what is missing.
function requireAzurite() {
  return new Promise((resolve, reject) => {
    const sock = net.connect({ host: '127.0.0.1', port: 10002 });
    sock.setTimeout(2000);
    sock.once('connect', () => { sock.end(); resolve(); });
    const fail = () => {
      sock.destroy();
      reject(new Error('no Table Storage on 127.0.0.1:10002; start Azurite first: npx azurite-table --inMemoryPersistence --silent &'));
    };
    sock.once('error', fail);
    sock.once('timeout', fail);
  });
}

async function run() {
  await requireAzurite();
  const fx = loadFakeEntra();
  const base = 47100 + Math.floor(Math.random() * 500);
  const ports = { entra: base, A: base + 1, B: base + 2, proxy: base + 3 };
  const ENTRA = `http://127.0.0.1:${ports.entra}`;
  const shared = {
    // One pair of application keys, as every replica of a revision shares.
    MCP_SESSION_HMAC_KEY: randomBytes(32).toString('hex'),
    MCP_DATA_ENCRYPTION_KEY: randomBytes(32).toString('hex'),
    AZURE_CLIENT_ID: fx.FAKE_CLIENT_ID,
    AZURE_CLIENT_SECRET: 'fake-client-secret',
    AZURE_TENANT_ID: fx.FAKE_TENANT_ID,
    OAUTH_REDIRECT_URI: `${FRONTEND}/api/auth/callback`,
    FRONTEND_URL: `${FRONTEND}/`,
    AZURE_STORAGE_CONNECTION_STRING: 'UseDevelopmentStorage=true',
    ENTRA_URL: ENTRA,
    // The checks send far more than one address's sign-in budget.
    RATE_LIMIT_LOGIN_PER_MINUTE: '0',
    RATE_LIMIT_DEVICE_PER_MINUTE: '0',
    RATE_LIMIT_MCP_PER_MINUTE: '0',
  };
  for (const k of ['AZURE_STORAGE_TABLE_ENDPOINT', 'APPLICATIONINSIGHTS_CONNECTION_STRING', 'AUDIT_LOGS_INGESTION_ENDPOINT']) delete process.env[k];

  const children = {};
  children.entra = await startChild('entra', { ...shared, PORT: ports.entra }, 'entra');
  const startReplica = async (name) => {
    children[name] = await startChild('replica', { ...shared, PORT: ports[name], REPLICA: name }, name);
    backends.find((b) => b.name === name).alive = true;
  };

  // The proxy: strict alternation over live replicas, a refused connection
  // ejects the replica, and a request that dies on a replica is a 502 (no
  // retry, so failures show).
  const backends = [{ name: 'A', port: ports.A, alive: false }, { name: 'B', port: ports.B, alive: false }];
  let next = 0;
  const log = [];
  const proxy = http.createServer(async (req, res) => {
    const body = await readBody(req);
    const live = backends.filter((b) => b.alive);
    if (!live.length) { res.writeHead(503, { 'x-replica': '-' }); return res.end(); }
    const b = live[next++ % live.length];
    const started = Date.now();
    const up = http.request({ host: '127.0.0.1', port: b.port, method: req.method, path: req.url,
      headers: { ...req.headers, host: 'mcp.example.com', 'x-forwarded-proto': 'https', 'x-forwarded-for': '203.0.113.7' } }, (r) => {
      res.writeHead(r.statusCode, r.headers);
      r.pipe(res);
      log.push({ t: started, replica: b.name, status: r.statusCode });
    });
    up.on('error', (err) => {
      if (err.code === 'ECONNREFUSED') b.alive = false;
      log.push({ t: started, replica: b.name, status: 502, err: err.code ?? err.message });
      if (!res.headersSent) { res.writeHead(502, { 'x-replica': b.name, 'x-proxy-error': String(err.code ?? err.message) }); }
      res.end();
    });
    up.end(body);
  });
  await new Promise((r) => proxy.listen(ports.proxy, '127.0.0.1', r));
  await Promise.all([startReplica('A'), startReplica('B')]);

  const P = `http://127.0.0.1:${ports.proxy}`;
  const results = [];
  const check = (name, ok, detail) => {
    results.push({ name, ok, detail });
    console.log(`${ok ? 'PASS' : 'FAIL'}  ${name}${detail ? `  (${detail})` : ''}`);
  };
  const req = async (path, { method = 'GET', headers = {}, body } = {}) => {
    const r = await fetch(P + path, { method, headers, body, redirect: 'manual' });
    const text = await r.text();
    let json = null;
    try { json = JSON.parse(text); } catch { /* not JSON */ }
    const cookies = {};
    for (const c of r.headers.getSetCookie()) {
      const [nv] = c.split(';');
      const i = nv.indexOf('=');
      cookies[nv.slice(0, i)] = nv.slice(i + 1);
    }
    return { status: r.status, replica: r.headers.get('x-replica'), location: r.headers.get('location'), json, cookies };
  };
  const cookieHeader = (jar) => Object.entries(jar).filter(([, v]) => v).map(([k, v]) => `${k}=${v}`).join('; ');
  const browser = { origin: FRONTEND, 'sec-fetch-site': 'same-origin' };
  const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

  async function signIn() {
    const login = await req('/api/auth/login');
    const authorize = new URL(login.location);
    await fetch(`${ENTRA}/_ctl/authorize`, { method: 'POST', body: JSON.stringify({
      codeChallenge: authorize.searchParams.get('code_challenge'), nonce: authorize.searchParams.get('nonce') }) });
    const cb = await req(`/api/auth/callback?code=${encodeURIComponent(fx.fakeAuthCode(fx.FAKE_USER_OID))}&state=${authorize.searchParams.get('state')}`,
      { headers: { cookie: cookieHeader(login.cookies) } });
    return { login, cb, jar: cb.cookies, token: cb.cookies.mcp_session };
  }
  const me = (token) => req('/api/auth/me', { headers: { authorization: `Bearer ${token}` } });

  console.log(`two-replica check: replicas A=:${ports.A} B=:${ports.B} behind proxy :${ports.proxy}\n`);

  // 1. Browser sign-in: /login on one replica, /callback on the other.
  const s1 = await signIn();
  check('sign-in: /api/auth/login answered 302 to the authorize endpoint',
    s1.login.status === 302 && /\/oauth2\/v2\.0\/authorize/.test(s1.login.location), `replica ${s1.login.replica}`);
  check('sign-in: /api/auth/callback on the other replica redeemed the code (PKCE + nonce from cookies)',
    s1.cb.status === 302 && !!s1.token && s1.cb.replica !== s1.login.replica, `login ${s1.login.replica} -> callback ${s1.cb.replica}, status ${s1.cb.status}`);
  const meA = await me(s1.token);
  const meB = await me(s1.token);
  check('sign-in: the new session authenticates on both replicas',
    meA.status === 200 && meB.status === 200 && meA.replica !== meB.replica, `${meA.replica}=${meA.status} ${meB.replica}=${meB.status}`);

  // 2. Device code: start on one replica, approve, the session lands in storage.
  const grants = async () => (await (await fetch(`${ENTRA}/_ctl/stats`)).json()).grants;
  const before = await grants();
  const dev = await req('/api/auth/device');
  check('device code: /api/auth/device returned a user code', dev.status === 200 && dev.json?.userCode === 'FAKE-CODE', `replica ${dev.replica}`);
  await sleep(1500);
  await fetch(`${ENTRA}/_ctl/approve`, { method: 'POST' });
  let devOk = false;
  for (let i = 0; i < 20 && !devOk; i++) {
    await sleep(500);
    devOk = await auditRows('auth.device_login', 'allowed') >= 1;
  }
  const now = await grants();
  const polls = (r) => (now[`device_code@${r}`] ?? 0) - (before[`device_code@${r}`] ?? 0);
  const other = dev.replica === 'A' ? 'B' : 'A';
  check('device code: the starting replica polled Entra and stored a session (audit auth.device_login allowed)',
    devOk && polls(dev.replica) > 0 && polls(other) === 0, `device_code polls: ${dev.replica}=${polls(dev.replica)} ${other}=${polls(other)}`);
  await fetch(`${ENTRA}/_ctl/hold`, { method: 'POST' });

  // 3. Agent key: mint on one replica, use on both, revoke on one, refused on the other.
  const consoleJar = { mcp_session: s1.jar.mcp_session, mcp_console: s1.jar.mcp_console };
  const mint = await req('/api/manage/agent-keys', { method: 'POST',
    headers: { ...browser, cookie: cookieHeader(consoleJar), 'content-type': 'application/json' },
    body: JSON.stringify({ label: 'two-replica check', services: ['mail'], expiresInDays: 7, reminder: false }) });
  const key = mint.json?.key;
  check('agent key: minted', mint.status === 200 || mint.status === 201 ? !!key : false, `replica ${mint.replica}, status ${mint.status}${key ? '' : ` ${JSON.stringify(mint.json)}`}`);
  if (key) {
    const k1 = await me(key);
    const k2 = await me(key);
    check('agent key: authenticates on both replicas', k1.status === 200 && k2.status === 200 && k1.replica !== k2.replica,
      `${k1.replica}=${k1.status} ${k2.replica}=${k2.status}`);
    const revoke = await req(`/api/manage/agent-keys?keyId=${encodeURIComponent(mint.json.keyId)}`, { method: 'DELETE',
      headers: { ...browser, cookie: cookieHeader(consoleJar) } });
    const r1 = await me(key);
    const r2 = await me(key);
    check('agent key: revoked on one replica, refused on the next request on the other, and on the first',
      revoke.status === 200 && r1.status === 401 && r2.status === 401 && r1.replica !== revoke.replica,
      `revoke on ${revoke.replica}=${revoke.status}; then ${r1.replica}=${r1.status} ${r2.replica}=${r2.status}`);
  }

  // 4. Logout: both replicas hold the session in memory, logout on one.
  await me(s1.token); await me(s1.token);
  const out = await req('/api/auth/logout', { method: 'POST', headers: { ...browser, cookie: cookieHeader(consoleJar) } });
  const t0 = Date.now();
  const after = [];
  let refusedOnOther = null;
  let refusedOnSame = null;
  while (Date.now() - t0 < 40_000 && (refusedOnOther === null || refusedOnSame === null)) {
    const r = await me(s1.token);
    after.push(r);
    if (r.status === 401) {
      if (r.replica !== out.replica && refusedOnOther === null) refusedOnOther = Date.now() - t0;
      if (r.replica === out.replica && refusedOnSame === null) refusedOnSame = Date.now() - t0;
    }
    await sleep(1000);
  }
  const servedAfter = after.filter((r) => r.status === 200).map((r) => r.replica);
  check('logout: the logging-out replica refuses the session at once',
    out.status === 303 && refusedOnSame !== null && refusedOnSame < 2000, `logout on ${out.replica}=${out.status}, refused there after ${refusedOnSame} ms`);
  check('logout: the other replica refuses it within SESSION_REVALIDATE_MS (30 s)',
    refusedOnOther !== null && refusedOnOther <= 31_000,
    `refused on the other replica after ${refusedOnOther} ms; ${servedAfter.length} request(s) still served meanwhile, all on ${[...new Set(servedAfter)].join(',') || '-'}`);

  // 5. Kill one replica under load, with a device-code sign-in in flight on it.
  const s2 = await signIn();
  check('kill: fresh sign-in for the load', s2.cb.status === 302 && !!s2.token, `login ${s2.login.replica} -> callback ${s2.cb.replica}`);
  let devOnB = null;
  for (let i = 0; i < 3 && !devOnB; i++) {
    const d = await req('/api/auth/device');
    if (d.replica === 'B') devOnB = d;
  }
  const deviceRowsBefore = await auditRows('auth.device_login', 'allowed');
  log.length = 0;
  const loadStart = Date.now();
  const LOAD_MS = 12_000;
  const KILL_AT = 4_000;
  let killedAt = null;
  const workers = Array.from({ length: 8 }, async () => {
    while (Date.now() - loadStart < LOAD_MS) {
      try { await me(s2.token); } catch { /* counted by the proxy log */ }
    }
  });
  setTimeout(() => { killedAt = Date.now(); children.B.kill('SIGKILL'); }, KILL_AT);
  await Promise.all(workers);
  await fetch(`${ENTRA}/_ctl/approve`, { method: 'POST' });
  await sleep(4000);
  const deviceRowsAfter = await auditRows('auth.device_login', 'allowed');

  const pre = log.filter((e) => e.t < killedAt);
  const postKill = log.filter((e) => e.t >= killedAt);
  const failed = log.filter((e) => e.status !== 200);
  const firstAfter = postKill.findIndex((e) => e.status === 200);
  const summary = (xs) => {
    const c = {};
    for (const e of xs) { const k = `${e.replica}:${e.status}${e.err ? `/${e.err}` : ''}`; c[k] = (c[k] ?? 0) + 1; }
    return Object.entries(c).map(([k, v]) => `${k} x${v}`).join(', ');
  };
  console.log(`\n  load: ${log.length} requests over ${LOAD_MS / 1000} s, 8 concurrent; B killed with SIGKILL at +${KILL_AT / 1000} s`);
  console.log(`  before kill: ${summary(pre)}`);
  console.log(`  after kill:  ${summary(postKill)}`);
  console.log(`  failed requests: ${failed.length} (${summary(failed) || 'none'}); first success after the kill was request #${firstAfter + 1} after it\n`);
  check('kill: both replicas served before the kill', pre.some((e) => e.replica === 'A' && e.status === 200) && pre.some((e) => e.replica === 'B' && e.status === 200));
  check('kill: only requests that were on B or sent to it before ejection failed',
    failed.every((e) => e.replica === 'B') && failed.length <= 16, `${failed.length} failed, at most 8 in flight + 8 routed before ejection`);
  const tail = postKill.filter((e) => e.t >= killedAt + 500);
  check('kill: every request after ejection succeeded on A with the same session',
    tail.length > 0 && tail.every((e) => e.replica === 'A' && e.status === 200), `${tail.length} requests`);
  check('kill: a device-code sign-in started on B is lost with it (expected; the user starts again)',
    devOnB !== null && deviceRowsAfter === deviceRowsBefore, devOnB ? `rows ${deviceRowsBefore} -> ${deviceRowsAfter}` : 'no device flow landed on B');

  // 6. The replacement starts with empty memory and serves the session from storage.
  await startReplica('B');
  const r1 = await me(s2.token);
  const r2 = await me(s2.token);
  check('replacement: a fresh B serves the existing session from storage',
    [r1, r2].every((r) => r.status === 200) && new Set([r1.replica, r2.replica]).size === 2, `${r1.replica}=${r1.status} ${r2.replica}=${r2.status}`);

  for (const c of Object.values(children)) c.kill('SIGKILL');
  proxy.close();
  const failedChecks = results.filter((r) => !r.ok);
  console.log(`\n${results.length - failedChecks.length}/${results.length} checks passed`);
  process.exit(failedChecks.length ? 1 : 0);
}

let auditClient;
async function auditRows(operation, result) {
  const { TableClient } = require('@azure/data-tables');
  auditClient ??= TableClient.fromConnectionString('UseDevelopmentStorage=true', 'auditLog', { allowInsecureConnection: true });
  let n = 0;
  for await (const row of auditClient.listEntities()) {
    if ((row.operation ?? row.Operation) === operation && (row.result ?? row.Result) === result) n++;
  }
  return n;
}

({ entra: runEntra, replica: runReplica, run })[MODE]().catch((err) => {
  console.error(err);
  process.exit(2);
});
