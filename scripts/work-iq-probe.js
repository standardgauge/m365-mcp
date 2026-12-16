#!/usr/bin/env node
/**
 * work-iq-probe.js: measure whether Microsoft's Work IQ `retrieve` tool can
 * serve as a mail search backend for this server.
 *
 * Work IQ searches the signed-in user's mail and files and returns grounding
 * passages with source metadata. This server can only use such a result if it
 * can turn it into a Graph message id and read that message itself, as the
 * same person, so that its own rules (services, read-only, deny lists, label
 * gate) apply before anything reaches an agent. Microsoft's documentation does
 * not say which result field carries that id. This probe finds out, and
 * records what a run of calls costs in time and, as far as the API shows it,
 * in money.
 *
 * For every email result it collects each field that could hold the message id
 * (entityUrl, resourceId, messageId, webUrl), in the form given and in
 * base64url form, and reads each candidate through this server's read_message
 * with an agent key belonging to the same person as the Work IQ token. A read
 * that succeeds is checked against the result's own metadata (web link,
 * internet message id, timestamp) where the result carries any.
 *
 * It prints numbers only. Queries, passages, titles, subjects, senders, bodies
 * and ids never reach stdout, stderr or the report file: each message read is
 * reduced to a handful of comparisons and dropped. It stops after a set number
 * of retrieve calls (default and ceiling 100) and at the first refusal,
 * throttle or policy error, since each retrieve call may be billed.
 *
 * Nothing in the server uses this script; it changes no tool and no setting.
 * Running it for real: docs/work-iq-probe.md.
 *
 *   Replay (no network):
 *     node scripts/work-iq-probe.js --replay scripts/work-iq-probe.replay.json
 *
 *   Live:
 *     WORKIQ_TOKEN=eyJ... PROBE_AGENT_KEY=m365k_... \
 *       node scripts/work-iq-probe.js --live https://mcp.example.com --queries queries.txt [--max-calls 100]
 *
 * Options:
 *   --max-calls N         retrieve calls to make, 1 to 100 (default 100)
 *   --results-per-call N  email results examined per call, 1 to 25 (default 5)
 *   --report FILE         also write the numbers as JSON
 *
 * Exit 0 when the run completed its calls; 1 when a preflight check failed or
 * the run stopped early; 2 on usage.
 */
'use strict';

const { WRITE_TOOLS } = require('./post-deploy-smoke.js');

const WORKIQ_URL = 'https://workiq.svc.cloud.microsoft/mcp';
const WORKIQ_SCOPE = 'WorkIQAgent.Ask';
/** Work IQ requires MCP-Protocol-Version: 2025-06-18 on every request. */
const WORKIQ_PROTOCOL_VERSION = '2025-06-18';
const RETRIEVAL_KEY = 'application/vnd.ms-workiq.retrieval';
const MAX_CALLS = 100;
const MAX_RESULTS_PER_CALL = 25;

/** The fields that might carry a Graph message id, in the order reported. */
const SOURCES = ['entityUrl', 'resourceId', 'messageId', 'webUrl'];
const FORMS = ['raw', 'base64url'];

/** Keys or headers that could carry a cost. Matched case-insensitively. */
const COST_RE = /credit|usage|billing|cost|consum|meter/i;

/** Error buckets for a failed read. Only the bucket name is ever reported. */
const READ_ERRORS = [
  ['not_found', /not ?found|ErrorItemNotFound|does not exist|404/i],
  ['invalid_id', /invalid|malformed|not permitted in a resource identifier|must be a non-empty string|ErrorInvalidIdMalformed/i],
  ['refused', /deny list|restricted|label|read-only|not permitted for this agent key|disabled/i],
  ['session', /Session expired|re-authenticate/i],
];

class UsageError extends Error {}

// ---------------------------------------------------------------- arguments

function parseArgs(argv) {
  const opts = { maxCalls: MAX_CALLS, resultsPerCall: 5 };
  const int = (name, v, lo, hi) => {
    const n = Number(v);
    if (!Number.isInteger(n) || n < lo || n > hi) throw new UsageError(`${name} must be an integer from ${lo} to ${hi}`);
    return n;
  };
  for (let i = 0; i < argv.length; i++) {
    const a = argv[i];
    const next = () => {
      if (i + 1 >= argv.length) throw new UsageError(`${a} needs a value`);
      return argv[++i];
    };
    if (a === '--replay') opts.replay = next();
    else if (a === '--live') opts.live = next();
    else if (a === '--queries') opts.queries = next();
    else if (a === '--max-calls') opts.maxCalls = int(a, next(), 1, MAX_CALLS);
    else if (a === '--results-per-call') opts.resultsPerCall = int(a, next(), 1, MAX_RESULTS_PER_CALL);
    else if (a === '--report') opts.report = next();
    else throw new UsageError(`unknown argument ${a}`);
  }
  if (!opts.replay === !opts.live) throw new UsageError('give exactly one of --replay FILE or --live BASE_URL');
  if (opts.live && !/^https:\/\//.test(opts.live)) throw new UsageError('--live takes the server\'s https:// base URL');
  if (opts.live && !opts.queries) throw new UsageError('--live needs --queries FILE');
  return opts;
}

/** One query per line; blank lines and lines starting with # are skipped. */
function parseQueries(text) {
  return String(text).split(/\r?\n/).map((l) => l.trim()).filter((l) => l && !l.startsWith('#'));
}

// ---------------------------------------------------------------- token

/** The payload of a JWT, unverified. The probe reads claims, it trusts none. */
function jwtClaims(token) {
  const parts = String(token).split('.');
  if (parts.length !== 3) return null;
  try {
    return JSON.parse(Buffer.from(parts[1], 'base64url').toString('utf8'));
  } catch {
    return null;
  }
}

/** Problems with the Work IQ token that would make every call fail. */
function tokenProblems(claims, nowMs) {
  if (!claims) return ['WORKIQ_TOKEN is not a JWT the probe can read'];
  const out = [];
  if (typeof claims.oid !== 'string' || !claims.oid) out.push('the token has no oid claim');
  const scopes = String(claims.scp ?? '').split(' ');
  if (!scopes.includes(WORKIQ_SCOPE)) out.push(`the token's scp claim lacks ${WORKIQ_SCOPE}`);
  if (typeof claims.exp === 'number' && claims.exp * 1000 < nowMs + 5 * 60_000) {
    out.push('the token expires within five minutes; get a fresh one');
  }
  return out;
}

// ---------------------------------------------------------------- MCP over HTTP

/** A JSON-RPC response from a plain JSON body or a text/event-stream body. */
function parseRpcBody(text, id) {
  const t = String(text).trim();
  if (t.startsWith('{') || t.startsWith('[')) {
    const j = JSON.parse(t);
    return Array.isArray(j) ? j.find((m) => m && m.id === id) ?? null : j;
  }
  for (const block of t.split(/\r?\n\r?\n/)) {
    const data = block.split(/\r?\n/).filter((l) => l.startsWith('data:')).map((l) => l.slice(5).trimStart()).join('\n');
    if (!data) continue;
    let msg;
    try { msg = JSON.parse(data); } catch { continue; }
    if (msg && msg.id === id) return msg;
  }
  return null;
}

/**
 * A minimal streamable-HTTP MCP client. Returns { status, headers, msg, ms }
 * for each request; never throws on an HTTP or JSON-RPC error. Given a
 * protocolVersion, it sends MCP-Protocol-Version on every request.
 */
function mcpClient({ url, bearer, fetchImpl, clock, protocolVersion = null }) {
  let sessionId = null;
  let nextId = 0;
  async function send(method, params, notification = false) {
    const id = notification ? undefined : ++nextId;
    const headers = {
      authorization: `Bearer ${bearer}`,
      'content-type': 'application/json',
      accept: 'application/json, text/event-stream',
    };
    if (protocolVersion) headers['mcp-protocol-version'] = protocolVersion;
    if (sessionId) headers['mcp-session-id'] = sessionId;
    const body = JSON.stringify({ jsonrpc: '2.0', ...(notification ? {} : { id }), method, ...(params ? { params } : {}) });
    const t0 = clock();
    let res;
    try {
      res = await fetchImpl(url, { method: 'POST', headers, body, redirect: 'manual', signal: AbortSignal.timeout(120_000) });
    } catch (err) {
      return { status: 0, headers: new Map(), msg: null, ms: clock() - t0, transport: err instanceof Error ? err.name : 'error' };
    }
    const text = await res.text();
    const ms = clock() - t0;
    const sid = res.headers.get('mcp-session-id');
    if (sid) sessionId = sid;
    let msg = null;
    if (!notification) {
      try { msg = parseRpcBody(text, id); } catch { msg = null; }
    }
    return { status: res.status, headers: res.headers, msg, ms };
  }
  return {
    send,
    request: (method, params) => send(method, params),
    notify: (method, params) => send(method, params, true),
  };
}

// ---------------------------------------------------------------- results

/** The retrieval payload of a retrieve tool result, or null. */
function retrievalPayload(result) {
  const sc = result?.structuredContent;
  if (!sc || typeof sc !== 'object') return null;
  const p = sc[RETRIEVAL_KEY];
  return p && typeof p === 'object' ? p : null;
}

/** True for a result that describes an email, not a file, chat or meeting. */
function isEmailResult(r) {
  if (!r || typeof r !== 'object') return false;
  if (r.chatId || r.channelId || r.teamId) return false;
  if (r.resourceMetadata && typeof r.resourceMetadata === 'object' && r.resourceMetadata.email) return true;
  if (typeof r.entityType === 'string' && /mail|message/i.test(r.entityType)) return true;
  return typeof r.entityUrl === 'string' && /\/messages\/[^/]+$/.test(r.entityUrl);
}

/** The message id an Outlook web link carries, from ?ItemID= or /id/<id>. */
function itemIdFromWebUrl(webUrl) {
  if (typeof webUrl !== 'string') return null;
  let u;
  try { u = new URL(webUrl); } catch { return null; }
  for (const [k, v] of u.searchParams) {
    if (k.toLowerCase() === 'itemid' && v) return v;
  }
  const m = u.pathname.match(/\/id\/([^/]+)\/?$/);
  if (m) {
    try { return decodeURIComponent(m[1]); } catch { return null; }
  }
  return null;
}

/** The last segment of a Graph path ending in /messages/<id>. */
function idFromEntityUrl(entityUrl) {
  if (typeof entityUrl !== 'string') return null;
  const m = entityUrl.split('?')[0].match(/\/messages\/([^/]+)$/);
  if (!m) return null;
  try { return decodeURIComponent(m[1]); } catch { return null; }
}

/** Standard base64 to base64url, the alphabet Graph REST ids use. */
function toBase64Url(id) {
  return /[+/]/.test(id) ? id.replace(/\+/g, '-').replace(/\//g, '_') : null;
}

/**
 * Every candidate id in a result: [{ source, form, value }]. Missing sources
 * produce nothing; a base64url form appears only where it differs.
 */
function candidates(r) {
  const raw = {
    entityUrl: idFromEntityUrl(r.entityUrl),
    resourceId: typeof r.resourceId === 'string' && r.resourceId ? r.resourceId : null,
    messageId: typeof r.messageId === 'string' && r.messageId ? r.messageId : null,
    webUrl: itemIdFromWebUrl(r.webUrl),
  };
  const out = [];
  for (const source of SOURCES) {
    const value = raw[source];
    if (!value) continue;
    out.push({ source, form: 'raw', value });
    const b64u = toBase64Url(value);
    if (b64u) out.push({ source, form: 'base64url', value: b64u });
  }
  return out;
}

/**
 * What an id looks like, without saying what it is: an Outlook REST id
 * (base64 of an Exchange item id, which starts AAMk or AQMk), an RFC 5322
 * internet message id (<local@domain>), or something else.
 */
function idShape(v) {
  if (/^<[^<>\s]+@[^<>\s]+>$/.test(v)) return 'internetMessageId';
  if (/^A[AQ]Mk[A-Za-z0-9+/_=-]+$/.test(v)) return 'graphId';
  return 'other';
}

/** Normalised ItemID of an Outlook link, for comparison only. */
function linkKey(link) {
  const id = itemIdFromWebUrl(link);
  return id ? id.replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '') : null;
}

/** Timestamps a result's metadata carries, as epoch ms. */
function resultTimes(r) {
  const out = [];
  const walk = (o, depth) => {
    if (!o || typeof o !== 'object' || depth > 3) return;
    for (const [k, v] of Object.entries(o)) {
      if (typeof v === 'string' && /time|date/i.test(k)) {
        const t = Date.parse(v);
        if (!Number.isNaN(t)) out.push(t);
      } else if (v && typeof v === 'object') walk(v, depth + 1);
    }
  };
  walk(r.resourceMetadata, 0);
  return out;
}

/** internetMessageId in a result's email metadata, if any. */
function resultInternetMessageId(r) {
  const e = r.resourceMetadata && typeof r.resourceMetadata === 'object' ? r.resourceMetadata.email : null;
  const v = e && typeof e === 'object' ? e.internetMessageId : null;
  return typeof v === 'string' && v ? v : null;
}

/**
 * Whether a message that was read is the one the result described. Returns
 * 'match', 'mismatch' or 'unchecked' (the result carried nothing to compare).
 * The message is reduced here and not kept.
 */
function corroborate(r, msg) {
  const checks = [];
  const rl = linkKey(r.webUrl);
  const ml = linkKey(msg.webLink);
  if (rl && ml) checks.push(rl === ml);
  const rimid = resultInternetMessageId(r);
  if (rimid && typeof msg.internetMessageId === 'string') checks.push(rimid === msg.internetMessageId);
  const times = resultTimes(r);
  const msgTimes = [msg.receivedDateTime, msg.sentDateTime].map((v) => Date.parse(v)).filter((t) => !Number.isNaN(t));
  if (times.length && msgTimes.length) checks.push(times.some((t) => msgTimes.some((m) => Math.abs(t - m) <= 60_000)));
  if (checks.length === 0) return 'unchecked';
  return checks.every(Boolean) ? 'match' : 'mismatch';
}

/** Numeric values under keys that look like cost, as [path, number]. */
function costFields(o, path = '', out = [], depth = 0) {
  if (!o || typeof o !== 'object' || depth > 6) return out;
  for (const [k, v] of Object.entries(o)) {
    const p = path ? `${path}.${k}` : k;
    if (typeof v === 'number' && Number.isFinite(v) && COST_RE.test(k)) out.push([p, v]);
    else if (typeof v === 'string' && COST_RE.test(k) && /^-?\d+(\.\d+)?$/.test(v.trim())) out.push([p, Number(v)]);
    else if (v && typeof v === 'object' && k !== 'results') costFields(v, p, out, depth + 1);
  }
  return out;
}

/** A short code safe to print: letters, digits and . _ - only. */
function safeCode(v) {
  return typeof v === 'string' && /^[A-Za-z0-9_.-]{1,64}$/.test(v) ? v : null;
}

function readErrorBucket(text) {
  for (const [name, re] of READ_ERRORS) if (re.test(text)) return name;
  return 'other';
}

function toolText(result) {
  return (result?.content ?? []).map((c) => (c && typeof c.text === 'string' ? c.text : '')).join('\n');
}

// ---------------------------------------------------------------- stats

function stats(values) {
  if (values.length === 0) return { n: 0 };
  const s = [...values].sort((a, b) => a - b);
  const pct = (p) => s[Math.min(s.length - 1, Math.ceil((p / 100) * s.length) - 1)];
  const round = (x) => Math.round(x);
  return {
    n: s.length,
    min: round(s[0]),
    p50: round(pct(50)),
    p95: round(pct(95)),
    max: round(s[s.length - 1]),
    mean: round(s.reduce((a, b) => a + b, 0) / s.length),
  };
}

// ---------------------------------------------------------------- the run

/**
 * Run the probe. Everything it returns is a count, a duration, a cost figure,
 * a field name or a fixed code; nothing from a query, a passage or a message.
 */
async function runProbe({ baseUrl, workiqUrl = WORKIQ_URL, workiqToken, agentKey, queries, maxCalls = MAX_CALLS,
  resultsPerCall = 5, fetchImpl = fetch, clock = () => performance.now(), now = () => Date.now() }) {
  const out = {
    preflight: [],
    stoppedEarly: null,
    window: { startUtc: null, endUtc: null },
    retrieve: { attempted: 0, completed: 0, failed: 0, errorCodes: {}, results: 0, emailResults: 0, otherResults: 0, examined: 0 },
    latencyMs: { retrieve: [], read: [] },
    reads: { attempted: 0, ok: 0, errors: {} },
    mapping: {},
    examined: { anyMapped: 0, anyMatched: 0, noCandidate: 0 },
    cost: { shown: {}, headers: {} },
  };
  for (const s of SOURCES) for (const f of FORMS) out.mapping[`${s}:${f}`] = { present: 0, readOk: 0, match: 0, mismatch: 0, unchecked: 0, idRoundTrips: 0 };
  out.shapes = Object.fromEntries(SOURCES.map((s) => [s, { graphId: 0, internetMessageId: 0, other: 0 }]));
  const fail = (name) => out.preflight.push({ name, ok: false });
  const pass = (name) => out.preflight.push({ name, ok: true });
  const bump = (obj, k) => { obj[k] = (obj[k] ?? 0) + 1; };

  // 1. Preflight, all before the first billable call.
  const claims = jwtClaims(workiqToken);
  const problems = tokenProblems(claims, now());
  if (problems.length) {
    for (const p of problems) fail(p);
    return finish();
  }
  pass('Work IQ token carries an oid and the WorkIQAgent.Ask scope');

  const base = baseUrl.replace(/\/+$/, '');
  let me;
  try {
    const res = await fetchImpl(`${base}/api/auth/me`, { headers: { authorization: `Bearer ${agentKey}` }, signal: AbortSignal.timeout(60_000) });
    me = res.status === 200 ? await res.json() : null;
  } catch {
    me = null;
  }
  if (!me || typeof me.userId !== 'string') {
    fail('the server did not resolve PROBE_AGENT_KEY to a user (GET /api/auth/me)');
    return finish();
  }
  if (me.userId !== claims.oid) {
    fail('the agent key and the Work IQ token belong to different people');
    return finish();
  }
  pass('agent key and Work IQ token belong to the same person');

  const server = mcpClient({ url: `${base}/api/mcp`, bearer: agentKey, fetchImpl, clock });
  const list = await server.request('tools/list');
  const names = new Set((list.msg?.result?.tools ?? []).map((t) => t.name));
  if (!names.has('read_message')) {
    fail('the agent key cannot call read_message (mail must be enabled for the key)');
    return finish();
  }
  if (WRITE_TOOLS.some((t) => names.has(t))) {
    fail('the agent key can write; mint a read-only mail key for the probe');
    return finish();
  }
  pass('agent key is read-only and can call read_message');

  const wiq = mcpClient({ url: workiqUrl, bearer: workiqToken, fetchImpl, clock, protocolVersion: WORKIQ_PROTOCOL_VERSION });
  const init = await wiq.request('initialize', {
    protocolVersion: WORKIQ_PROTOCOL_VERSION, capabilities: {}, clientInfo: { name: 'm365-mcp-work-iq-probe', version: '1' },
  });
  if (init.status !== 200 || !init.msg?.result) {
    fail(`Work IQ initialize failed (HTTP ${init.status})`);
    return finish();
  }
  // The header the client sends is pinned, so the version Work IQ negotiates
  // has to be that one; anything else and every later request would be wrong.
  if (init.msg.result.protocolVersion !== WORKIQ_PROTOCOL_VERSION) {
    fail(`Work IQ negotiated a protocol version other than ${WORKIQ_PROTOCOL_VERSION}`);
    return finish();
  }
  await wiq.notify('notifications/initialized');
  const wlist = await wiq.request('tools/list');
  if (!(wlist.msg?.result?.tools ?? []).some((t) => t.name === 'retrieve')) {
    fail(`Work IQ tools/list has no retrieve tool (HTTP ${wlist.status})`);
    return finish();
  }
  pass('Work IQ lists retrieve');

  // 2. The calls.
  const readCache = new Map();
  async function readOnce(id) {
    if (readCache.has(id)) return readCache.get(id);
    out.reads.attempted++;
    const r = await server.request('tools/call', { name: 'read_message', arguments: { messageId: id } });
    out.latencyMs.read.push(r.ms);
    let outcome;
    const result = r.msg?.result;
    if (r.status !== 200 || !result) {
      outcome = { ok: false, bucket: r.status === 0 ? 'transport' : `http_${r.status}` };
    } else if (result.isError) {
      outcome = { ok: false, bucket: readErrorBucket(toolText(result)) };
    } else {
      let msg = null;
      try { msg = JSON.parse(toolText(result)); } catch { msg = null; }
      outcome = msg && typeof msg === 'object'
        ? { ok: true, msgId: msg.id, webLink: msg.webLink, internetMessageId: msg.internetMessageId,
          receivedDateTime: msg.receivedDateTime, sentDateTime: msg.sentDateTime }
        : { ok: false, bucket: 'not_json' };
    }
    if (outcome.ok) out.reads.ok++;
    else bump(out.reads.errors, outcome.bucket);
    readCache.set(id, outcome);
    return outcome;
  }

  out.window.startUtc = new Date(now()).toISOString();
  for (let i = 0; i < maxCalls; i++) {
    const query = queries[i % queries.length];
    out.retrieve.attempted++;
    const r = await wiq.request('tools/call', {
      name: 'retrieve',
      arguments: { query, strategy: 'grounding', capabilities: [{ name: 'Email' }] },
    });
    out.latencyMs.retrieve.push(r.ms);
    for (const [k, v] of r.headers.entries()) {
      if (COST_RE.test(k) && /^-?\d+(\.\d+)?$/.test(String(v).trim())) {
        out.cost.headers[k] = (out.cost.headers[k] ?? 0) + Number(v);
      }
    }
    const result = r.msg?.result;
    const payload = retrievalPayload(result);
    if (r.status === 401 || r.status === 403 || r.status === 429) {
      out.retrieve.failed++;
      bump(out.retrieve.errorCodes, `http_${r.status}`);
      out.stoppedEarly = r.status === 429 ? 'throttled (HTTP 429)' : `refused (HTTP ${r.status}); check consent, billing policy and Work IQ MCP policy`;
      break;
    }
    if (r.status !== 200 || !result || result.isError || !payload || payload.stoppedReason === 'error') {
      out.retrieve.failed++;
      const code = safeCode(payload?.errorCode) ?? (r.status !== 200 ? `http_${r.status}` : r.msg?.error ? `rpc_${r.msg.error.code}` : 'error');
      bump(out.retrieve.errorCodes, code);
      // Every failed call ends the run. A policy denial rarely carries
      // recoveryAction or retryAfterSeconds, and the next call may be billed
      // just the same, so nothing here is retried.
      out.stoppedEarly = payload?.recoveryAction || payload?.retryAfterSeconds !== undefined
        ? `Work IQ asked the caller to stop (${code})`
        : `Work IQ returned an error (${code}); not retried`;
      break;
    }
    out.retrieve.completed++;
    for (const [p, v] of costFields(payload)) out.cost.shown[p] = (out.cost.shown[p] ?? 0) + v;
    for (const [p, v] of costFields(result._meta ?? {}, '_meta')) out.cost.shown[p] = (out.cost.shown[p] ?? 0) + v;

    const results = Array.isArray(payload.results) ? payload.results : [];
    out.retrieve.results += results.length;
    const emails = results.filter(isEmailResult);
    out.retrieve.emailResults += emails.length;
    out.retrieve.otherResults += results.length - emails.length;

    for (const er of emails.slice(0, resultsPerCall)) {
      out.retrieve.examined++;
      const cands = candidates(er);
      if (cands.length === 0) {
        out.examined.noCandidate++;
        continue;
      }
      let anyOk = false;
      let anyMatch = false;
      for (const c of cands) {
        if (c.form === 'raw') bump(out.shapes[c.source], idShape(c.value));
        const m = out.mapping[`${c.source}:${c.form}`];
        m.present++;
        const read = await readOnce(c.value);
        if (!read.ok) continue;
        m.readOk++;
        anyOk = true;
        if (read.msgId === c.value) m.idRoundTrips++;
        const verdict = corroborate(er, read);
        m[verdict]++;
        if (verdict === 'match') anyMatch = true;
      }
      if (anyOk) out.examined.anyMapped++;
      if (anyMatch) out.examined.anyMatched++;
    }
  }
  out.window.endUtc = new Date(now()).toISOString();
  return finish();

  function finish() {
    return {
      ...out,
      latencyMs: { retrieve: stats(out.latencyMs.retrieve), read: stats(out.latencyMs.read) },
      preflightFailed: out.preflight.some((c) => !c.ok),
    };
  }
}

// ---------------------------------------------------------------- report

/** The field that mapped the most examined results, or null. */
function bestSource(mapping) {
  let best = null;
  for (const [k, m] of Object.entries(mapping)) {
    const score = m.match * 1000 + m.readOk;
    if (m.readOk > 0 && (!best || score > best.score)) best = { key: k, score, ...m };
  }
  return best;
}

function pct(n, d) {
  return d ? `${Math.round((n / d) * 100)}%` : 'n/a';
}

function report(run) {
  const L = [];
  L.push('Work IQ probe');
  for (const c of run.preflight) L.push(`  ${c.ok ? 'ok  ' : 'FAIL'} ${c.name}`);
  if (run.preflightFailed) {
    L.push('Stopped before any retrieve call.');
    return L.join('\n');
  }
  const rt = run.retrieve;
  L.push('');
  L.push(`retrieve calls: ${rt.attempted} attempted, ${rt.completed} completed, ${rt.failed} failed`);
  for (const [k, v] of Object.entries(rt.errorCodes)) L.push(`  error ${k}: ${v}`);
  if (run.stoppedEarly) L.push(`  stopped early: ${run.stoppedEarly}`);
  L.push(`window: ${run.window.startUtc} to ${run.window.endUtc} (UTC)`);
  L.push(`results: ${rt.results} total, ${rt.emailResults} email, ${rt.otherResults} other; ${rt.examined} email results examined`);
  const lat = (name, s) => (s.n ? `${name}: n=${s.n} min=${s.min} p50=${s.p50} p95=${s.p95} max=${s.max} mean=${s.mean} ms` : `${name}: no calls`);
  L.push(lat('latency retrieve', run.latencyMs.retrieve));
  L.push(lat('latency read_message', run.latencyMs.read));
  L.push('');
  L.push('mapping, per candidate field (present / read ok / metadata match / mismatch / nothing to compare / id round-trips):');
  for (const [k, m] of Object.entries(run.mapping)) {
    if (m.present === 0) continue;
    L.push(`  ${k}: ${m.present} / ${m.readOk} / ${m.match} / ${m.mismatch} / ${m.unchecked} / ${m.idRoundTrips}`);
  }
  L.push('id shape, per field as given (Outlook item id / internet message id / other):');
  for (const [k, sh] of Object.entries(run.shapes ?? {})) {
    if (sh.graphId + sh.internetMessageId + sh.other === 0) continue;
    L.push(`  ${k}: ${sh.graphId} / ${sh.internetMessageId} / ${sh.other}`);
  }
  const ex = run.examined;
  L.push(`examined email results mapped by any field: ${ex.anyMapped} of ${rt.examined} (${pct(ex.anyMapped, rt.examined)}), ` +
    `confirmed by metadata: ${ex.anyMatched} (${pct(ex.anyMatched, rt.examined)}), no candidate field: ${ex.noCandidate}`);
  L.push(`read_message: ${run.reads.attempted} reads, ${run.reads.ok} ok`);
  for (const [k, v] of Object.entries(run.reads.errors)) L.push(`  read error ${k}: ${v}`);
  const best = bestSource(run.mapping);
  L.push(best
    ? `best field: ${best.key}, read ${best.readOk} of ${best.present} (${pct(best.readOk, best.present)}), confirmed ${best.match}`
    : 'best field: none; no candidate id could be read as the same person');
  L.push('');
  const shown = Object.entries(run.cost.shown);
  const hdrs = Object.entries(run.cost.headers);
  if (shown.length === 0 && hdrs.length === 0) {
    L.push(`cost: the API showed no cost for ${rt.attempted} calls. Read it from the Copilot Credits usage report for the window above.`);
  } else {
    for (const [k, v] of shown) L.push(`cost field ${k}: ${v} over ${rt.completed} completed calls`);
    for (const [k, v] of hdrs) L.push(`cost header ${k}: ${v} over ${rt.attempted} calls`);
    if (rt.attempted > 0 && rt.attempted !== 100) L.push(`  scaled to 100 calls: multiply by ${(100 / rt.attempted).toFixed(2)}`);
  }
  return L.join('\n');
}

// ---------------------------------------------------------------- replay

/**
 * A fetch that answers from a recorded or synthetic fixture: the Work IQ
 * endpoint, and this server's /api/auth/me and /api/mcp. See
 * scripts/work-iq-probe.replay.json for the shape.
 */
function replayFetch(fx, { workiqUrl = WORKIQ_URL, baseUrl } = {}) {
  let call = 0;
  const messages = new Map(Object.entries(fx.server?.messages ?? {}));
  const wait = (ms) => new Promise((r) => setTimeout(r, ms));
  const json = (status, body, headers = {}) => ({
    status,
    headers: new Map(Object.entries({ 'content-type': 'application/json', ...headers })),
    text: async () => JSON.stringify(body),
    json: async () => body,
  });
  return async (url, init = {}) => {
    const body = init.body ? JSON.parse(init.body) : null;
    if (url === workiqUrl) {
      // Like the live endpoint, refuse any request without the version header.
      if (init.headers?.['mcp-protocol-version'] !== WORKIQ_PROTOCOL_VERSION) return json(400, { error: 'MCP-Protocol-Version missing or unsupported' });
      if (body.method === 'initialize') return json(200, { jsonrpc: '2.0', id: body.id, result: { protocolVersion: fx.workiq.protocolVersion ?? WORKIQ_PROTOCOL_VERSION, capabilities: {} } }, { 'mcp-session-id': 'replay' });
      if (body.method === 'notifications/initialized') return json(202, {});
      if (body.method === 'tools/list') return json(200, { jsonrpc: '2.0', id: body.id, result: { tools: (fx.workiq.tools ?? ['retrieve']).map((name) => ({ name })) } });
      const rec = fx.workiq.calls[call++ % fx.workiq.calls.length];
      await wait(rec.delayMs ?? 0);
      if (rec.httpStatus && rec.httpStatus !== 200) return json(rec.httpStatus, { error: 'replayed' }, rec.headers);
      return json(200, { jsonrpc: '2.0', id: body.id, result: rec.result }, rec.headers);
    }
    const base = baseUrl.replace(/\/+$/, '');
    if (url === `${base}/api/auth/me`) return json(200, { authenticated: true, userId: fx.server.userId });
    if (url === `${base}/api/mcp`) {
      if (body.method === 'tools/list') return json(200, { jsonrpc: '2.0', id: body.id, result: { tools: (fx.server.tools ?? ['read_message']).map((name) => ({ name })) } });
      const id = body.params?.arguments?.messageId;
      await wait(fx.server.readDelayMs ?? 0);
      const msg = messages.get(id);
      const result = msg
        ? { content: [{ type: 'text', text: JSON.stringify(msg) }] }
        : { isError: true, content: [{ type: 'text', text: /[/?#%]/.test(id) ? 'messageId contains characters that are not permitted in a resource identifier' : 'ErrorItemNotFound: The specified object was not found in the store.' }] };
      return json(200, { jsonrpc: '2.0', id: body.id, result });
    }
    return json(404, { error: 'no such replay route' });
  };
}

/** A token with the claims a fixture names. Unsigned: only the probe reads it. */
function fakeJwt(claims) {
  const enc = (o) => Buffer.from(JSON.stringify(o)).toString('base64url');
  return `${enc({ alg: 'none', typ: 'JWT' })}.${enc(claims)}.replay`;
}

// ---------------------------------------------------------------- main

async function main(argv, env = process.env, io = { log: console.log, error: console.error }) {
  const fs = require('fs');
  let opts;
  try {
    opts = parseArgs(argv);
  } catch (err) {
    if (!(err instanceof UsageError)) throw err;
    io.error(`usage: ${err.message}`);
    io.error('  work-iq-probe.js --replay FILE [--max-calls N] [--results-per-call N] [--report FILE]');
    io.error('  WORKIQ_TOKEN=... PROBE_AGENT_KEY=... work-iq-probe.js --live BASE_URL --queries FILE [options]');
    return 2;
  }

  let params;
  if (opts.replay) {
    const fx = JSON.parse(fs.readFileSync(opts.replay, 'utf8'));
    const baseUrl = 'https://mcp.example.com';
    params = {
      baseUrl,
      workiqToken: fakeJwt({ exp: Math.floor(Date.now() / 1000) + 3600, ...fx.workiq.claims }),
      agentKey: 'm365k_replay',
      queries: fx.queries ?? ['replay'],
      fetchImpl: replayFetch(fx, { baseUrl }),
    };
  } else {
    const workiqToken = (env.WORKIQ_TOKEN ?? '').trim();
    const agentKey = (env.PROBE_AGENT_KEY ?? '').trim();
    if (!workiqToken || !agentKey) {
      io.error('usage: --live needs WORKIQ_TOKEN and PROBE_AGENT_KEY in the environment');
      return 2;
    }
    const queries = parseQueries(fs.readFileSync(opts.queries, 'utf8'));
    if (queries.length === 0) {
      io.error('usage: the queries file has no queries');
      return 2;
    }
    params = { baseUrl: opts.live, workiqToken, agentKey, queries, workiqUrl: env.WORKIQ_MCP_URL || WORKIQ_URL };
    if (!/^https:\/\//.test(params.workiqUrl)) {
      io.error('usage: WORKIQ_MCP_URL must be https://');
      return 2;
    }
  }

  const run = await runProbe({ ...params, maxCalls: opts.maxCalls, resultsPerCall: opts.resultsPerCall });
  io.log(report(run));
  if (opts.report) {
    fs.writeFileSync(opts.report, `${JSON.stringify(run, null, 2)}\n`);
  }
  return run.preflightFailed || run.stoppedEarly ? 1 : 0;
}

if (require.main === module) {
  main(process.argv.slice(2)).then(
    (code) => process.exit(code),
    (err) => {
      // The class name only: a message could quote a response.
      console.error(`work-iq-probe failed: ${err instanceof Error ? err.name : 'error'}`);
      process.exit(2);
    },
  );
}

module.exports = {
  WORKIQ_URL,
  MAX_CALLS,
  SOURCES,
  parseArgs,
  parseQueries,
  jwtClaims,
  tokenProblems,
  parseRpcBody,
  isEmailResult,
  itemIdFromWebUrl,
  idFromEntityUrl,
  candidates,
  idShape,
  corroborate,
  costFields,
  runProbe,
  report,
  replayFetch,
  fakeJwt,
  WORKIQ_PROTOCOL_VERSION,
  main,
};
