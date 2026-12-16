/**
 * Work IQ probe (scripts/work-iq-probe.js).
 *
 * The probe is run by hand against a live tenant, where every retrieve call
 * may be billed and every result is someone's mail. So the things that matter
 * are tested here, against the replay fixture and variants of it:
 *
 *   1. It prints numbers only. Passages, subjects, bodies, queries and ids
 *      from the fixture never reach stdout, stderr or the report file.
 *   2. It stops: at the call limit, at a refusal or throttle, at the first
 *      error result of any kind, and before the first call when a preflight
 *      check fails.
 *   3. Its mapping counts are right for each candidate field.
 */
import { mkdtempSync, readFileSync } from 'fs';
import { tmpdir } from 'os';
import { join } from 'path';

type Fixture = {
  queries: string[];
  workiq: { claims: Record<string, unknown>; tools?: string[]; protocolVersion?: string; calls: Array<Record<string, unknown>> };
  server: { userId: string; tools?: string[]; messages: Record<string, Record<string, unknown>> };
};
type MapRow = { present: number; readOk: number; match: number; mismatch: number; unchecked: number; idRoundTrips: number };
type Run = {
  preflight: Array<{ name: string; ok: boolean }>;
  preflightFailed: boolean;
  stoppedEarly: string | null;
  retrieve: { attempted: number; completed: number; failed: number; errorCodes: Record<string, number>; examined: number; emailResults: number; otherResults: number };
  reads: { attempted: number; ok: number; errors: Record<string, number> };
  mapping: Record<string, MapRow>;
  shapes: Record<string, { graphId: number; internetMessageId: number; other: number }>;
  examined: { anyMapped: number; anyMatched: number; noCandidate: number };
  cost: { shown: Record<string, number>; headers: Record<string, number> };
  latencyMs: { retrieve: { n: number }; read: { n: number } };
};
type FetchLike = (url: string, init?: { body?: string; headers?: Record<string, string> }) => Promise<unknown>;
type Probe = {
  WORKIQ_URL: string;
  WORKIQ_PROTOCOL_VERSION: string;
  MAX_CALLS: number;
  parseArgs: (argv: string[]) => { maxCalls: number; resultsPerCall: number };
  parseQueries: (t: string) => string[];
  parseRpcBody: (t: string, id: number) => { id: number; result?: unknown } | null;
  itemIdFromWebUrl: (u: unknown) => string | null;
  idFromEntityUrl: (u: unknown) => string | null;
  candidates: (r: Record<string, unknown>) => Array<{ source: string; form: string; value: string }>;
  idShape: (v: string) => string;
  isEmailResult: (r: unknown) => boolean;
  corroborate: (r: Record<string, unknown>, m: Record<string, unknown>) => string;
  costFields: (o: unknown) => Array<[string, number]>;
  tokenProblems: (c: unknown, now: number) => string[];
  runProbe: (o: Record<string, unknown>) => Promise<Run>;
  report: (r: Run) => string;
  replayFetch: (fx: Fixture, o: { baseUrl: string }) => FetchLike;
  fakeJwt: (c: Record<string, unknown>) => string;
  main: (argv: string[], env: Record<string, string | undefined>, io: { log: (s: string) => void; error: (s: string) => void }) => Promise<number>;
};

const probe = require('../../scripts/work-iq-probe.js') as Probe;

const root = join(__dirname, '..', '..');
const fixturePath = join(root, 'scripts', 'work-iq-probe.replay.json');
const BASE = 'https://mcp.example.com';

function fixture(): Fixture {
  const fx = JSON.parse(readFileSync(fixturePath, 'utf8')) as Fixture;
  for (const c of fx.workiq.calls) delete c.delayMs;
  return fx;
}

/** Everything in the fixture that is content or an identifier: none may be printed. */
function secrets(fx: Fixture): string[] {
  const out = new Set<string>(fx.queries);
  const text = JSON.stringify(fx);
  for (const m of text.matchAll(/CANARY-[A-Z]+-\d/g)) out.add(m[0]);
  for (const m of text.matchAll(/AAMk[A-Za-z0-9_=-]{20,}/g)) out.add(m[0].slice(0, 40));
  out.add('fabrikam');
  out.add('Adele Vance');
  out.add(fx.server.userId);
  return [...out];
}

/** A replay fetch that also counts retrieve calls. */
function counted(fx: Fixture) {
  const inner = probe.replayFetch(fx, { baseUrl: BASE });
  const seen = { retrieve: 0, reads: 0 };
  const fetchImpl: FetchLike = async (url, init) => {
    const body = init?.body ? JSON.parse(init.body) as { method: string; params?: { name?: string } } : null;
    if (body?.params?.name === 'retrieve') seen.retrieve++;
    if (body?.params?.name === 'read_message') seen.reads++;
    return inner(url, init);
  };
  return { fetchImpl, seen };
}

function run(fx: Fixture, extra: Record<string, unknown> = {}) {
  const { fetchImpl, seen } = counted(fx);
  const claims = { exp: Math.floor(Date.now() / 1000) + 3600, ...fx.workiq.claims };
  return probe.runProbe({
    baseUrl: BASE,
    workiqToken: probe.fakeJwt(claims),
    agentKey: 'm365k_test',
    queries: fx.queries,
    fetchImpl,
    ...extra,
  }).then((r) => ({ r, seen }));
}

describe('work-iq-probe: output is numbers only', () => {
  it('prints and writes nothing from a passage, a message, a query or an id', async () => {
    const dir = mkdtempSync(join(tmpdir(), 'wiq-'));
    const reportFile = join(dir, 'report.json');
    const lines: string[] = [];
    const io = { log: (s: string) => lines.push(s), error: (s: string) => lines.push(s) };
    const code = await probe.main(['--replay', fixturePath, '--max-calls', '6', '--report', reportFile], {}, io);
    expect(code).toBe(0);
    const printed = lines.join('\n');
    const written = readFileSync(reportFile, 'utf8');
    expect(printed).toContain('best field: resourceId:raw');
    for (const s of secrets(fixture())) {
      expect(printed).not.toContain(s);
      expect(written).not.toContain(s);
    }
  });

  it('reports a field name, a fixed code or a number for a Work IQ error, never its text', async () => {
    const fx = fixture();
    fx.workiq.calls = [{ result: { isError: false, structuredContent: { 'application/vnd.ms-workiq.retrieval': {
      results: [], stoppedReason: 'error', errorCode: 'CANARY-ERR-1 mailbox of someone', error: 'CANARY-ERR-2 detail',
    } } } }];
    const { r } = await run(fx, { maxCalls: 2 });
    expect(r.retrieve.errorCodes).toEqual({ error: 1 });
    expect(probe.report(r)).not.toContain('CANARY');
  });
});

describe('work-iq-probe: it stops', () => {
  it('makes exactly the number of retrieve calls asked for', async () => {
    const { r, seen } = await run(fixture(), { maxCalls: 7 });
    expect(seen.retrieve).toBe(7);
    expect(r.retrieve.attempted).toBe(7);
  });

  it('defaults to 100 calls and will not take more', async () => {
    expect(probe.MAX_CALLS).toBe(100);
    expect(probe.parseArgs(['--replay', 'x']).maxCalls).toBe(100);
    expect(() => probe.parseArgs(['--replay', 'x', '--max-calls', '101'])).toThrow(/1 to 100/);
    expect(() => probe.parseArgs(['--replay', 'x', '--max-calls', '0'])).toThrow(/1 to 100/);
    expect(() => probe.parseArgs(['--replay', 'x', '--results-per-call', '26'])).toThrow(/1 to 25/);
  });

  it.each([401, 403, 429])('stops at the first HTTP %i from Work IQ', async (status) => {
    const fx = fixture();
    fx.workiq.calls = [fx.workiq.calls[0], { httpStatus: status }, fx.workiq.calls[0]];
    const { r, seen } = await run(fx, { maxCalls: 50 });
    expect(seen.retrieve).toBe(2);
    expect(r.stoppedEarly).toMatch(status === 429 ? /throttled/ : /refused/);
  });

  it('stops when Work IQ asks for a recovery action or a retry delay', async () => {
    const fx = fixture();
    fx.workiq.calls = [{ result: { isError: true, structuredContent: { 'application/vnd.ms-workiq.retrieval': {
      results: [], stoppedReason: 'error', errorCode: 'PolicyDenied', recoveryAction: 'ContactAdmin',
    } } } }];
    const { r, seen } = await run(fx, { maxCalls: 50 });
    expect(seen.retrieve).toBe(1);
    expect(r.stoppedEarly).toMatch(/PolicyDenied/);
  });

  it.each([
    ['a policy denial with no recovery metadata', { isError: true, payload: { stoppedReason: 'error', errorCode: 'PolicyDenied' } }],
    ['an error result not flagged isError', { isError: false, payload: { stoppedReason: 'error', errorCode: 'TransientFailure' } }],
    ['an MCP tool error with no payload', { isError: true, payload: null }],
  ])('stops at the first error result: %s', async (_name, c) => {
    const fx = fixture();
    const sc = c.payload ? { 'application/vnd.ms-workiq.retrieval': { results: [], ...c.payload } } : undefined;
    fx.workiq.calls = [fx.workiq.calls[0], { result: { isError: c.isError, content: [], structuredContent: sc } }, fx.workiq.calls[0]];
    const { r, seen } = await run(fx, { maxCalls: 7 });
    expect(seen.retrieve).toBe(2);
    expect(r.retrieve.attempted).toBe(2);
    expect(r.retrieve.failed).toBe(1);
    expect(r.stoppedEarly).toMatch(/not retried/);
  });

  it('stops at the first JSON-RPC error or non-200 response', async () => {
    const fx = fixture();
    fx.workiq.calls = [{ httpStatus: 500 }, fx.workiq.calls[0]];
    const { r, seen } = await run(fx, { maxCalls: 7 });
    expect(seen.retrieve).toBe(1);
    expect(r.retrieve.errorCodes).toEqual({ http_500: 1 });
    expect(r.stoppedEarly).toMatch(/http_500/);
  });

  it('exits 1 when the run stopped early', async () => {
    const fx = fixture();
    fx.workiq.calls = [{ httpStatus: 403 }];
    const dir = mkdtempSync(join(tmpdir(), 'wiq-'));
    const file = join(dir, 'fx.json');
    require('fs').writeFileSync(file, JSON.stringify(fx));
    const code = await probe.main(['--replay', file], {}, { log: () => {}, error: () => {} });
    expect(code).toBe(1);
  });

  describe('preflight, before any billable call', () => {
    it('refuses when the agent key belongs to someone else', async () => {
      const fx = fixture();
      fx.server.userId = '00000000-0000-0000-0000-0000000000b0';
      const { r, seen } = await run(fx);
      expect(r.preflightFailed).toBe(true);
      expect(r.preflight.at(-1)?.name).toMatch(/different people/);
      expect(seen.retrieve).toBe(0);
    });

    it('refuses an agent key that can write', async () => {
      const fx = fixture();
      fx.server.tools = ['read_message', 'send_mail'];
      const { r, seen } = await run(fx);
      expect(r.preflight.at(-1)?.name).toMatch(/can write/);
      expect(seen.retrieve).toBe(0);
    });

    it('refuses an agent key without read_message', async () => {
      const fx = fixture();
      fx.server.tools = ['list_events'];
      const { r, seen } = await run(fx);
      expect(r.preflight.at(-1)?.name).toMatch(/read_message/);
      expect(seen.retrieve).toBe(0);
    });

    it('refuses when Work IQ does not list retrieve', async () => {
      const fx = fixture();
      fx.workiq.tools = ['ask'];
      const { r, seen } = await run(fx);
      expect(r.preflight.at(-1)?.name).toMatch(/no retrieve tool/);
      expect(seen.retrieve).toBe(0);
    });

    it('refuses a token without the scope, without an oid, or about to expire', () => {
      const now = Date.parse('2026-12-16T12:00:00Z');
      expect(probe.tokenProblems(null, now)).toEqual([expect.stringMatching(/not a JWT/)]);
      expect(probe.tokenProblems({ oid: 'u', scp: 'Mail.Read' }, now)).toEqual([expect.stringMatching(/WorkIQAgent\.Ask/)]);
      expect(probe.tokenProblems({ scp: 'WorkIQAgent.Ask' }, now)).toEqual([expect.stringMatching(/oid/)]);
      expect(probe.tokenProblems({ oid: 'u', scp: 'WorkIQAgent.Ask', exp: now / 1000 + 60 }, now)).toEqual([expect.stringMatching(/expires/)]);
      expect(probe.tokenProblems({ oid: 'u', scp: 'openid WorkIQAgent.Ask', exp: now / 1000 + 3600 }, now)).toEqual([]);
    });
  });
});

describe('work-iq-probe: mapping', () => {
  it('counts each candidate field against the replay fixture', async () => {
    const { r } = await run(fixture(), { maxCalls: 2 });
    // Call 1: one email (resourceId and webUrl), one file. Call 2: one email
    // (resourceId and an internet message id), one Teams message.
    expect(r.retrieve).toMatchObject({ attempted: 2, completed: 2, failed: 0, emailResults: 2, otherResults: 2, examined: 2 });
    expect(r.mapping['resourceId:raw']).toEqual({ present: 2, readOk: 2, match: 2, mismatch: 0, unchecked: 0, idRoundTrips: 2 });
    // The web link's ItemID is standard base64: the raw form is refused as an
    // id, the base64url form is the same message.
    expect(r.mapping['webUrl:raw']).toMatchObject({ present: 1, readOk: 0 });
    expect(r.mapping['webUrl:base64url']).toMatchObject({ present: 1, readOk: 1, match: 1 });
    expect(r.mapping['messageId:raw']).toMatchObject({ present: 1, readOk: 0 });
    expect(r.shapes.messageId).toEqual({ graphId: 0, internetMessageId: 1, other: 0 });
    expect(r.examined).toEqual({ anyMapped: 2, anyMatched: 2, noCandidate: 0 });
    expect(r.reads.errors).toEqual({ invalid_id: 1, not_found: 1 });
  });

  it('reads each distinct id once', async () => {
    const { r, seen } = await run(fixture(), { maxCalls: 9 });
    expect(seen.reads).toBe(r.reads.attempted);
    expect(r.reads.attempted).toBe(4);
  });

  it('examines at most --results-per-call email results per call', async () => {
    const fx = fixture();
    const payload = (fx.workiq.calls[0].result as { structuredContent: Record<string, { results: unknown[] }> })
      .structuredContent['application/vnd.ms-workiq.retrieval'];
    const email = payload.results[0];
    payload.results = Array.from({ length: 10 }, () => email);
    fx.workiq.calls = [fx.workiq.calls[0]];
    const { r } = await run(fx, { maxCalls: 1, resultsPerCall: 3 });
    expect(r.retrieve.emailResults).toBe(10);
    expect(r.retrieve.examined).toBe(3);
  });

  it('flags a read that returns a different message than the result described', () => {
    const result = { webUrl: 'https://outlook.office365.com/owa/?ItemID=AAMkA%2Fb&exvsurl=1', resourceMetadata: { email: { occurrenceTime: '2026-03-04T17:20:00Z' } } };
    expect(probe.corroborate(result, { webLink: 'https://outlook.office365.com/owa/?ItemID=AAMkA_b', receivedDateTime: '2026-03-04T17:20:30Z' })).toBe('match');
    expect(probe.corroborate(result, { webLink: 'https://outlook.office365.com/owa/?ItemID=AAMkZ', receivedDateTime: '2026-03-04T17:20:30Z' })).toBe('mismatch');
    expect(probe.corroborate(result, { webLink: 'https://outlook.office365.com/owa/?ItemID=AAMkA_b', receivedDateTime: '2026-05-01T00:00:00Z' })).toBe('mismatch');
    expect(probe.corroborate({}, { receivedDateTime: '2026-03-04T17:20:30Z' })).toBe('unchecked');
  });

  it('pulls a candidate id from each field', () => {
    expect(probe.idFromEntityUrl('/users/u1/messages/AAMkX%3D')).toBe('AAMkX=');
    expect(probe.idFromEntityUrl('/drives/d/items/i')).toBeNull();
    expect(probe.itemIdFromWebUrl('https://outlook.office.com/mail/inbox/id/AAMkY%2B%3D')).toBe('AAMkY+=');
    expect(probe.itemIdFromWebUrl('https://outlook.office365.com/owa/?itemid=AAMkZ')).toBe('AAMkZ');
    expect(probe.itemIdFromWebUrl('not a url')).toBeNull();
    expect(probe.candidates({ resourceId: 'AAMk+/=' })).toEqual([
      { source: 'resourceId', form: 'raw', value: 'AAMk+/=' },
      { source: 'resourceId', form: 'base64url', value: 'AAMk-_=' },
    ]);
    expect(probe.idShape('<a@b.example>')).toBe('internetMessageId');
    expect(probe.idShape('AQMkADAw')).toBe('graphId');
    expect(probe.idShape('1700000000000')).toBe('other');
  });

  it('treats Teams messages and files as non-email', () => {
    expect(probe.isEmailResult({ chatId: 'c', messageId: '1', entityType: 'Message' })).toBe(false);
    expect(probe.isEmailResult({ entityType: 'Files' })).toBe(false);
    expect(probe.isEmailResult({ resourceMetadata: { email: {} } })).toBe(true);
    expect(probe.isEmailResult({ entityUrl: '/me/messages/AAMk' })).toBe(true);
  });
});

describe('work-iq-probe: latency and cost', () => {
  it('times every retrieve and every read', async () => {
    const { r } = await run(fixture(), { maxCalls: 4 });
    expect(r.latencyMs.retrieve.n).toBe(4);
    expect(r.latencyMs.read.n).toBe(r.reads.attempted);
  });

  it('says the API showed no cost when it shows none', async () => {
    const { r } = await run(fixture(), { maxCalls: 2 });
    expect(r.cost).toEqual({ shown: {}, headers: {} });
    expect(probe.report(r)).toMatch(/showed no cost for 2 calls/);
  });

  it('sums any cost field or header the API does show, and scales it to 100 calls', async () => {
    const fx = fixture();
    const call = fx.workiq.calls[0] as { result: { structuredContent: Record<string, Record<string, unknown>> }; headers?: Record<string, string> };
    call.result.structuredContent['application/vnd.ms-workiq.retrieval'].usage = { copilotCredits: 2.5 };
    call.headers = { 'x-ms-credits-consumed': '3' };
    fx.workiq.calls = [call];
    const { r } = await run(fx, { maxCalls: 4 });
    expect(r.cost.shown).toEqual({ 'usage.copilotCredits': 10 });
    expect(r.cost.headers).toEqual({ 'x-ms-credits-consumed': 12 });
    expect(probe.report(r)).toMatch(/multiply by 25\.00/);
  });

  it('never reads cost out of a result entry', () => {
    expect(probe.costFields({ results: [{ cost: 9 }], billing: { units: 1 }, meterUnits: 2 })).toEqual([['meterUnits', 2]]);
  });
});

describe('work-iq-probe: transport and usage', () => {
  it('reads a JSON-RPC response from an event stream', () => {
    const sse = 'event: message\ndata: {"jsonrpc":"2.0","id":3,"result":{"ok":true}}\n\n';
    expect(probe.parseRpcBody(sse, 3)).toEqual({ jsonrpc: '2.0', id: 3, result: { ok: true } });
    expect(probe.parseRpcBody(sse, 4)).toBeNull();
    expect(probe.parseRpcBody('{"jsonrpc":"2.0","id":1,"result":{}}', 1)).toMatchObject({ id: 1 });
  });

  it('skips blank and comment lines in the queries file', () => {
    expect(probe.parseQueries('# mine\n\nfirst\r\n  second  \n')).toEqual(['first', 'second']);
  });

  it('needs exactly one mode, https, and a queries file for a live run', async () => {
    const quiet = { log: () => {}, error: () => {} };
    expect(await probe.main([], {}, quiet)).toBe(2);
    expect(await probe.main(['--live', 'http://mcp.example.com', '--queries', 'q'], {}, quiet)).toBe(2);
    expect(await probe.main(['--live', BASE], {}, quiet)).toBe(2);
    expect(await probe.main(['--live', BASE, '--queries', fixturePath], {}, quiet)).toBe(2);
  });

  it('calls the documented Work IQ endpoint by default', () => {
    expect(probe.WORKIQ_URL).toBe('https://workiq.svc.cloud.microsoft/mcp');
  });

  it('sends MCP-Protocol-Version 2025-06-18 on every Work IQ request', async () => {
    const fx = fixture();
    const inner = probe.replayFetch(fx, { baseUrl: BASE });
    const sent: Array<string | undefined> = [];
    const fetchImpl: FetchLike = async (url, init) => {
      if (url === probe.WORKIQ_URL) sent.push(init?.headers?.['mcp-protocol-version']);
      return inner(url, init);
    };
    const claims = { exp: Math.floor(Date.now() / 1000) + 3600, ...fx.workiq.claims };
    const r = await probe.runProbe({ baseUrl: BASE, workiqToken: probe.fakeJwt(claims), agentKey: 'm365k_test', queries: fx.queries, fetchImpl, maxCalls: 3 });
    expect(r.preflightFailed).toBe(false);
    expect(r.retrieve.attempted).toBe(3);
    // initialize, notifications/initialized, tools/list, then three retrieve calls.
    expect(sent).toEqual(Array(6).fill('2025-06-18'));
    expect(probe.WORKIQ_PROTOCOL_VERSION).toBe('2025-06-18');
  });

  it('the replay refuses a Work IQ request without the version header, as the live endpoint may', async () => {
    const fetchImpl = probe.replayFetch(fixture(), { baseUrl: BASE });
    const body = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/list' });
    const res = await fetchImpl(probe.WORKIQ_URL, { body, headers: {} }) as { status: number };
    expect(res.status).toBe(400);
  });

  it('refuses before any retrieve call when Work IQ negotiates another protocol version', async () => {
    const fx = fixture();
    fx.workiq.protocolVersion = '2025-03-26';
    const { r, seen } = await run(fx);
    expect(r.preflightFailed).toBe(true);
    expect(seen.retrieve).toBe(0);
  });
});
