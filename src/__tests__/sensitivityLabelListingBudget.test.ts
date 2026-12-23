/**
 * The work an attachment list's label check may do: one deadline and
 * one total byte allowance per list, on top of the per-attachment inspection
 * bound.
 *
 * Covered:
 *   - the deadline holds when Graph never answers: a `$value` request that never
 *     returns a stream, a stream that opens and never yields, and the parent
 *     message's label read; each request carries the budget's signal;
 *   - the total allowance: once it is spent, later attachments are dropped, not
 *     listed unchecked, and a read that ran past what was left is dropped too;
 *   - only bytes actually pulled count against it;
 *   - an invalid setting keeps the default rather than removing the bound.
 */
import { jest } from '@jest/globals';
import { Readable } from 'node:stream';

const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';

const mockLoad = jest.fn<() => Promise<ReadonlySet<string>>>();
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: () => mockLoad() }));
const mockLogAccess = jest.fn();
jest.mock('../services/auditLog.js', () => ({
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string; deviceLabel?: string }) => ({
    tenantId: s.tenantId, userId: s.userId, userEmail: s.email, deviceLabel: s.deviceLabel,
  }),
}));

import { labelledPdf } from './fixtures/labelledFiles.js';
import { LabelGate, ListingInspectionBudget, SensitivityLabelBlockedError, DEFAULT_LABEL_LISTING_MAX_TOTAL_BYTES } from '../services/sensitivityLabels.js';

type Body = Buffer | Buffer[] | 'never' | 'silent';

/** A Graph client whose requests record the signal they were given, and can be made to never answer. */
function graphFor(bodies: (path: string) => Body, outlook: 'never' | (() => unknown) = () => ({ id: 'm1', singleValueExtendedProperties: [] })) {
  const calls: string[] = [];
  const signals: Array<AbortSignal | undefined> = [];
  const silent: Array<{ destroyed: boolean }> = [];
  const never = <T>() => new Promise<T>(() => undefined);
  const api = (path: string) => {
    let signal: AbortSignal | undefined;
    const chain = {
      select: () => chain,
      expand: () => chain,
      options: (o: { signal?: AbortSignal }) => {
        signal = o.signal;
        return chain;
      },
      get: async () => {
        calls.push(`GET ${path}`);
        signals.push(signal);
        if (outlook === 'never') return never();
        return outlook();
      },
      getStream: async () => {
        calls.push(`STREAM ${path}`);
        signals.push(signal);
        const body = bodies(path);
        if (body === 'never') return never();
        if (body === 'silent') {
          // Opens, then never yields a chunk.
          const s = new Readable({ read() { /* nothing, ever */ } });
          const tracked = { destroyed: false };
          s.on('close', () => { tracked.destroyed = true; });
          silent.push(tracked);
          return s;
        }
        return Readable.from(Array.isArray(body) ? body : [body]);
      },
    };
    return chain;
  };
  return { graph: { api } as never, calls, signals, silent };
}

function gate(): LabelGate {
  return new LabelGate({
    tenantId: 't1',
    session: { userId: 'u1', email: 'u1@example.com' },
    subject: 'u1',
    operation: 'get_attachments',
    source: 'mcp',
  });
}

function reasons(): string[] {
  return mockLogAccess.mock.calls.map((c) => String((c[0] as { reason?: string }).reason));
}

const file = (id: string, name: string, size?: number) => ({ '@odata.type': '#microsoft.graph.fileAttachment', id, name, ...(size === undefined ? {} : { size }) });

beforeEach(() => {
  mockLoad.mockReset();
  mockLoad.mockResolvedValue(new Set([BLOCKED]));
  mockLogAccess.mockReset();
  process.env.LABEL_LISTING_DEADLINE_MS = '200';
});

afterEach(() => {
  delete process.env.LABEL_LISTING_DEADLINE_MS;
  delete process.env.LABEL_LISTING_MAX_TOTAL_BYTES;
});

describe('attachment list deadline: Graph never answers', () => {
  it('a $value request that never returns a stream: the attachment is dropped on time and the request carried the signal', async () => {
    const { graph, signals } = graphFor((p) => (p.includes('/hang/') ? 'never' : Buffer.from('hello')));
    const budget = new ListingInspectionBudget();
    const started = Date.now();
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', [file('hang', 'deal.docx'), file('ok', 'hi.txt')], budget);
    expect(Date.now() - started).toBeLessThan(2_000);
    expect(kept.map((a) => a.id)).toEqual(['ok']);
    expect(signals.every((s) => s === budget.signal)).toBe(true);
    expect(reasons()).toEqual([expect.stringMatching(/ran out of time/)]);
  });

  it('a stream that opens and never yields: the attachment is dropped on time and the stream is closed', async () => {
    const { graph, silent } = graphFor(() => 'silent');
    const started = Date.now();
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', [file('a1', 'deal.pdf')]);
    expect(Date.now() - started).toBeLessThan(2_000);
    expect(kept).toEqual([]);
    expect(reasons()).toEqual([expect.stringMatching(/ran out of time/)]);
    await new Promise((r) => setImmediate(r));
    expect(silent).toEqual([{ destroyed: true }]);
  });

  it('a parent-message label read that never answers refuses the list on time, under the same signal', async () => {
    const { graph, signals } = graphFor(() => Buffer.from('hello'), 'never');
    const budget = new ListingInspectionBudget();
    const started = Date.now();
    await expect(gate().assertOutlookItem(graph, '/me/messages/m1', budget.signal)).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    expect(Date.now() - started).toBeLessThan(2_000);
    expect(signals).toEqual([budget.signal]);
  });

  it('attachments left once the deadline has passed are dropped without a request', async () => {
    const { graph, calls } = graphFor(() => Buffer.from('hello'));
    const budget = new ListingInspectionBudget();
    await new Promise((r) => setTimeout(r, 300));
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', [file('a1', 'hi.txt'), file('a2', 'b.txt')], budget);
    expect(kept).toEqual([]);
    expect(calls).toEqual([]);
    expect(reasons()).toEqual([expect.stringMatching(/ran out of time/), expect.stringMatching(/ran out of time/)]);
  });
});

describe('attachment list byte allowance', () => {
  it('drops attachments once the list has spent its allowance, rather than listing them unchecked', async () => {
    const pdf = Buffer.concat([labelledPdf('fa781fdf-68c8-43ec-ae08-c4813deb2144'), Buffer.alloc(200, 0x20)]);
    process.env.LABEL_LISTING_MAX_TOTAL_BYTES = String(pdf.length * 2 + 10);
    const { graph, calls } = graphFor(() => pdf);
    const listed = ['a1', 'a2', 'a3', 'a4', 'a5', 'a6'].map((id) => file(id, `${id}.pdf`, pdf.length));
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', listed);
    expect(kept.map((a) => a.id)).toEqual(['a1', 'a2']);
    expect(reasons()).toEqual(Array(4).fill(expect.stringMatching(/byte allowance/)));
    // Two reads run at once, so at most the two after the allowance ran out were started; the rest never were.
    expect(calls.length).toBeLessThanOrEqual(4);
  });

  it('counts only what a read pulled, so a page of photos costs only their first chunks', async () => {
    // 50 first chunks fit (102,400 bytes); 50 whole bodies (307,200) would not.
    process.env.LABEL_LISTING_MAX_TOTAL_BYTES = String(128 * 1024);
    const { graph } = graphFor(() => [Buffer.alloc(2048, 0x41), Buffer.alloc(4096, 0x41)]);
    const listed = Array.from({ length: 50 }, (_, i) => file(`p${i}`, `photo${i}.png`, 64 * 1024 * 1024));
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', listed);
    expect(kept).toHaveLength(50);
    expect(reasons()).toEqual([]);
  });

  it('keeps the default when the setting is not a positive integer', () => {
    process.env.LABEL_LISTING_MAX_TOTAL_BYTES = '0';
    const spy = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      expect(new ListingInspectionBudget().refusal()).toBeNull();
      expect(spy).toHaveBeenCalledWith(expect.stringContaining(`using ${DEFAULT_LABEL_LISTING_MAX_TOTAL_BYTES}`));
    } finally {
      spy.mockRestore();
    }
  });
});
