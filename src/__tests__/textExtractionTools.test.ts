/**
 * `format: "text"` on read_file, read_onedrive_file and get_attachments, through
 * the MCP endpoint with the real sensitivity label gate and the real extractor
 * (compiled child, real process). The extractor's own behaviour is in
 * textExtraction.test.ts. Covered here:
 *   - each tool returns extracted text for a supported file;
 *   - without format, or with format "raw", each returns what it did before, so
 *     the raw bytes stay available;
 *   - a blocked label refuses the call whether Graph or the file's own bytes
 *     carry it, and the extractor is never started;
 *   - an unsupported type, a malformed file, a bad format value and format
 *     without an attachment id are refused with a message;
 *   - a legacy .xls typed application/vnd.ms-excel comes back as base64, not as
 *     bytes mangled by a lenient UTF-8 decode, while a CSV with that type is
 *     still text.
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import type { AuthResult } from '../services/authMiddleware.js';
import { labelledDocx } from './fixtures/labelledFiles.js';

interface Fixtures {
  docx(paragraphs: string[], opts?: { documentXml?: string }): Buffer;
  pdf(pages: string[][]): Buffer;
}
const fx = require('../../scripts/text-extraction-fixtures.js') as Fixtures;

const TENANT = 'text-tenant';
const USER = 'user-text';
const SESSION = { userId: USER, tenantId: TENANT, email: 'text@example.com' };
const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const SITE_ID = 'contoso.sharepoint.com,11111111-1111-1111-1111-111111111111,aaaaaaaa-aaaa-aaaa-aaaa-aaaaaaaaaaaa';
const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

// A binary legacy .xls header: an OLE compound file, not valid UTF-8.
const XLS_BYTES = Buffer.concat([Buffer.from('d0cf11e0a1b11ae1', 'hex'), Buffer.from([0x3e, 0x00, 0x03, 0x00, 0xfe, 0xff, 0x09, 0x00])]);

interface FileFixture { name: string; mime: string; bytes: Buffer; graphLabels?: string[] }
const FILES: Record<string, FileFixture> = {
  doc: { name: 'plan.docx', mime: DOCX_MIME, bytes: fx.docx(['Synthetic plan text', 'Second paragraph']) },
  pdf: { name: 'report.pdf', mime: 'application/pdf', bytes: fx.pdf([['Synthetic report page']]) },
  graphBlocked: { name: 'board.docx', mime: DOCX_MIME, bytes: fx.docx(['Board minutes']), graphLabels: [BLOCKED] },
  bytesBlocked: { name: 'deal.docx', mime: DOCX_MIME, bytes: labelledDocx(BLOCKED) },
  // A package the label reader can open (no label in it) whose document part is cut off.
  broken: { name: 'broken.docx', mime: DOCX_MIME, bytes: fx.docx([], { documentXml: '<w:document><w:body><w:p><w:r><w:t>cut off' }) },
  truncated: { name: 'truncated.docx', mime: DOCX_MIME, bytes: Buffer.from('PK\x03\x04 truncated') },
  xls: { name: 'legacy.xls', mime: 'application/vnd.ms-excel', bytes: XLS_BYTES },
  csv: { name: 'export.csv', mime: 'application/vnd.ms-excel', bytes: Buffer.from('a,b\n1,2\n') },
  png: { name: 'photo.png', mime: 'image/png', bytes: Buffer.from('\x89PNG image bytes', 'latin1') },
};
const graphCalls: string[] = [];

function fileFor(path: string): FileFixture {
  const id = /\/items\/([^/]+)/.exec(path)?.[1] ?? /\/attachments\/([^/]+)/.exec(path)?.[1] ?? '';
  const f = FILES[id];
  if (!f) throw new Error(`no fixture for ${path}`);
  return f;
}

function graphApi(path: string) {
  const chain = {
    select: () => chain,
    header: () => chain,
    expand: () => chain,
    post: async () => {
      graphCalls.push(`POST ${path}`);
      if (path.endsWith('/extractSensitivityLabels')) {
        return { value: { labels: (fileFor(path).graphLabels ?? []).map((sensitivityLabelId) => ({ sensitivityLabelId })) } };
      }
      throw new Error(`unexpected POST ${path}`);
    },
    get: async () => {
      graphCalls.push(`GET ${path}`);
      if (/\/items\/[^/]+$/.test(path)) {
        const f = fileFor(path);
        return { id: 'x', name: f.name, size: f.bytes.length, file: { mimeType: f.mime }, parentReference: { path: '/drive/root:' } };
      }
      if (/\/messages\/m1$/.test(path)) return { id: 'm1', parentFolderId: '', singleValueExtendedProperties: [] };
      if (/\/attachments\/[^/]+$/.test(path)) {
        const f = fileFor(path);
        return { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a', name: f.name, contentType: f.mime, size: f.bytes.length, contentBytes: f.bytes.toString('base64') };
      }
      throw new Error(`unexpected GET ${path}`);
    },
    getStream: async () => {
      graphCalls.push(`STREAM ${path}`);
      return Readable.from([fileFor(path).bytes]);
    },
  };
  return chain;
}

/** Every format the real extractor was started for. */
const mockExtractCalls: string[] = [];
jest.mock('../services/textExtraction.js', () => {
  const actual = jest.requireActual<typeof import('../services/textExtraction.js')>('../services/textExtraction.js');
  const { textExtractionChildScript } = require('./fixtures/textExtractionChild.js') as typeof import('./fixtures/textExtractionChild.js');
  return {
    ...actual,
    extractText: (bytes: Buffer, format: import('../services/textExtraction.js').TextFormat, name: string | undefined) => {
      mockExtractCalls.push(format);
      return actual.extractText(bytes, format, name, { childScript: textExtractionChildScript() });
    },
  };
});

let mockBlocked: Set<string> = new Set();
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: async () => mockBlocked }));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: () => Promise.resolve({ userId: USER, session: SESSION } as unknown as AuthResult),
  checkGlobalAdmin: () => Promise.resolve(false),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => Promise.resolve(['sharepoint', 'onedrive', 'mail']),
  getReadOnlyServices: () => Promise.resolve([]),
  getAllowedSites: () => Promise.resolve([]),
}));
jest.mock('../services/userServiceOverrides.js', () => ({
  isServiceDisabledForUser: () => Promise.resolve(false),
  getUserServiceOverrides: () => Promise.resolve([]),
}));
jest.mock('../services/userMailConfig.js', () => ({ isMailIndexingDisabled: () => Promise.resolve(false) }));
jest.mock('../services/userEmailSettings.js', () => ({
  getUserEmailSettings: () => Promise.resolve({ emailOutputMode: 'draft' }),
  setUserEmailSettings: () => Promise.resolve(undefined),
}));
jest.mock('../services/auditLog.js', () => ({
  logAccess: jest.fn(),
  auditActor: (s: { tenantId?: string; userId: string; email: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email }),
}));
jest.mock('../services/denyList.js', () => ({
  isPathDenied: () => Promise.resolve(false),
  filterDeniedPaths: (_t: string, _u: string, _s: string, items: unknown[]) => Promise.resolve(items),
}));
jest.mock('../services/mailboxOwner.js', () => ({ resolveDenySubject: async (_g: unknown, userId: string) => userId }));
jest.mock('../services/tokenCache.js', () => ({
  getTenantId: () => Promise.resolve(TENANT),
  getTenantIdFromSession: () => TENANT,
  getValidAccessTokenForSession: () => Promise.resolve('fake-token'),
}));
jest.mock('../services/graphClient.js', () => ({ createGraphClient: () => ({ api: graphApi }) }));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (handler: unknown) => handler }));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import { LABEL_REFUSAL_PREFIX } from '../services/sensitivityLabels.js';

jest.setTimeout(30_000);

type Handler = (req: HttpRequest, ctx: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: { handler: Handler }) => void>;
const mcp = httpMock.mock.calls.find((c) => c[0] === 'mcpEndpoint')?.[1].handler as Handler;
const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;

async function callTool(name: string, args: Record<string, unknown>) {
  const body = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name, arguments: args } });
  const req = { method: 'POST', headers: new Map<string, string>(), text: () => Promise.resolve(body) } as unknown as HttpRequest;
  const res = await mcp(req, ctx);
  const result = (res.jsonBody as { result?: { content?: Array<{ text: string }>; isError?: boolean } }).result;
  const text = result?.content?.[0]?.text ?? '';
  const isError = result?.isError ?? false;
  return { text, isError, json: isError ? undefined : (JSON.parse(text) as Record<string, unknown>) };
}

const readers: Array<[string, (item: string, extra?: Record<string, unknown>) => Promise<Awaited<ReturnType<typeof callTool>>>]> = [
  ['read_file', (item, extra) => callTool('read_file', { siteId: SITE_ID, itemId: item, ...extra })],
  ['read_onedrive_file', (item, extra) => callTool('read_onedrive_file', { itemId: item, ...extra })],
  ['get_attachments', (item, extra) => callTool('get_attachments', { messageId: 'm1', attachmentId: item, ...extra })],
];

beforeEach(() => {
  mockBlocked = new Set([BLOCKED]);
  mockExtractCalls.length = 0;
  graphCalls.length = 0;
  jest.spyOn(console, 'warn').mockImplementation(() => undefined);
});
afterEach(() => jest.restoreAllMocks());

describe.each(readers)('%s', (_tool, read) => {
  it('returns extracted text for a Word file with format "text"', async () => {
    const r = await read('doc', { format: 'text' });
    expect(r.isError).toBe(false);
    expect(r.json).toMatchObject({ content: 'Synthetic plan text\nSecond paragraph\n', encoding: 'text', textFormat: 'docx', truncated: false, units: 1 });
    expect(mockExtractCalls).toEqual(['docx']);
  });

  it('returns extracted text for a PDF with format "text"', async () => {
    const r = await read('pdf', { format: 'text' });
    expect(r.json?.encoding).toBe('text');
    expect(String(r.json?.content)).toContain('Synthetic report page');
  });

  it('returns the raw bytes as before without format, and with format "raw"', async () => {
    for (const extra of [{}, { format: 'raw' }]) {
      const r = await read('doc', extra);
      expect(r.json).toMatchObject({ encoding: 'base64', content: FILES.doc.bytes.toString('base64') });
    }
    expect(mockExtractCalls).toEqual([]);
  });

  it('refuses a file whose own bytes carry a blocked label, and never starts the extractor', async () => {
    const r = await read('bytesBlocked', { format: 'text' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(mockExtractCalls).toEqual([]);
  });

  it('refuses a type it cannot extract, naming the supported ones', async () => {
    const r = await read('png', { format: 'text' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('Text extraction supports Word (.docx), PowerPoint (.pptx), Excel (.xlsx) and PDF');
    expect(r.text).toContain('without format');
  });

  it('fails cleanly on a malformed file', async () => {
    const r = await read('broken', { format: 'text' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('not a readable docx file');
    expect(mockExtractCalls).toEqual(['docx']);
    // With blocking on, a package too broken to read a label from never reaches the extractor.
    const t = await read('truncated', { format: 'text' });
    expect(t.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(mockExtractCalls).toEqual(['docx']);
    // With nothing blocked the gate stays out of the way and the extractor refuses it.
    mockBlocked = new Set();
    const u = await read('truncated', { format: 'text' });
    expect(u.isError).toBe(true);
    expect(u.text).toContain('not a readable docx file');
  });

  it('refuses a format value it does not know', async () => {
    const r = await read('doc', { format: 'markdown' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('format must be "raw" or "text"');
  });

  it('returns a CSV typed application/vnd.ms-excel as text, in both formats', async () => {
    expect((await read('csv')).json).toMatchObject({ encoding: 'utf-8', content: 'a,b\n1,2\n' });
    expect((await read('csv', { format: 'text' })).json).toMatchObject({ encoding: 'utf-8', content: 'a,b\n1,2\n' });
  });

  it('returns a binary legacy .xls as base64, not as mangled UTF-8', async () => {
    // This fixture is only an OLE header, which the label gate rightly can't read a label from.
    mockBlocked = new Set();
    const r = await read('xls');
    expect(r.json).toMatchObject({ encoding: 'base64', content: XLS_BYTES.toString('base64') });
  });
});

describe('drive files with a blocked label in Graph', () => {
  it.each([
    ['read_file', { siteId: SITE_ID, itemId: 'graphBlocked', format: 'text' }],
    ['read_onedrive_file', { itemId: 'graphBlocked', format: 'text' }],
  ])('%s refuses before downloading', async (tool, args) => {
    const r = await callTool(tool, args);
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(graphCalls.some((c) => c.startsWith('STREAM'))).toBe(false);
    expect(mockExtractCalls).toEqual([]);
  });
});

describe('get_attachments', () => {
  it('refuses format without an attachment id', async () => {
    const r = await callTool('get_attachments', { messageId: 'm1', format: 'text' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain('format applies only when downloading one attachment');
  });
});
