/**
 * Sensitivity label blocking, end to end through the MCP endpoint and the REST
 * routes: a blocked label stops content before it reaches the caller, on every
 * surface that returns content or a preview, and each refusal is audited with the
 * label id. The gate's own rules are in sensitivityLabels.test.ts.
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import { GraphError } from '@microsoft/microsoft-graph-client';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import type { AuthResult } from '../services/authMiddleware.js';
import { labelledDocx, msipLabelsHeader, prefixedPdf, unlabelledDocx } from './fixtures/labelledFiles.js';

const TENANT = 'label-tenant';
const USER = 'user-label';
const SESSION = { userId: USER, tenantId: TENANT, email: 'label@example.com' };
const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const ALLOWED = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';
const SECRET = 'TOP-SECRET-BODY';

// ── Graph mock ──

let fileLabels: string[] = [];
/** Name of drive item `item-1`. */
let fileName = 'deal.docx';
/** Bytes drive item `item-1` downloads as. */
let fileContent: Buffer = Buffer.from(SECRET);
/** Label ids per drive item id, for listings; absent = `fileLabels`. */
let fileLabelsById: Record<string, string[]> = {};
/** Bytes per drive item id; absent = `fileContent`. */
let fileContentById: Record<string, Buffer> = {};
/** SharePoint search hits, each with a summary drawn from the file's text. */
const SEARCH_HITS = ['item-1', 'item-3'].map((id) => ({
  summary: `${SECRET} summary ${id}`,
  resource: {
    id, name: `${id}.docx`, size: 10,
    webUrl: `https://contoso.sharepoint.com/sites/s1/Shared%20Documents/${id}.docx`,
    parentReference: { siteId: 's1', driveId: 'd1' },
  },
}));
/** Label header per event id; absent = unlabelled, `UNREADABLE` = the label read fails. */
let eventLabels: Record<string, string> = {};
const UNREADABLE = 'unreadable';
/** Label header per message id; absent = unlabelled. */
let messageLabels: Record<string, string> = {};
const graphCalls: string[] = [];

function messageResource(id: string) {
  return {
    id,
    subject: `subject ${id}`,
    from: { emailAddress: { address: 'a@example.com' } },
    toRecipients: [],
    ccRecipients: [],
    receivedDateTime: '2026-12-01T00:00:00Z',
    bodyPreview: `${SECRET} preview ${id}`,
    body: { contentType: 'text', content: `${SECRET} ${id}` },
    parentFolderId: '',
  };
}

/**
 * SharePoint lists: `lib` is a document library (drive `d1`) whose rows are a
 * blocked file, an allowed file and a folder; `plain` has no drive; `broken`'s
 * drive lookup fails. A row carries its drive item only when the read expands it.
 */
const LIST_ROWS: Record<string, Array<{ id: string; fields: Record<string, string>; driveItem?: Record<string, unknown> }>> = {
  lib: [
    { id: '1', fields: { FileLeafRef: 'deal.docx' }, driveItem: { id: 'f1', name: 'deal.docx', size: 10 } },
    { id: '2', fields: { FileLeafRef: 'ok.docx' }, driveItem: { id: 'f2', name: 'ok.docx', size: 10 } },
    { id: '3', fields: { FileLeafRef: 'Board' }, driveItem: { id: 'fo1', name: 'Board', folder: { childCount: 1 } } },
  ],
  plain: [{ id: '1', fields: { Title: 'Row one' } }, { id: '2', fields: { Title: 'Row two' } }],
  broken: [{ id: '1', fields: { Title: 'Row one' } }],
};

function graphApi(path: string) {
  let expanded = false;
  let expandArg = '';
  const chain = {
    select: () => chain,
    expand: (arg?: string) => { expanded = true; expandArg = arg ?? ''; return chain; },
    orderby: () => chain,
    top: () => chain,
    filter: () => chain,
    header: () => chain,
    post: async () => {
      graphCalls.push(`POST ${path}`);
      if (path.endsWith('/extractSensitivityLabels')) {
        const id = /\/items\/([^/]+)\//.exec(path)?.[1] ?? '';
        const labels = fileLabelsById[id] ?? fileLabels;
        return { value: { labels: labels.map((sensitivityLabelId) => ({ sensitivityLabelId })) } };
      }
      if (path === '/search/query') return { value: [{ hitsContainers: [{ hits: SEARCH_HITS, moreResultsAvailable: false }] }] };
      if (path.endsWith('/events')) return { id: 'e-new' };
      // A move gives the message a new id: m1 lands as m1-moved.
      const moved = /\/messages\/([^/]+)\/move$/.exec(path);
      if (moved) return { id: `${moved[1]}-moved`, subject: `subject ${moved[1]}`, parentFolderId: 'f2' };
      if (path === '/me/calendar/getSchedule') {
        return { value: [{ scheduleId: 'a@example.com', availabilityView: '2', scheduleItems: [{ status: 'busy', subject: 'Board subject', start: { dateTime: 's' }, end: { dateTime: 'e' } }] }] };
      }
      throw new Error(`unexpected POST ${path}`);
    },
    delete: async () => {
      graphCalls.push(`DELETE ${path}`);
    },
    patch: async (body: { name?: string }) => {
      graphCalls.push(`PATCH ${path}`);
      if (path === '/me/drive/items/item-1') {
        if (body.name) fileName = body.name;
        return { id: 'item-1', name: fileName };
      }
      const ev = /\/events\/([^/]+)$/.exec(path);
      if (ev) return { id: ev[1], subject: 'Board subject' };
      const msg = /\/messages\/([^/]+)$/.exec(path);
      if (msg) return { id: msg[1], subject: `subject ${msg[1]}`, webLink: 'https://example.com/m' };
      throw new Error(`unexpected PATCH ${path}`);
    },
    get: async () => {
      graphCalls.push(`GET ${path}`);
      const listDrive = /^\/sites\/s1\/lists\/([^/]+)\/drive$/.exec(path);
      if (listDrive) {
        if (listDrive[1] === 'lib') return { id: 'd1' };
        if (listDrive[1] === 'plain') throw new GraphError(404, 'itemNotFound');
        throw new GraphError(500, 'generalException');
      }
      const listItems = /^\/sites\/s1\/lists\/([^/]+)\/items$/.exec(path);
      if (listItems) {
        const withDriveItem = expandArg.includes('driveItem');
        return { value: (LIST_ROWS[listItems[1]] ?? []).map(({ driveItem, ...row }) => (withDriveItem && driveItem ? { ...row, driveItem } : row)) };
      }
      if (path === '/me/drive/items/item-1') {
        return { id: 'item-1', name: fileName, size: 10, file: { mimeType: 'application/octet-stream' }, parentReference: { path: '/drive/root:' } };
      }
      if (path === '/me/drive/items/folder-1') return { id: 'folder-1', name: 'Board', folder: { childCount: 0 }, parentReference: { path: '/drive/root:' } };
      if (path.endsWith('/root/children')) {
        return {
          value: [
            { id: 'folder-1', name: 'Board', folder: { childCount: 2 }, parentReference: { path: '/drive/root:' } },
            { id: 'item-1', name: 'deal.docx', file: { mimeType: 'application/octet-stream' }, size: 10, parentReference: { path: '/drive/root:' } },
            { id: 'item-2', name: 'legacy.xls', file: { mimeType: 'application/vnd.ms-excel' }, size: 10, parentReference: { path: '/drive/root:' } },
          ],
        };
      }
      if (path.endsWith('/attachments')) {
        return {
          value: [
            { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a1', name: 'deal.docx', contentType: 'application/octet-stream', size: 10 },
            { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a2', name: 'photo.png', contentType: 'image/png', size: 10 },
          ],
        };
      }
      if (path.startsWith('/me/calendarView') || path === '/me/events') {
        return { value: [{ id: 'e1', subject: 'Board subject' }, { id: 'e2', subject: 'Lunch' }] };
      }
      const msg = /\/messages\/([^/]+)$/.exec(path);
      if (msg) {
        if (expanded) {
          const header = messageLabels[msg[1]];
          return { id: msg[1], singleValueExtendedProperties: header ? [{ id: 'String {00020386-0000-0000-c000-000000000046} Name msip_labels', value: header }] : [] };
        }
        return messageResource(msg[1]);
      }
      if (path.endsWith('/messages')) return { value: [messageResource('m1'), messageResource('m2')] };
      const att = /\/attachments\/([^/]+)$/.exec(path);
      if (att) {
        const [name, bytes] = attachmentFile(att[1]);
        return { '@odata.type': '#microsoft.graph.fileAttachment', id: att[1], name, size: bytes.length, contentType: 'application/octet-stream', contentBytes: bytes.toString('base64') };
      }
      const ev = /\/events\/([^/]+)$/.exec(path);
      if (ev) {
        if (expanded) {
          const header = eventLabels[ev[1]];
          if (header === UNREADABLE) throw Object.assign(new Error('label read failed'), { statusCode: 500 });
          return { id: ev[1], singleValueExtendedProperties: header ? [{ id: 'String {00020386-0000-0000-C000-000000000046} Name msip_labels', value: header }] : [] };
        }
        return { id: ev[1], subject: 'Board', body: { content: SECRET } };
      }
      throw new Error(`unexpected GET ${path}`);
    },
    getStream: async () => {
      graphCalls.push(`STREAM ${path}`);
      // An attachment list judges each file by its raw bytes at $value.
      const att = /\/attachments\/([^/]+)\/\$value$/.exec(path);
      if (att) return Readable.from([attachmentFile(att[1])[1]]);
      const item = /\/items\/([^/]+)\/content$/.exec(path)?.[1] ?? '';
      return Readable.from([fileContentById[item] ?? fileContent]);
    },
  };
  return chain;
}

/** a2 is a real photo; every other attachment is a labelled document, a3 attached with no extension, a8 a PDF behind a preamble with none. */
function attachmentFile(id: string): [string, Buffer] {
  if (id === 'a8') return ['scan', prefixedPdf(BLOCKED)];
  return id === 'a2' ? ['photo.png', Buffer.from('\x89PNG image')] : [id === 'a3' ? 'scan' : 'deal.docx', labelledDocx(BLOCKED)];
}

const mockLogAccess = jest.fn();

/** The tenant's blocked labels; emptied to test a tenant with nothing to enforce. */
let mockBlocked: Set<string> = new Set();
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: async () => mockBlocked }));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: () => Promise.resolve({ userId: USER, session: SESSION } as unknown as AuthResult),
  checkGlobalAdmin: () => Promise.resolve(false),
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => Promise.resolve(['sharepoint', 'onedrive', 'mail', 'calendar']),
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
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email }),
}));
jest.mock('../services/denyList.js', () => ({
  canonicalizePath: jest.requireActual<typeof import('../services/denyList.js')>('../services/denyList.js').canonicalizePath,
  isPathDenied: () => Promise.resolve(false),
  filterDeniedPaths: (_t: string, _u: string, _s: string, items: unknown[]) => Promise.resolve(items),
  filterDeniedSearchHits: (_t: string, _u: string, items: unknown[]) => Promise.resolve(items),
}));
jest.mock('../services/mailboxOwner.js', () => ({ resolveDenySubject: async (_g: unknown, userId: string) => userId }));
jest.mock('../services/containerResolver.js', () => ({
  ...jest.requireActual<typeof import('../services/containerResolver.js')>('../services/containerResolver.js'),
  resolveMailFolderName: () => Promise.resolve(null),
}));
jest.mock('../services/calendarAccess.js', () => ({ checkCalendarAccess: async () => null }));
jest.mock('../services/outboundPolicy.js', () => ({
  ...jest.requireActual<typeof import('../services/outboundPolicy.js')>('../services/outboundPolicy.js'),
  enforceOutboundPolicy: () => Promise.resolve(),
  enforceEventUpdatePolicy: () => Promise.resolve(),
}));
const mockGetTenantId = jest.fn<(userId: string) => Promise<string>>();
jest.mock('../services/tokenCache.js', () => ({
  getTenantId: (userId: string) => mockGetTenantId(userId),
  getTenantIdFromSession: () => TENANT,
  getValidAccessTokenForSession: () => Promise.resolve('fake-token'),
}));
jest.mock('../services/graphClient.js', () => ({ createGraphClient: () => ({ api: graphApi }) }));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (handler: unknown) => handler }));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

import { app } from '@azure/functions';
import '../functions/mcp/mcpEndpoint.js';
import '../functions/onedrive/readOneDriveFile.js';
import '../functions/mail/readMessage.js';
import '../functions/onedrive/listOneDriveFolders.js';
import '../functions/calendar/listEvents.js';
import '../functions/mail/getAttachment.js';
import '../functions/mail/moveMessage.js';
import '../functions/mail/updateMessage.js';
import '../functions/calendar/updateEvent.js';
import '../functions/sharepoint/searchSharepoint.js';
import '../functions/sharepoint/listListItems.js';
import { LABEL_REFUSAL_PREFIX } from '../services/sensitivityLabels.js';

type Handler = (req: HttpRequest, ctx: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: { handler: Handler }) => void>;
const routes = new Map(httpMock.mock.calls.map((c) => [c[0], c[1].handler]));
const route = (name: string): Handler => {
  const h = routes.get(name);
  if (!h) throw new Error(`${name} not registered`);
  return h;
};
const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;

async function callTool(name: string, args: Record<string, unknown>) {
  const body = JSON.stringify({ jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name, arguments: args } });
  const req = { method: 'POST', headers: new Map<string, string>(), text: () => Promise.resolve(body) } as unknown as HttpRequest;
  const res = await route('mcpEndpoint')(req, ctx);
  const result = (res.jsonBody as { result?: { content?: Array<{ text: string }>; isError?: boolean } }).result;
  return { text: result?.content?.[0]?.text ?? '', isError: result?.isError ?? false };
}

function restRequest(params: Record<string, string>): HttpRequest {
  return { method: 'GET', url: 'https://example.com/api', query: new URLSearchParams(), params, headers: new Map<string, string>() } as unknown as HttpRequest;
}

function deniedRows(): Array<Record<string, unknown>> {
  return mockLogAccess.mock.calls.map((c) => c[0] as Record<string, unknown>).filter((r) => r.result === 'denied');
}

function restWrite(method: string, params: Record<string, string>, body: unknown): HttpRequest {
  return { ...restRequest(params), method, json: () => Promise.resolve(body) } as unknown as HttpRequest;
}

beforeEach(() => {
  mockBlocked = new Set([BLOCKED]);
  fileName = 'deal.docx';
  fileContent = Buffer.from(SECRET);
  fileLabels = [];
  fileLabelsById = {};
  fileContentById = {};
  messageLabels = {};
  eventLabels = { e1: msipLabelsHeader(BLOCKED) };
  graphCalls.length = 0;
  mockLogAccess.mockReset();
  mockGetTenantId.mockReset();
  mockGetTenantId.mockResolvedValue(TENANT);
});

describe('files', () => {
  it('MCP read_onedrive_file refuses a blocked label before downloading, and audits the label id', async () => {
    fileLabels = [BLOCKED];
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain(SECRET);
    expect(graphCalls.some((c) => c.startsWith('STREAM'))).toBe(false);
    const rows = deniedRows();
    expect(rows).toHaveLength(1);
    expect(rows[0]).toMatchObject({ operation: 'read_onedrive_file', source: 'mcp', reason: `sensitivity label ${BLOCKED} blocked`, resource: '/me/drive/items/item-1' });
  });

  it('MCP read_onedrive_file still reads a file whose label is allowed', async () => {
    fileLabels = [ALLOWED];
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(false);
    expect(deniedRows()).toHaveLength(0);
  });

  // Every legacy binary type SharePoint and OneDrive report a label for.
  it.each([
    'deal.doc', 'tpl.dot', 'model.xls', 'tpl.xlt', 'addin.xla', 'chart.xlc', 'macro.xlm', 'space.xlw',
    'board.ppt', 'tpl.pot', 'show.pps', 'addin.ppa', 'flow.vsd', 'stencil.vss', 'tpl.vst',
  ])('MCP read_onedrive_file refuses a legacy Office file (%s) with a blocked label before downloading', async (name) => {
    fileName = name;
    fileLabels = [BLOCKED];
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain(SECRET);
    expect(graphCalls).toContain('POST /me/drive/items/item-1/extractSensitivityLabels');
    expect(graphCalls.some((c) => c.startsWith('STREAM'))).toBe(false);
    expect(deniedRows()[0]).toMatchObject({ reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('REST GET /api/onedrive/files/{id} returns 403 for a legacy Office file with a blocked label', async () => {
    fileName = 'model.xls';
    fileLabels = [BLOCKED];
    const res = await route('readOneDriveFile')(restRequest({ itemId: 'item-1' }), ctx);
    expect(res.status).toBe(403);
    expect(JSON.stringify(res.jsonBody)).not.toContain(SECRET);
  });

  // A rename keeps the label: SharePoint still reports it, and the bytes still carry it.
  it('MCP read_onedrive_file refuses a blocked file renamed by move_onedrive_item to an extension that carries no label', async () => {
    fileLabels = [BLOCKED];
    const moved = await callTool('move_onedrive_item', { itemId: 'item-1', destinationFolderId: 'folder-1', newName: 'report.zip' });
    expect(moved.isError).toBe(false);
    expect(fileName).toBe('report.zip');
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(graphCalls).toContain('POST /me/drive/items/item-1/extractSensitivityLabels');
    expect(graphCalls.some((c) => c.startsWith('STREAM'))).toBe(false);
    expect(deniedRows()[0]).toMatchObject({ operation: 'read_onedrive_file', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it.each(['report.zip', 'report.bin', 'report'])('refuses a renamed file (%s) whose own bytes carry a blocked label Graph does not report, on MCP and REST', async (name) => {
    fileName = name;
    fileContent = labelledDocx(BLOCKED);
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain(fileContent.toString('base64'));
    const res = await route('readOneDriveFile')(restRequest({ itemId: 'item-1' }), ctx);
    expect(res.status).toBe(403);
    expect(deniedRows().map((row) => row.reason)).toEqual([`sensitivity label ${BLOCKED} blocked`, `sensitivity label ${BLOCKED} blocked`]);
  });

  it.each(['report.bin', 'report'])('refuses a renamed PDF (%s) whose blocked label sits behind a preamble, on MCP and REST', async (name) => {
    fileName = name;
    fileContent = prefixedPdf(BLOCKED);
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain(fileContent.toString('base64'));
    const res = await route('readOneDriveFile')(restRequest({ itemId: 'item-1' }), ctx);
    expect(res.status).toBe(403);
    expect(deniedRows().map((row) => row.reason)).toEqual([`sensitivity label ${BLOCKED} blocked`, `sensitivity label ${BLOCKED} blocked`]);
  });

  it('still reads a file of a type that carries no label', async () => {
    fileName = 'notes.txt';
    const r = await callTool('read_onedrive_file', { itemId: 'item-1' });
    expect(r.isError).toBe(false);
    expect(deniedRows()).toHaveLength(0);
  });

  it('REST GET /api/onedrive/files/{id} returns 403 for a blocked label', async () => {
    fileLabels = [BLOCKED];
    const res = await route('readOneDriveFile')(restRequest({ itemId: 'item-1' }), ctx);
    expect(res.status).toBe(403);
    expect(JSON.stringify(res.jsonBody)).toContain(LABEL_REFUSAL_PREFIX);
    expect(deniedRows()[0]).toMatchObject({ operation: 'onedrive.get', source: 'http', reason: `sensitivity label ${BLOCKED} blocked` });
  });
});

describe('search hits Graph reports no label for', () => {
  // Graph answers 200 with an empty label list for both hits; item-1 carries a blocked label inside it.
  beforeEach(() => {
    fileContentById = { 'item-1': labelledDocx(BLOCKED), 'item-3': unlabelledDocx() };
  });

  it('MCP search_sharepoint drops a hit whose own bytes carry a blocked label, and audits it', async () => {
    const r = await callTool('search_sharepoint', { q: 'deal' });
    expect(r.isError).toBe(false);
    expect((JSON.parse(r.text) as { results: Array<{ id: string }> }).results.map((h) => h.id)).toEqual(['item-3']);
    expect(r.text).not.toContain('item-1');
    expect(graphCalls).toEqual(expect.arrayContaining(['STREAM /drives/d1/items/item-1/content', 'STREAM /drives/d1/items/item-3/content']));
    expect(deniedRows()).toEqual([expect.objectContaining({ operation: 'search_sharepoint', resource: '/drives/d1/items/item-1', reason: `sensitivity label ${BLOCKED} blocked` })]);
  });

  it('REST GET /api/sharepoint/search leaves the hit out, summary included', async () => {
    const req = { ...restRequest({}), query: new URLSearchParams({ q: 'deal' }) } as unknown as HttpRequest;
    const res = await route('searchSharepoint')(req, ctx);
    expect(res.status).toBe(200);
    const body = res.jsonBody as { results: Array<{ id: string; summary: string }> };
    expect(body.results.map((h) => h.id)).toEqual(['item-3']);
    expect(JSON.stringify(body)).not.toContain('summary item-1');
    expect(deniedRows()).toEqual([expect.objectContaining({ operation: 'sharepoint.get', source: 'http', resource: '/drives/d1/items/item-1', reason: `sensitivity label ${BLOCKED} blocked` })]);
  });

  it('MCP list_onedrive lists a file by name while Microsoft reports no label for it, and reads none of it', async () => {
    // docs/sensitivity-labels.md: a listing returns names only and takes Graph's empty answer.
    fileContentById = { 'item-1': labelledDocx(BLOCKED) };
    const r = await callTool('list_onedrive', {});
    expect((JSON.parse(r.text) as { items: Array<{ id: string }> }).items.map((i) => i.id)).toEqual(['folder-1', 'item-1', 'item-2']);
    expect(graphCalls.filter((c) => c.startsWith('STREAM'))).toEqual([]);
  });

  it('with no label blocked, a search makes no label call', async () => {
    mockBlocked = new Set();
    const r = await callTool('search_sharepoint', { q: 'deal' });
    expect((JSON.parse(r.text) as { results: Array<{ id: string }> }).results.map((h) => h.id)).toEqual(['item-1', 'item-3']);
    expect(graphCalls).toEqual(['POST /search/query']);
  });
});

describe('listings', () => {
  describe('SharePoint list items', () => {
    const rowIds = (text: string) => (JSON.parse(text) as { items: Array<{ id: string }> }).items.map((i) => i.id);
    const listRequest = (listId: string) => ({ ...restRequest({}), query: new URLSearchParams({ siteId: 's1', listId }) }) as unknown as HttpRequest;

    it('MCP list_sharepoint_list_items drops a library row whose file label is blocked, keeps other files and folders, and audits the drop', async () => {
      fileLabelsById = { f1: [BLOCKED], f2: [ALLOWED] };
      const r = await callTool('list_sharepoint_list_items', { siteId: 's1', listId: 'lib' });
      expect(r.isError).toBe(false);
      expect(rowIds(r.text)).toEqual(['2', '3']);
      expect(r.text).not.toContain('deal.docx');
      // One label lookup per file; the folder row costs none, and nothing is downloaded.
      expect(graphCalls.filter((c) => c.startsWith('POST'))).toEqual(['f1', 'f2'].map((id) => `POST /drives/d1/items/${id}/extractSensitivityLabels`));
      expect(graphCalls.some((c) => c.startsWith('STREAM'))).toBe(false);
      expect(deniedRows()).toEqual([expect.objectContaining({ operation: 'list_sharepoint_list_items', resource: '/drives/d1/items/f1', reason: `sensitivity label ${BLOCKED} blocked` })]);
    });

    it('REST GET /api/sharepoint/lists/items drops a blocked library row', async () => {
      fileLabelsById = { f1: [BLOCKED], f2: [ALLOWED] };
      const res = await route('listListItems')(listRequest('lib'), ctx);
      expect(res.status).toBe(200);
      expect((res.jsonBody as { items: Array<{ id: string }> }).items.map((i) => i.id)).toEqual(['2', '3']);
      expect(JSON.stringify(res.jsonBody)).not.toContain('deal.docx');
      expect(deniedRows()).toEqual([expect.objectContaining({ operation: 'sharepoint.listItems', source: 'http', resource: '/drives/d1/items/f1' })]);
    });

    it('returns a plain list\'s rows with no label lookup', async () => {
      const r = await callTool('list_sharepoint_list_items', { siteId: 's1', listId: 'plain' });
      expect(rowIds(r.text)).toEqual(['1', '2']);
      expect(graphCalls.some((c) => c.startsWith('POST'))).toBe(false);
      expect(deniedRows()).toEqual([]);
    });

    it('drops every row when it can\'t tell whether the list is a library (fail closed)', async () => {
      const r = await callTool('list_sharepoint_list_items', { siteId: 's1', listId: 'broken' });
      expect(rowIds(r.text)).toEqual([]);
      expect(r.text).not.toContain('Row one');
      expect(deniedRows()).toEqual([expect.objectContaining({ reason: expect.stringMatching(/could not be addressed/) })]);
    });

    it('makes no extra Graph call with no label blocked', async () => {
      mockBlocked = new Set();
      const r = await callTool('list_sharepoint_list_items', { siteId: 's1', listId: 'lib' });
      expect(rowIds(r.text)).toEqual(['1', '2', '3']);
      expect(graphCalls).toEqual(['GET /sites/s1/lists/lib/items']);
    });
  });

  it('MCP list_onedrive drops a file with a blocked label, keeps folders and other files, and audits the drop', async () => {
    fileLabelsById = { 'item-1': [BLOCKED], 'item-2': [ALLOWED] };
    const r = await callTool('list_onedrive', {});
    expect(r.isError).toBe(false);
    expect((JSON.parse(r.text) as { items: Array<{ id: string }> }).items.map((i) => i.id)).toEqual(['folder-1', 'item-2']);
    expect(r.text).not.toContain('deal.docx');
    expect(deniedRows()).toEqual([expect.objectContaining({ operation: 'list_onedrive', resource: '/me/drive/items/item-1', reason: `sensitivity label ${BLOCKED} blocked` })]);
  });

  it('MCP list_onedrive drops a legacy Office file whose label Graph reports as blocked', async () => {
    fileLabelsById = { 'item-2': [BLOCKED] };
    const r = await callTool('list_onedrive', {});
    expect(r.text).not.toContain('legacy.xls');
    expect(deniedRows()[0]).toMatchObject({ resource: '/me/drive/items/item-2' });
  });

  it('MCP list_folders with includeFiles drops a file with a blocked label', async () => {
    fileLabelsById = { 'item-1': [BLOCKED] };
    const r = await callTool('list_folders', { siteId: 's1', includeFiles: true });
    expect(r.isError).toBe(false);
    expect((JSON.parse(r.text) as { items: Array<{ id: string }> }).items.map((i) => i.id)).toEqual(['folder-1', 'item-2']);
    expect(deniedRows()[0]).toMatchObject({ operation: 'list_folders', resource: '/sites/s1/drive/items/item-1' });
  });

  it('MCP list_events drops an event with a blocked label, subject and all', async () => {
    const r = await callTool('list_events', { startDateTime: '2026-12-01', endDateTime: '2026-12-08' });
    expect(r.isError).toBe(false);
    expect((JSON.parse(r.text) as { items: Array<{ id: string }> }).items.map((e) => e.id)).toEqual(['e2']);
    expect(r.text).not.toContain('Board subject');
    expect(deniedRows()[0]).toMatchObject({ operation: 'list_events', resource: '/me/events/e1' });
  });

  it('MCP get_attachments list refuses a message with a blocked label', async () => {
    messageLabels = { m1: msipLabelsHeader(BLOCKED) };
    const r = await callTool('get_attachments', { messageId: 'm1' });
    expect(r.isError).toBe(true);
    expect(r.text).not.toContain('deal.docx');
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1' });
  });

  it('MCP get_attachments list drops an attachment whose own bytes carry a blocked label', async () => {
    const r = await callTool('get_attachments', { messageId: 'm1' });
    expect(r.isError).toBe(false);
    expect((JSON.parse(r.text) as { attachments: Array<{ id: string }> }).attachments.map((a) => a.id)).toEqual(['a2']);
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1/attachments/a1' });
  });

  it('REST listings drop blocked files, events and attachments', async () => {
    fileLabelsById = { 'item-1': [BLOCKED] };
    const files = await route('listOneDriveItems')(restRequest({}), ctx);
    expect((files.jsonBody as { items: Array<{ id: string }> }).items.map((i) => i.id)).toEqual(['folder-1', 'item-2']);
    const events = await route('listEvents')(restRequest({}), ctx);
    expect((events.jsonBody as { events: Array<{ id: string }> }).events.map((e) => e.id)).toEqual(['e2']);
    const atts = await route('getAttachment')(restRequest({ messageId: 'm1' }), ctx);
    expect((atts.jsonBody as { attachments: Array<{ id: string }> }).attachments.map((a) => a.id)).toEqual(['a2']);
    expect(deniedRows().map((r) => [r.operation, r.resource])).toEqual([
      ['onedrive.list', '/me/drive/items/item-1'],
      ['calendar.list', '/me/events/e1'],
      ['mail.get', '/me/messages/m1/attachments/a1'],
    ]);
  });
});

describe('mail and calendar', () => {
  it('MCP read_message refuses a message with a blocked label', async () => {
    messageLabels = { m1: msipLabelsHeader(BLOCKED) };
    const r = await callTool('read_message', { messageId: 'm1' });
    expect(r.isError).toBe(true);
    expect(r.text).not.toContain(SECRET);
    expect(deniedRows()[0]).toMatchObject({ operation: 'read_message', resource: '/me/messages/m1', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP read_message returns an unlabelled message', async () => {
    const r = await callTool('read_message', { messageId: 'm1' });
    expect(r.isError).toBe(false);
    expect(r.text).toContain(SECRET);
  });

  it('MCP list_messages drops a blocked message and its preview, and keeps the rest', async () => {
    messageLabels = { m2: msipLabelsHeader(BLOCKED) };
    const r = await callTool('list_messages', {});
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(parsed.items.map((m) => m.id)).toEqual(['m1']);
    expect(r.text).not.toContain('preview m2');
    expect(deniedRows()[0]).toMatchObject({ operation: 'list_messages', resource: '/me/messages/m2' });
  });

  it('MCP get_attachments refuses an attachment whose own bytes carry a blocked label', async () => {
    const r = await callTool('get_attachments', { messageId: 'm1', attachmentId: 'a1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1/attachments/a1' });
  });

  it('MCP get_attachments refuses an attachment with no extension whose bytes carry a blocked label', async () => {
    const r = await callTool('get_attachments', { messageId: 'm1', attachmentId: 'a3' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1/attachments/a3', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP get_attachments refuses an extensionless PDF whose blocked label sits behind a preamble', async () => {
    const r = await callTool('get_attachments', { messageId: 'm1', attachmentId: 'a8' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1/attachments/a8', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP reply_to_message refuses to quote a blocked message into a draft', async () => {
    messageLabels = { m1: msipLabelsHeader(BLOCKED) };
    const r = await callTool('reply_to_message', { messageId: 'm1', comment: 'hi' });
    expect(r.isError).toBe(true);
    expect(graphCalls.some((c) => c.includes('createReply'))).toBe(false);
    expect(deniedRows()[0]).toMatchObject({ operation: 'reply_to_message' });
  });

  it('REST GET /api/mail/messages/{id} returns 403 for a blocked label', async () => {
    messageLabels = { m1: msipLabelsHeader(BLOCKED) };
    const res = await route('readMessage')(restRequest({ messageId: 'm1' }), ctx);
    expect(res.status).toBe(403);
    expect(JSON.stringify(res.jsonBody)).not.toContain(SECRET);
  });

  it('MCP get_event refuses an event with a blocked label', async () => {
    const r = await callTool('get_event', { eventId: 'e1' });
    expect(r.isError).toBe(true);
    expect(r.text).not.toContain(SECRET);
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_event', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP move_event refuses to copy a blocked event into an unlabelled one', async () => {
    const r = await callTool('move_event', { eventId: 'e1', calendarId: 'cal-a', targetCalendarId: 'cal-b' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain(SECRET);
    expect(graphCalls.filter((c) => c.startsWith('POST') || c.startsWith('DELETE'))).toEqual([]);
    expect(deniedRows()[0]).toMatchObject({ operation: 'move_event', resource: '/me/calendars/cal-a/events/e1', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP move_event fails closed when the source label cannot be read', async () => {
    eventLabels = { e1: UNREADABLE };
    const r = await callTool('move_event', { eventId: 'e1', calendarId: 'cal-a', targetCalendarId: 'cal-b' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(graphCalls.filter((c) => c.startsWith('POST') || c.startsWith('DELETE'))).toEqual([]);
    expect(deniedRows()[0]).toMatchObject({ operation: 'move_event', reason: expect.stringMatching(/^sensitivity label unreadable/) });
  });

  it('MCP move_event moves an unlabelled event', async () => {
    eventLabels = {};
    const r = await callTool('move_event', { eventId: 'e2', calendarId: 'cal-a', targetCalendarId: 'cal-b' });
    expect(r.isError).toBe(false);
    expect(JSON.parse(r.text)).toMatchObject({ status: 'moved', eventId: 'e-new' });
    expect(graphCalls).toEqual(expect.arrayContaining(['POST /me/calendars/cal-b/events', 'DELETE /me/calendars/cal-a/events/e2']));
    expect(deniedRows()).toEqual([]);
  });
});

describe('subjects echoed by writes and free/busy', () => {
  it('MCP move_message withholds the subject of a blocked message, read at its new id, and audits it', async () => {
    messageLabels = { 'm1-moved': msipLabelsHeader(BLOCKED) };
    const r = await callTool('move_message', { messageId: 'm1', destinationFolderId: 'f2' });
    expect(r.isError).toBe(false);
    expect(JSON.parse(r.text)).toEqual({ id: 'm1-moved', status: 'moved' });
    expect(deniedRows()[0]).toMatchObject({ operation: 'move_message', resource: '/me/messages/m1-moved', reason: `subject withheld: sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP move_message returns the subject of an unlabelled message', async () => {
    const r = await callTool('move_message', { messageId: 'm1', destinationFolderId: 'f2' });
    expect(JSON.parse(r.text)).toEqual({ id: 'm1-moved', subject: 'subject m1', status: 'moved' });
    expect(deniedRows()).toEqual([]);
  });

  it('MCP update_event withholds the subject of a blocked event', async () => {
    const r = await callTool('update_event', { eventId: 'e1', location: 'Room 2' });
    expect(r.isError).toBe(false);
    expect(r.text).not.toContain('Board subject');
    expect(deniedRows()[0]).toMatchObject({ operation: 'update_event', resource: '/me/events/e1' });
  });

  it('MCP update_event withholds the subject when the label cannot be read', async () => {
    eventLabels = { e1: UNREADABLE };
    const r = await callTool('update_event', { eventId: 'e1', location: 'Room 2' });
    expect(r.text).not.toContain('Board subject');
    expect(deniedRows()[0]).toMatchObject({ operation: 'update_event', reason: expect.stringMatching(/^subject withheld: sensitivity label unreadable/) });
  });

  it('MCP update_event returns the subject of an unlabelled event', async () => {
    eventLabels = {};
    const r = await callTool('update_event', { eventId: 'e2', location: 'Room 2' });
    expect(JSON.parse(r.text)).toEqual({ id: 'e2', subject: 'Board subject', status: 'updated' });
  });

  it('MCP update_message withholds the subject of a blocked draft', async () => {
    messageLabels = { m1: msipLabelsHeader(BLOCKED) };
    const r = await callTool('update_message', { messageId: 'm1', body: 'new body' });
    expect(r.isError).toBe(false);
    expect(r.text).not.toContain('subject m1');
    expect(deniedRows()[0]).toMatchObject({ operation: 'update_message', resource: '/me/messages/m1' });
  });

  it('MCP get_schedule returns no subjects while a label is blocked', async () => {
    const r = await callTool('get_schedule', { schedules: ['a@example.com'], startDateTime: '2026-12-01T09:00:00', endDateTime: '2026-12-01T17:00:00' });
    expect(r.isError).toBe(false);
    expect(r.text).not.toContain('Board subject');
    const [schedule] = JSON.parse(r.text) as Array<{ busy: Array<Record<string, unknown>>; subjectsWithheld?: string }>;
    expect(schedule.busy).toEqual([{ status: 'busy', start: { dateTime: 's' }, end: { dateTime: 'e' } }]);
    expect(schedule.subjectsWithheld).toBe('sensitivity label policy');
  });

  it('MCP get_schedule returns subjects when no label is blocked', async () => {
    mockBlocked = new Set();
    const r = await callTool('get_schedule', { schedules: ['a@example.com'], startDateTime: '2026-12-01T09:00:00', endDateTime: '2026-12-01T17:00:00' });
    const [schedule] = JSON.parse(r.text) as Array<{ busy: Array<Record<string, unknown>>; subjectsWithheld?: string }>;
    expect(schedule.busy[0].subject).toBe('Board subject');
    expect(schedule.subjectsWithheld).toBeUndefined();
  });

  it('REST move, message update and event update withhold a blocked item\'s subject', async () => {
    messageLabels = { 'm1-moved': msipLabelsHeader(BLOCKED), m2: msipLabelsHeader(BLOCKED) };
    const moved = await route('moveMessage')(restWrite('POST', { messageId: 'm1' }, { destinationFolderId: 'f2' }), ctx);
    expect(moved.status).toBe(200);
    expect(JSON.stringify(moved.jsonBody)).not.toContain('subject m1');
    const updated = await route('updateMessage')(restWrite('PATCH', { messageId: 'm2' }, { body: 'x' }), ctx);
    expect(updated.status).toBe(200);
    expect(JSON.stringify(updated.jsonBody)).not.toContain('subject m2');
    const event = await route('updateEvent')(restWrite('PATCH', { eventId: 'e1' }, { location: 'Room 2' }), ctx);
    expect(event.status).toBe(200);
    expect(JSON.stringify(event.jsonBody)).not.toContain('Board subject');
    expect(deniedRows().map((r) => [r.operation, r.resource])).toEqual([
      ['mail.move', '/me/messages/m1-moved'],
      ['mail.update', '/me/messages/m2'],
      ['calendar.update', '/me/events/e1'],
    ]);
  });

  it('REST message update reports success when the session is evicted after the PATCH', async () => {
    messageLabels = { m2: msipLabelsHeader(BLOCKED) };
    // A fresh user-index lookup fails once the draft has been written.
    mockGetTenantId.mockImplementation(async () => {
      if (graphCalls.some((c) => c.startsWith('PATCH'))) throw new Error(`No session for user ${USER}`);
      return TENANT;
    });
    const updated = await route('updateMessage')(restWrite('PATCH', { messageId: 'm2' }, { body: 'x' }), ctx);
    expect(graphCalls).toContain('PATCH /me/messages/m2');
    expect(updated.status).toBe(200);
    expect(JSON.stringify(updated.jsonBody)).not.toContain('subject m2');
    expect(deniedRows().map((r) => [r.operation, r.resource])).toEqual([['mail.update', '/me/messages/m2']]);
  });
});
