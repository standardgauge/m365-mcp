/**
 * Sensitivity label blocking on the listing surfaces, end to end through the MCP
 * endpoint and the REST routes. A listing returns each item's name, subject,
 * size and dates, which are the item's metadata, so a labelled item a read would
 * refuse must not be named by a listing either: drive folder listings drop the
 * file, event listings drop the event, and an attachment list is refused for a
 * blocked message and drops an attachment whose own label is blocked. Each drop
 * is audited with the label id and no content.
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import type { AuthResult } from '../services/authMiddleware.js';
import { labelledDocx, unlabelledDocx, encryptedOfficeFile, msipLabelsHeader, labelledMime } from './fixtures/labelledFiles.js';

const TENANT = 'label-tenant';
const USER = 'user-label';
const SESSION = { userId: USER, tenantId: TENANT, email: 'label@example.com' };
const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const ALLOWED = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';
const MSIP_ID = 'String {00020386-0000-0000-C000-000000000046} Name msip_labels';

// ── Graph mock ──

/** Label ids extractSensitivityLabels reports per drive item id. */
let driveLabels: Record<string, string[]> = {};
/** Drive item ids whose extractSensitivityLabels call fails. */
let driveLabelFailures = new Set<string>();
/** msip_labels header per message or event id; absent = unlabelled. */
let outlookLabels: Record<string, string> = {};
/** Bytes each drive file downloads as, by item id; absent = an unlabelled docx. */
let driveBytes: Record<string, Buffer> = {};
/** Drive item ids whose content download fails. */
let driveDownloadFailures = new Set<string>();
/** Label inside each attachment's bytes, by attachment id; absent = unlabelled. */
let attachmentLabels: Record<string, string> = {};
/** When set, the blocked-label policy can't be read. */
let policyUnreadable = false;
const graphCalls: string[] = [];

const DRIVE_CHILDREN = [
  { id: 'f1', name: 'Board.docx', folder: { childCount: 2 }, parentReference: { path: '/drive/root:' }, lastModifiedDateTime: '2026-12-01T00:00:00Z' },
  { id: 'd1', name: 'Merger Plan.docx', file: { mimeType: 'application/octet-stream' }, size: 111, parentReference: { path: '/drive/root:' }, lastModifiedDateTime: '2026-12-02T00:00:00Z' },
  { id: 'd2', name: 'Budget.docx', file: { mimeType: 'application/octet-stream' }, size: 222, parentReference: { path: '/drive/root:' }, lastModifiedDateTime: '2026-12-03T00:00:00Z' },
  { id: 'd3', name: 'notes.txt', file: { mimeType: 'text/plain' }, size: 333, parentReference: { path: '/drive/root:' }, lastModifiedDateTime: '2026-12-04T00:00:00Z' },
];

const EVENTS = [
  { id: 'e1', subject: 'Project Falcon acquisition review', start: { dateTime: '2026-12-09T10:00:00' }, end: { dateTime: '2026-12-09T11:00:00' }, attendees: [] },
  { id: 'e2', subject: 'Team standup', start: { dateTime: '2026-12-09T12:00:00' }, end: { dateTime: '2026-12-09T12:15:00' }, attendees: [] },
];

const ATTACHMENTS = [
  { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a1', name: 'Term Sheet.docx', contentType: 'application/octet-stream', size: 10 },
  { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a2', name: 'readme.txt', contentType: 'text/plain', size: 20 },
  { '@odata.type': '#microsoft.graph.itemAttachment', id: 'a3', name: 'FW: Falcon pricing', contentType: 'message/rfc822', size: 30 },
];

function graphApi(path: string) {
  let expanded = false;
  const chain = {
    select: () => chain,
    expand: () => { expanded = true; return chain; },
    orderby: () => chain,
    top: () => chain,
    filter: () => chain,
    header: () => chain,
    post: async () => {
      graphCalls.push(`POST ${path}`);
      const m = /\/items\/([^/]+)\/extractSensitivityLabels$/.exec(path);
      if (m && driveLabelFailures.has(m[1])) throw new Error('label read failed');
      if (m) return { value: { labels: (driveLabels[m[1]] ?? []).map((sensitivityLabelId) => ({ sensitivityLabelId })) } };
      throw new Error(`unexpected POST ${path}`);
    },
    get: async () => {
      graphCalls.push(`GET ${path}`);
      if (path.endsWith('/root/children')) return { value: DRIVE_CHILDREN };
      const driveItem = /\/drive\/items\/([^/]+)$/.exec(path);
      if (driveItem) return DRIVE_CHILDREN.find((c) => c.id === driveItem[1]);
      if (path.startsWith('/me/calendarView') || path === '/me/events') return { value: EVENTS };
      const outlook = /\/(?:messages|events)\/([^/]+)$/.exec(path);
      if (outlook) {
        if (expanded) {
          const header = outlookLabels[outlook[1]];
          return { id: outlook[1], singleValueExtendedProperties: header ? [{ id: MSIP_ID, value: header }] : [] };
        }
        return { id: outlook[1], parentFolderId: '' };
      }
      if (path.endsWith('/attachments')) return { value: ATTACHMENTS };
      const att = /\/attachments\/([^/]+)$/.exec(path);
      if (att) {
        const listed = ATTACHMENTS.find((a) => a.id === att[1]);
        if (!listed) throw new Error(`unexpected attachment ${att[1]}`);
        if (listed['@odata.type'] === '#microsoft.graph.itemAttachment') return { ...listed };
        const label = attachmentLabels[att[1]];
        const bytes = listed.name.endsWith('.docx') ? labelledDocx(label ?? ALLOWED) : Buffer.from('plain text');
        return { ...listed, contentBytes: bytes.toString('base64') };
      }
      throw new Error(`unexpected GET ${path}`);
    },
    getStream: async () => {
      graphCalls.push(`STREAM ${path}`);
      const drive = /\/items\/([^/]+)\/content$/.exec(path);
      if (drive) {
        if (driveDownloadFailures.has(drive[1])) throw new Error('download failed');
        return Readable.from([driveBytes[drive[1]] ?? unlabelledDocx()]);
      }
      const att = /\/attachments\/([^/]+)\/\$value$/.exec(path);
      const label = att ? attachmentLabels[att[1]] : undefined;
      return Readable.from([label ? labelledMime(label) : Buffer.from('Subject: hello\r\n\r\nbody')]);
    },
  };
  return chain;
}

const mockLogAccess = jest.fn();

jest.mock('../services/labelPolicy.js', () => ({
  loadBlockedLabelIds: async () => {
    if (policyUnreadable) throw new Error('storage down');
    return new Set([BLOCKED]);
  },
}));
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
  isPathDenied: () => Promise.resolve(false),
  filterDeniedPaths: (_t: string, _u: string, _s: string, items: unknown[]) => Promise.resolve(items),
}));
jest.mock('../services/mailboxOwner.js', () => ({ resolveDenySubject: async (_g: unknown, userId: string) => userId }));
jest.mock('../services/calendarAccess.js', () => ({ checkCalendarAccess: async () => null }));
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
import '../functions/onedrive/listOneDriveFolders.js';
import '../functions/calendar/listEvents.js';
import '../functions/mail/getAttachment.js';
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

function restRequest(params: Record<string, string>, query: Record<string, string> = {}): HttpRequest {
  return { method: 'GET', url: 'https://example.com/api', query: new URLSearchParams(query), params, headers: new Map<string, string>() } as unknown as HttpRequest;
}

function deniedRows(): Array<Record<string, unknown>> {
  return mockLogAccess.mock.calls.map((c) => c[0] as Record<string, unknown>).filter((r) => r.result === 'denied');
}

const ids = (items: Array<{ id: string }>) => items.map((i) => i.id);

beforeEach(() => {
  driveLabels = {};
  driveLabelFailures = new Set();
  driveBytes = {};
  driveDownloadFailures = new Set();
  outlookLabels = {};
  attachmentLabels = {};
  policyUnreadable = false;
  graphCalls.length = 0;
  mockLogAccess.mockReset();
});

describe('drive folder listings', () => {
  beforeEach(() => {
    driveLabels = { d1: [BLOCKED], d2: [ALLOWED] };
  });

  it('MCP list_onedrive drops a blocked file, its name, size and date, and keeps folders and other files', async () => {
    const r = await callTool('list_onedrive', {});
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1', 'd2', 'd3']);
    expect(r.text).not.toContain('Merger Plan');
    expect(r.text).not.toContain('2026-12-02');
    const rows = deniedRows();
    expect(rows).toHaveLength(1);
    expect(rows[0]).toMatchObject({ operation: 'list_onedrive', source: 'mcp', resource: '/me/drive/items/d1', reason: `sensitivity label ${BLOCKED} blocked` });
    expect(JSON.stringify(rows[0])).not.toContain('Merger Plan');
  });

  it('checks only label-capable files: folders and plain text cost no Graph call', async () => {
    await callTool('list_onedrive', {});
    const posts = graphCalls.filter((c) => c.startsWith('POST'));
    expect(posts.sort()).toEqual(['POST /me/drive/items/d1/extractSensitivityLabels', 'POST /me/drive/items/d2/extractSensitivityLabels']);
    // A file whose reported label is blocked is dropped before a byte is pulled; the others are read as a read would.
    const streams = graphCalls.filter((c) => c.startsWith('STREAM'));
    expect(streams).toEqual(['STREAM /me/drive/items/d2/content']);
  });

  it('drops a file Graph reports no label for when its own bytes carry a blocked label (stale or replicating label)', async () => {
    driveLabels = {};
    driveBytes = { d2: labelledDocx(BLOCKED) };
    const r = await callTool('list_onedrive', {});
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1', 'd1', 'd3']);
    expect(r.text).not.toContain('Budget');
    expect(r.text).not.toContain('2026-12-03');
    const rows = deniedRows();
    expect(rows).toHaveLength(1);
    expect(rows[0]).toMatchObject({ operation: 'list_onedrive', resource: '/me/drive/items/d2', reason: `sensitivity label ${BLOCKED} blocked` });

    // The read of the same file is refused too, so the listing and the read agree.
    mockLogAccess.mockReset();
    const read = await callTool('read_onedrive_file', { itemId: 'd2' });
    expect(read.isError).toBe(true);
    expect(read.text).toContain(LABEL_REFUSAL_PREFIX);
  });

  it('drops an encrypted file Graph reports no label for, and a file whose download fails (fail closed)', async () => {
    driveLabels = {};
    driveBytes = { d1: encryptedOfficeFile() };
    driveDownloadFailures = new Set(['d2']);
    const r = await callTool('list_onedrive', {});
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1', 'd3']);
    const reasons = Object.fromEntries(deniedRows().map((row) => [row.resource, row.reason]));
    expect(reasons['/me/drive/items/d1']).toMatch(/^sensitivity label unreadable: /);
    expect(reasons['/me/drive/items/d2']).toMatch(/^sensitivity label unreadable: .*could not be downloaded/);
  });

  it('drops a label-capable file over the read size limit without downloading it', async () => {
    driveLabels = {};
    const prev = process.env.MAX_READ_FILE_BYTES;
    process.env.MAX_READ_FILE_BYTES = '200';
    try {
      const r = await callTool('list_onedrive', {});
      const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
      // d2's listed size, 222 bytes, is over the cap, so it is refused before any download.
      expect(ids(parsed.items)).not.toContain('d2');
      expect(graphCalls).not.toContain('STREAM /me/drive/items/d2/content');
      const d2 = deniedRows().find((row) => row.resource === '/me/drive/items/d2');
      expect(d2?.reason).toMatch(/over the read size limit/);
    } finally {
      if (prev === undefined) delete process.env.MAX_READ_FILE_BYTES;
      else process.env.MAX_READ_FILE_BYTES = prev;
    }
  });

  it('MCP list_folders with includeFiles drops a blocked SharePoint file', async () => {
    const r = await callTool('list_folders', { siteId: 's1', includeFiles: true });
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1', 'd2', 'd3']);
    expect(r.text).not.toContain('Merger Plan');
    expect(deniedRows()[0]).toMatchObject({ operation: 'list_folders', resource: '/sites/s1/drive/items/d1' });
  });

  it('a label-capable file whose label Graph cannot read is dropped (fail closed)', async () => {
    driveLabelFailures = new Set(['d2']);
    const r = await callTool('list_onedrive', {});
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1', 'd3']);
    const d2 = deniedRows().find((row) => row.resource === '/me/drive/items/d2');
    expect(d2?.reason).toMatch(/^sensitivity label unreadable: /);
  });

  it('an unreadable policy drops every file from a listing and keeps the folders', async () => {
    policyUnreadable = true;
    const r = await callTool('list_onedrive', {});
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['f1']);
    expect(deniedRows()).toHaveLength(3);
    expect(deniedRows()[0].reason).toMatch(/^sensitivity label unreadable: /);
  });

  it('REST GET /api/onedrive/folders drops a blocked file', async () => {
    const res = await route('listOneDriveItems')(restRequest({}), ctx);
    expect(res.status).toBe(200);
    const body = res.jsonBody as { items: Array<{ id: string }>; files: number };
    expect(ids(body.items)).toEqual(['f1', 'd2', 'd3']);
    expect(body.files).toBe(2);
    expect(JSON.stringify(body)).not.toContain('Merger Plan');
    expect(deniedRows()[0]).toMatchObject({ operation: 'onedrive.list', source: 'http', resource: '/me/drive/items/d1' });
  });
});

describe('event listings', () => {
  beforeEach(() => {
    outlookLabels = { e1: msipLabelsHeader(BLOCKED) };
  });

  it('MCP list_events drops a blocked event and its subject, over a date range', async () => {
    const r = await callTool('list_events', { startDateTime: '2026-12-09', endDateTime: '2026-12-10' });
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['e2']);
    expect(r.text).not.toContain('Falcon');
    expect(deniedRows()[0]).toMatchObject({ operation: 'list_events', source: 'mcp', resource: '/me/events/e1', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('MCP list_events drops a blocked event with no range', async () => {
    const r = await callTool('list_events', {});
    const parsed = JSON.parse(r.text) as { items: Array<{ id: string }> };
    expect(ids(parsed.items)).toEqual(['e2']);
  });

  it('REST GET /api/calendar/events drops a blocked event', async () => {
    const res = await route('listEvents')(restRequest({}, { startDateTime: '2026-12-09', endDateTime: '2026-12-10' }), ctx);
    expect(res.status).toBe(200);
    const body = res.jsonBody as { events: Array<{ id: string }>; count: number };
    expect(ids(body.events)).toEqual(['e2']);
    expect(body.count).toBe(1);
    expect(JSON.stringify(body)).not.toContain('Falcon');
    expect(deniedRows()[0]).toMatchObject({ operation: 'calendar.list', source: 'http', resource: '/me/events/e1' });
  });
});

describe('attachment lists', () => {
  it('MCP get_attachments refuses the list of a message whose label is blocked', async () => {
    outlookLabels = { m1: msipLabelsHeader(BLOCKED) };
    const r = await callTool('get_attachments', { messageId: 'm1' });
    expect(r.isError).toBe(true);
    expect(r.text).toContain(LABEL_REFUSAL_PREFIX);
    expect(r.text).not.toContain('Term Sheet');
    expect(deniedRows()[0]).toMatchObject({ operation: 'get_attachments', resource: '/me/messages/m1' });
    expect(graphCalls.some((c) => c.endsWith('/attachments/a1'))).toBe(false);
  });

  it('MCP get_attachments drops a file attachment and an attached email whose own labels are blocked', async () => {
    attachmentLabels = { a1: BLOCKED, a3: BLOCKED };
    const r = await callTool('get_attachments', { messageId: 'm1' });
    expect(r.isError).toBe(false);
    const parsed = JSON.parse(r.text) as { attachments: Array<{ id: string }> };
    expect(ids(parsed.attachments)).toEqual(['a2']);
    expect(r.text).not.toContain('Term Sheet');
    expect(r.text).not.toContain('Falcon');
    expect(deniedRows().map((row) => row.resource).sort()).toEqual(['/me/messages/m1/attachments/a1', '/me/messages/m1/attachments/a3']);
  });

  it('MCP get_attachments keeps attachments whose labels are allowed, and never reads a plain file', async () => {
    attachmentLabels = { a1: ALLOWED };
    const r = await callTool('get_attachments', { messageId: 'm1' });
    const parsed = JSON.parse(r.text) as { attachments: Array<{ id: string }> };
    expect(ids(parsed.attachments)).toEqual(['a1', 'a2', 'a3']);
    expect(graphCalls.some((c) => c.endsWith('/attachments/a2'))).toBe(false);
    expect(deniedRows()).toHaveLength(0);
  });

  it('REST GET /api/mail/messages/{id}/attachments returns 403 for a blocked message and drops a blocked attachment otherwise', async () => {
    outlookLabels = { m1: msipLabelsHeader(BLOCKED) };
    const refused = await route('getAttachment')(restRequest({ messageId: 'm1' }), ctx);
    expect(refused.status).toBe(403);
    expect(JSON.stringify(refused.jsonBody)).not.toContain('Term Sheet');

    outlookLabels = {};
    attachmentLabels = { a1: BLOCKED };
    const res = await route('getAttachment')(restRequest({ messageId: 'm1' }), ctx);
    expect(res.status).toBe(200);
    const body = res.jsonBody as { attachments: Array<{ id: string }>; count: number };
    expect(ids(body.attachments)).toEqual(['a2', 'a3']);
    expect(body.count).toBe(2);
  });
});
