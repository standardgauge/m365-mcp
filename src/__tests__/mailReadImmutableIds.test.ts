/**
 * The mail read tools take the immutable message ids an outside index holds.
 *
 * The change feed asks Graph for immutable ids (docs/index-change-feed.md), so
 * those are the ids an index hands back. Graph promises an immutable id is
 * accepted only on a request carrying `Prefer: IdType="ImmutableId"`, and a
 * message's default id changes when it moves folder. The scripted Graph here
 * behaves that way: it finds a message by the default id it has now, or by its
 * immutable id when the request asks for immutable ids, and reports the form
 * asked for.
 *
 * For each surface that reads one message by id (read_message and
 * get_attachments, as MCP tools and as REST routes):
 *   - an immutable id finds the message, including after it moved folder, and
 *     every request keyed on the message asks for immutable ids;
 *   - a default id still works;
 *   - the folder deny-list and the label check judge the folder the message is
 *     in now, not the one it was in when the index saw it.
 *
 * The search_by_meaning live read and the index batch read are covered in
 * their own suites (searchByMeaning.test.ts, indexBatch.test.ts), under
 * "immutable message ids".
 */

import { jest } from '@jest/globals';
import type { HttpRequest, InvocationContext } from '@azure/functions';
import { GraphError } from '@microsoft/microsoft-graph-client';

// ── A scripted mailbox ──────────────────────────────────────────────────────

interface Message {
  folderId: string;
  subject: string;
  /** Exchange's immutable id. The map key is the default id, which changes when the message moves. */
  immutableId: string;
  label?: string;
}

const FOLDER_NAMES = new Map([['inbox-id', 'Inbox'], ['archive-id', 'Archive'], ['hr-id', 'HR']]);
let messages: Map<string, Message>;
/** Every request sent for a message or anything under it, and whether it asked for immutable ids. */
let messageRequests: Array<{ path: string; immutable: boolean }>;

const ATTACHMENT = { id: 'att-1', name: 'notes.txt', contentType: 'text/plain', content: 'Agenda for Thursday.' };

function findMessage(id: string, immutable: boolean): { id: string; msg: Message } | undefined {
  const byDefault = messages.get(id);
  if (byDefault) return { id: immutable ? byDefault.immutableId : id, msg: byDefault };
  if (!immutable) return undefined;
  const msg = [...messages.values()].find((m) => m.immutableId === id);
  return msg ? { id, msg } : undefined;
}

function respond(path: string, expand: boolean, immutable: boolean): unknown {
  const m = /^\/me\/messages\/([^/]+)(\/.*)?$/.exec(path);
  if (!m) throw new Error(`unscripted GET ${path}`);
  messageRequests.push({ path, immutable });
  const found = findMessage(m[1], immutable);
  if (!found) throw new GraphError(404, 'ErrorItemNotFound');
  const { id, msg } = found;
  const rest = m[2] ?? '';
  if (rest === '') {
    const out: Record<string, unknown> = { id, subject: msg.subject, parentFolderId: msg.folderId, body: { contentType: 'text', content: `Body of ${msg.subject}` } };
    if (expand) out.singleValueExtendedProperties = msg.label ? [{ id: MSIP_LABELS_PROPERTY_ID, value: msipLabelsHeader(msg.label) }] : [];
    return out;
  }
  if (rest === '/attachments') {
    return { value: [{ '@odata.type': '#microsoft.graph.fileAttachment', id: ATTACHMENT.id, name: ATTACHMENT.name, contentType: ATTACHMENT.contentType, size: ATTACHMENT.content.length }] };
  }
  if (rest === `/attachments/${ATTACHMENT.id}`) {
    return {
      '@odata.type': '#microsoft.graph.fileAttachment', id: ATTACHMENT.id, name: ATTACHMENT.name, contentType: ATTACHMENT.contentType,
      size: ATTACHMENT.content.length, contentBytes: Buffer.from(ATTACHMENT.content).toString('base64'),
    };
  }
  throw new Error(`unscripted GET ${path}`);
}

function graphApi(path: string) {
  const state = { expand: false, immutable: false };
  const chain: Record<string, unknown> = {};
  for (const name of ['select', 'top', 'filter', 'orderby', 'option']) chain[name] = () => chain;
  chain.expand = () => {
    state.expand = true;
    return chain;
  };
  chain.header = (name: string, value: string) => {
    if (name === 'Prefer' && value.includes('IdType="ImmutableId"')) state.immutable = true;
    return chain;
  };
  chain.get = async () => respond(path, state.expand, state.immutable);
  chain.getStream = async () => {
    respond(path.replace(/\/\$value$/, ''), false, state.immutable);
    return Readable.from([Buffer.from(ATTACHMENT.content)]);
  };
  return chain;
}

// ── Mocks ───────────────────────────────────────────────────────────────────

const mockAuthenticateRequest = jest.fn<() => Promise<unknown>>();
const mockBlockedLabels = jest.fn<() => Promise<Set<string>>>();

jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: () => mockBlockedLabels() }));
jest.mock('../services/mailboxOwner.js', () => ({
  resolveDenySubject: (_g: unknown, callerId: string) => Promise.resolve(callerId),
}));
jest.mock('../services/telemetry.js', () => ({}));
jest.mock('../services/authMiddleware.js', () => ({
  authenticateRequest: () => mockAuthenticateRequest(),
}));
jest.mock('../services/tokenCache.js', () => ({
  getValidAccessTokenForSession: () => Promise.resolve('access-token'),
  getTenantIdFromSession: () => 'test-tenant',
  getTenantId: () => Promise.resolve('test-tenant'),
}));
jest.mock('../services/graphClient.js', () => ({
  createGraphClient: () => ({ api: (path: string) => graphApi(path) }),
}));
// The deny-list's own rules have their suites; here HR is the one denied folder.
jest.mock('../services/denyList.js', () => ({
  filterDeniedPaths: (_t: unknown, _u: unknown, _s: unknown, items: unknown) => Promise.resolve(items),
  filterDeniedSearchHits: (_t: unknown, _u: unknown, _s: unknown, items: unknown) => Promise.resolve(items),
  isPathDenied: (_t: string, _u: string, type: string, path: string) => Promise.resolve(type === 'mail' && path === 'HR'),
}));
// Folder ids don't change when a message moves, and Graph resolves a folder's name the same way with either id preference.
jest.mock('../services/containerResolver.js', () => ({
  resolveMailFolderName: (_g: unknown, folderId: string) => Promise.resolve(FOLDER_NAMES.get(folderId) ?? null),
  resolveDefaultCalendarId: () => Promise.resolve('cal'),
  resolveCalendarName: () => Promise.resolve('Calendar'),
  resolveContactParentFolder: () => Promise.resolve(null),
  resolveDefaultContactFolder: () => Promise.resolve(null),
  resolveSectionNotebook: () => Promise.resolve(null),
  normalizeContactFolderId: (_g: unknown, _u: unknown, id: string) => Promise.resolve(id),
}));
jest.mock('../services/sharepointFilter.js', () => ({
  filterAndDisambiguateSites: (sites: unknown) => sites,
}));
jest.mock('../services/serviceSettings.js', () => ({
  getEnabledServices: () => Promise.resolve(['mail']),
  getReadOnlyServices: () => Promise.resolve([]),
  getAllowedSites: () => Promise.resolve([]),
}));
jest.mock('../services/userServiceOverrides.js', () => ({
  getUserServiceOverrides: () => Promise.resolve([]),
}));
jest.mock('../services/userEmailSettings.js', () => ({
  getUserEmailSettings: () => Promise.resolve({ emailOutputMode: 'draft' }),
  setUserEmailSettings: () => Promise.resolve(undefined),
}));
jest.mock('../services/userMailConfig.js', () => ({
  isMailIndexingDisabled: jest.fn<() => Promise<boolean>>().mockResolvedValue(false),
}));
jest.mock('../services/auditLog.js', () => ({
  logAccess: jest.fn(),
  auditActor: (s: { tenantId?: string; userId: string; email?: string }) => ({ tenantId: s.tenantId, userId: s.userId, userEmail: s.email }),
}));
// The REST routes' wrappers: policy enforcement has its own suites; here it only passes auth through.
jest.mock('../services/policyEnforcement.js', () => ({
  withPolicyEnforcement:
    (_service: string, h: (req: unknown, ctx: unknown, auth: unknown) => unknown) =>
    (req: unknown, ctx: unknown) =>
      h(req, ctx, { userId: 'test-user', session: { userId: 'test-user', tenantId: 'test-tenant' } }),
}));
jest.mock('../services/securityHeaders.js', () => ({ withSecurity: (h: unknown) => h }));
jest.mock('@azure/functions', () => ({ app: { http: jest.fn() } }));

// ── Import after mocks ──────────────────────────────────────────────────────

import { Readable } from 'node:stream';
import { app } from '@azure/functions';
import { LABEL_REFUSAL_PREFIX, MSIP_LABELS_PROPERTY_ID, SensitivityLabelBlockedError } from '../services/sensitivityLabels.js';
import { msipLabelsHeader } from './fixtures/labelledFiles.js';
import '../functions/mcp/mcpEndpoint.js';
import '../functions/mail/readMessage.js';
import '../functions/mail/getAttachment.js';

interface HttpRegistration {
  handler: (req: HttpRequest, context: InvocationContext) => Promise<{ status: number; jsonBody?: unknown }>;
}
const httpMock = app.http as unknown as jest.Mock<(name: string, opts: HttpRegistration) => void>;
// Taken once, at load: beforeEach clears the mock's calls.
const handlers = new Map(httpMock.mock.calls.map((call) => [call[0], call[1].handler]));
function handlerFor(name: string) {
  const handler = handlers.get(name);
  if (!handler) throw new Error(`${name} handler was not registered`);
  return handler;
}

const USER = 'test-user';
const AUTH = { userId: USER, session: { userId: USER, tenantId: 'test-tenant', accessToken: 'fake', sessionToken: 'sess' } };
const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const ctx = { error: jest.fn(), warn: jest.fn(), log: jest.fn() } as unknown as InvocationContext;

// ── The surfaces, one outcome shape ─────────────────────────────────────────

type Outcome =
  | { kind: 'ok'; id?: string; subject?: string; attachment?: string }
  | { kind: 'denied' }
  | { kind: 'label' }
  | { kind: 'not_found' };

async function viaMcp(tool: string, args: Record<string, unknown>): Promise<Outcome> {
  const payload = { jsonrpc: '2.0', id: 1, method: 'tools/call', params: { name: tool, arguments: args } };
  const req = {
    method: 'POST',
    headers: new Map<string, string>(),
    json: () => Promise.resolve(payload),
    text: () => Promise.resolve(JSON.stringify(payload)),
  } as unknown as HttpRequest;
  const res = await handlerFor('mcpEndpoint')(req, ctx);
  const result = (res.jsonBody as { result: { content: Array<{ text: string }>; isError?: boolean } }).result;
  const text = result.content[0].text;
  if (result.isError) {
    if (text.includes('deny list')) return { kind: 'denied' };
    if (text.includes(LABEL_REFUSAL_PREFIX)) return { kind: 'label' };
    if (text.includes('Microsoft Graph returned 404')) return { kind: 'not_found' };
    throw new Error(`unexpected tool error: ${text}`);
  }
  const body = JSON.parse(text);
  if (tool === 'read_message') return { kind: 'ok', id: body.id, subject: body.subject };
  if (body.attachments) return { kind: 'ok', attachment: body.attachments[0]?.name };
  return { kind: 'ok', attachment: body.content };
}

async function viaRest(route: string, messageId: string, query: Record<string, string> = {}): Promise<Outcome> {
  const req = {
    query: { get: (k: string) => query[k] ?? null },
    params: { messageId },
    headers: new Map<string, string>(),
  } as unknown as HttpRequest;
  let res: { status: number; jsonBody?: unknown };
  try {
    res = await handlerFor(route)(req, ctx);
  } catch (err) {
    // Policy enforcement, mocked out here, turns these into the route's error responses.
    if (err instanceof SensitivityLabelBlockedError) return { kind: 'label' };
    if (err instanceof GraphError && err.statusCode === 404) return { kind: 'not_found' };
    throw err;
  }
  if (res.status === 403) return { kind: 'denied' };
  const body = res.jsonBody as Record<string, any>;
  if (route === 'readMessage') return { kind: 'ok', id: body.id, subject: body.subject };
  if (body.attachments) return { kind: 'ok', attachment: body.attachments[0]?.name };
  return { kind: 'ok', attachment: Buffer.from(body.content, body.encoding === 'base64' ? 'base64' : 'utf8').toString() };
}

const SURFACES: Array<[string, (messageId: string) => Promise<Outcome>, (o: Outcome) => void]> = [
  ['read_message (MCP)', (id) => viaMcp('read_message', { messageId: id }), (o) => expect(o).toEqual({ kind: 'ok', id: 'imm-1', subject: 'Contract' })],
  ['get_attachments list (MCP)', (id) => viaMcp('get_attachments', { messageId: id }), (o) => expect(o).toEqual({ kind: 'ok', attachment: 'notes.txt' })],
  ['get_attachments download (MCP)', (id) => viaMcp('get_attachments', { messageId: id, attachmentId: ATTACHMENT.id, format: 'text' }), (o) => expect(o).toEqual({ kind: 'ok', attachment: ATTACHMENT.content })],
  ['GET /api/mail/messages/{id}', (id) => viaRest('readMessage', id), (o) => expect(o).toEqual({ kind: 'ok', id: 'imm-1', subject: 'Contract' })],
  ['GET /api/mail/messages/{id}/attachments', (id) => viaRest('getAttachment', id), (o) => expect(o).toEqual({ kind: 'ok', attachment: 'notes.txt' })],
  ['GET /api/mail/messages/{id}/attachments?attachmentId', (id) => viaRest('getAttachment', id, { attachmentId: ATTACHMENT.id }), (o) => expect(o).toEqual({ kind: 'ok', attachment: ATTACHMENT.content })],
];

/** Move the message: Exchange gives it a new default id; its immutable id stays. */
function moveTo(defaultId: string, folderId: string, newDefaultId: string): void {
  const msg = messages.get(defaultId)!;
  messages.delete(defaultId);
  messages.set(newDefaultId, { ...msg, folderId });
}

beforeEach(() => {
  jest.clearAllMocks();
  mockAuthenticateRequest.mockResolvedValue(AUTH);
  mockBlockedLabels.mockResolvedValue(new Set());
  messages = new Map([['default-1', { folderId: 'inbox-id', subject: 'Contract', immutableId: 'imm-1' }]]);
  messageRequests = [];
});

describe.each(SURFACES)('%s', (_name, read, expectRead) => {
  it('takes an immutable id, and asks Graph for immutable ids on every request for the message', async () => {
    expectRead(await read('imm-1'));
    expect(messageRequests.length).toBeGreaterThan(0);
    expect(messageRequests.filter((r) => !r.immutable)).toEqual([]);
  });

  it('takes the immutable id after the message moved folder', async () => {
    moveTo('default-1', 'archive-id', 'default-1-archived');
    expectRead(await read('imm-1'));
  });

  it('still takes the default id the message has now', async () => {
    const outcome = await read('default-1');
    expect(outcome.kind).toBe('ok');
  });

  it('a default id from before the move no longer finds it, as Graph behaves', async () => {
    moveTo('default-1', 'archive-id', 'default-1-archived');
    expect(await read('default-1')).toEqual({ kind: 'not_found' });
  });

  it('applies the deny-list to the folder the message moved into', async () => {
    moveTo('default-1', 'hr-id', 'default-1-in-hr');
    expect(await read('imm-1')).toEqual({ kind: 'denied' });
    // Nothing past the folder lookup: no label, attachment or content read.
    expect(messageRequests.every((r) => r.path === '/me/messages/imm-1')).toBe(true);
  });

  it('applies the label check to a message read by its immutable id after a move', async () => {
    mockBlockedLabels.mockResolvedValue(new Set([BLOCKED]));
    messages.get('default-1')!.label = BLOCKED;
    moveTo('default-1', 'archive-id', 'default-1-archived');
    expect(await read('imm-1')).toEqual({ kind: 'label' });
    expect(messageRequests.some((r) => r.path.includes('/attachments'))).toBe(false);
  });

  it('reads a message with an unblocked label by its immutable id', async () => {
    mockBlockedLabels.mockResolvedValue(new Set([BLOCKED]));
    messages.get('default-1')!.label = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';
    expectRead(await read('imm-1'));
  });
});
