/**
 * The live read behind search_by_meaning (docs/search-by-meaning.md).
 *
 * Every hit, whether a backend or keyword search found it, is read again here
 * with the caller's own delegated token, in the same call, before anything is
 * returned. The read applies what the matching read tool applies: the folder
 * deny-list, the site allow-list and the agent key's sites, and the blocked
 * sensitivity labels, fail-closed. Text comes only from this read, cut into
 * chunks exactly as the index sync cuts it (indexChunks.ts,
 * indexMailText.ts), so a chunk number means the same words at both ends.
 *
 * A read that fails says why, with one code per row of the refusal table:
 *
 *   code                        return  index   caller is told
 *   not_in_own_mailbox          no      forget  nothing
 *   file_unavailable_to_caller  no      keep    nothing
 *   policy_blocked              no      forget  nothing
 *   key_or_personal_rule        no      keep    nothing
 *   read_throttled              no      keep    the answer may be incomplete
 *   read_timed_out              no      keep    the answer may be incomplete
 *   label_unreadable            no      keep    the answer may be incomplete
 *
 * Two more codes sit in the last row: `read_failed` (Graph failed for a
 * passing reason other than throttling) and `policy_unavailable` (the
 * deny-list or label store could not be read). Neither says anything about
 * the item, so both keep it and say the answer may be incomplete.
 *
 * `policy_blocked` is administrator policy only: the deployment default or
 * the administrator's global deny-list or blocked labels. A refusal by the
 * caller's own entries or by the agent key's narrowing is
 * `key_or_personal_rule`, because it says something about this caller and
 * nothing about the item, and another caller may still be shown it.
 */

import type { Client } from '@microsoft/microsoft-graph-client';
import { GraphError } from '@microsoft/microsoft-graph-client';
import { denyListTier } from './denyList.js';
import { loadAdministratorBlockedLabelIds } from './labelPolicy.js';
import { LABEL_PROPERTIES_EXPAND, LabelGate, SensitivityLabelBlockedError } from './sensitivityLabels.js';
import { resolveMailFolderName } from './containerResolver.js';
import { FileTooLargeError } from './driveFileRead.js';
import { extractText, textExtractionLimits, textFormatOf, TextExtractionError } from './textExtraction.js';
import { cutChunks, type TextChunk } from './indexChunks.js';
import { cleanMailBody } from './indexMailText.js';
import { INDEX_ITEM_MAX_INPUT_CHARS } from './indexBatch.js';
import { assertOpaqueId, ValidationError } from './opaqueId.js';
import { withImmutableIds } from './immutableIds.js';

export type { TextChunk };

type GraphLike = Pick<Client, 'api'>;

/** A single live read that takes longer is given up on, as `read_timed_out`. */
export const LIVE_READ_TIMEOUT_MS = 8_000;
let readTimeoutMs = LIVE_READ_TIMEOUT_MS;

/** Test hook: shorten the live read's deadline. No argument restores it. */
export function setLiveReadTimeoutForTests(ms: number = LIVE_READ_TIMEOUT_MS): void {
  readTimeoutMs = ms;
}

export const LIVE_READ_CODES = [
  'not_in_own_mailbox',
  'file_unavailable_to_caller',
  'policy_blocked',
  'key_or_personal_rule',
  'read_throttled',
  'read_timed_out',
  'label_unreadable',
  'read_failed',
  'policy_unavailable',
] as const;
export type LiveReadCode = (typeof LIVE_READ_CODES)[number];

export interface LiveReadRule {
  /** Whether the index is told to forget the item now. */
  forget: boolean;
  /** Whether the answer says it may be incomplete. Never with a number. */
  incomplete: boolean;
}

/** The refusal table. No row returns the hit, and no row lets the caller learn the hit existed. */
export const LIVE_READ_RULES: ReadonlyMap<LiveReadCode, LiveReadRule> = new Map<LiveReadCode, LiveReadRule>([
  ['not_in_own_mailbox', { forget: true, incomplete: false }],
  ['file_unavailable_to_caller', { forget: false, incomplete: false }],
  ['policy_blocked', { forget: true, incomplete: false }],
  ['key_or_personal_rule', { forget: false, incomplete: false }],
  ['read_throttled', { forget: false, incomplete: true }],
  ['read_timed_out', { forget: false, incomplete: true }],
  ['label_unreadable', { forget: false, incomplete: true }],
  ['read_failed', { forget: false, incomplete: true }],
  ['policy_unavailable', { forget: false, incomplete: true }],
]);

export function liveReadRule(code: LiveReadCode): LiveReadRule {
  const rule = LIVE_READ_RULES.get(code);
  if (!rule) throw new Error('unknown live read code');
  return rule;
}

export interface MailItem {
  type: 'message';
  messageId: string;
  subject: string;
  from: string | null;
  receivedDateTime: string;
  webLink: string | null;
  conversationId: string | null;
  /** The text as the index sync cuts it, or null when it is too large or there is none. */
  chunks: TextChunk[] | null;
}

export interface FileItem {
  type: 'file';
  siteId: string;
  driveId: string;
  itemId: string;
  name: string;
  lastModifiedDateTime: string;
  author: string | null;
  webUrl: string | null;
  chunks: TextChunk[] | null;
}

export type LiveItem = MailItem | FileItem;
export type LiveRead = { ok: true; item: LiveItem } | { ok: false; code: LiveReadCode };

export type ReadTarget =
  | { type: 'message'; messageId: string }
  | { type: 'file'; siteId: string; driveId: string; itemId: string };

export interface LiveReadContext {
  graph: GraphLike;
  tenantId: string;
  session: { tenantId?: string; userId: string; email: string; deviceLabel?: string };
  /** The caller may read mail: the service is on for the tenant, the person and the key. */
  mailAllowed: boolean;
  /**
   * Sites the caller may read files from on this path, or null for every site
   * (an empty tenant allow-list and a key with no site picks). Already narrowed
   * by the key's sites.
   */
  readableSites: ReadonlySet<string> | null;
  /** The sharepoint service is on for the tenant, the person and the key. */
  sitesAllowed: boolean;
}

const fail = (code: LiveReadCode): LiveRead => ({ ok: false, code });

function statusOf(err: unknown): number | undefined {
  if (err instanceof GraphError) return err.statusCode;
  const s = (err as { statusCode?: unknown } | null)?.statusCode;
  return typeof s === 'number' ? s : undefined;
}

function codeOf(err: unknown): string | undefined {
  const c = (err as { code?: unknown } | null)?.code;
  return typeof c === 'string' ? c : undefined;
}

function isThrottle(status: number | undefined): boolean {
  return status === 429 || status === 503 || status === 504;
}

class LiveReadTimeout extends Error {}

/** Live reads one search runs at once. */
export const LIVE_READ_CONCURRENCY = 4;

/**
 * Room for LIVE_READ_CONCURRENCY reads. A read holds its place until its work
 * has actually finished, not until the caller stopped waiting for it, so the
 * bound counts what is really in flight. Waiting for a place ends when the
 * signal aborts.
 */
class InFlight {
  private readonly waiting: Array<{ grant: () => void }> = [];
  constructor(private free: number) {}

  acquire(signal: AbortSignal): Promise<() => void> {
    signal.throwIfAborted();
    const release = (): void => {
      const next = this.waiting.shift();
      if (next) next.grant();
      else this.free++;
    };
    if (this.free > 0) {
      this.free--;
      return Promise.resolve(release);
    }
    return new Promise((resolve, reject) => {
      const entry = {
        grant: (): void => {
          signal.removeEventListener('abort', onAbort);
          resolve(release);
        },
      };
      const onAbort = (): void => {
        const i = this.waiting.indexOf(entry);
        if (i >= 0) this.waiting.splice(i, 1);
        reject(signal.reason);
      };
      signal.addEventListener('abort', onAbort, { once: true });
      this.waiting.push(entry);
    });
  }
}

/**
 * `work` with a deadline, run in one of `room`'s places. The deadline counts
 * from the call, waiting for a place included. At the deadline the signal
 * handed to `work` is aborted, which cancels its Graph requests and destroys a
 * file stream mid-download. Anything inside `work` that can't be cancelled
 * keeps its place until it ends, so a read given up on never runs beside more
 * reads than the bound allows.
 */
async function withDeadline<T>(work: (signal: AbortSignal) => Promise<T>, ms: number, room: InFlight): Promise<T> {
  const controller = new AbortController();
  let timer: NodeJS.Timeout | undefined;
  const deadline = new Promise<never>((_, reject) => {
    timer = setTimeout(() => {
      const timeout = new LiveReadTimeout();
      controller.abort(timeout);
      reject(timeout);
    }, ms);
  });
  const running = (async (): Promise<T> => {
    const release = await room.acquire(controller.signal);
    try {
      return await work(controller.signal);
    } finally {
      release();
    }
  })();
  // Whatever the abandoned work throws after the deadline is nobody's concern.
  running.catch(() => undefined);
  try {
    return await Promise.race([running, deadline]);
  } finally {
    clearTimeout(timer);
  }
}

/** A Graph request that the live read's deadline cancels. */
function cancellable<R extends { option(key: string, value: unknown): R }>(request: R, signal: AbortSignal): R {
  signal.throwIfAborted();
  return request.option('signal', signal);
}

/**
 * The most bytes the live read downloads for one file: the plain-text limit
 * the index sync cuts by, or the extractor's input limit. Counted on the bytes
 * as they stream, so a missing or stale `size` can't raise it to the read
 * tools' MAX_READ_FILE_BYTES.
 */
function searchReadLimit(plain: boolean): number {
  return plain ? INDEX_ITEM_MAX_INPUT_CHARS : textExtractionLimits().maxInputBytes;
}

function validId(id: string): boolean {
  try {
    assertOpaqueId(id, 'id');
    return true;
  } catch (err) {
    if (err instanceof ValidationError) return false;
    throw err;
  }
}

/**
 * One live read for one search. Holds the label gate and the administrator's
 * blocked labels for the whole search, so each is loaded once.
 */
export class LiveReader {
  private readonly gate: LabelGate;
  private adminLabels: Promise<ReadonlySet<string> | null> | undefined;
  private readonly room = new InFlight(LIVE_READ_CONCURRENCY);

  constructor(private readonly ctx: LiveReadContext) {
    this.gate = new LabelGate({
      tenantId: ctx.tenantId,
      session: ctx.session,
      subject: ctx.session.userId,
      operation: 'search_by_meaning',
      source: 'mcp',
    });
  }

  async read(target: ReadTarget, timeoutMs: number = readTimeoutMs): Promise<LiveRead> {
    try {
      return await withDeadline((signal) => (target.type === 'message' ? this.readMessage(target.messageId, signal) : this.readFile(target, signal)), timeoutMs, this.room);
    } catch (err) {
      if (err instanceof LiveReadTimeout) return fail('read_timed_out');
      console.warn('[searchByMeaning] Live read failed:', err instanceof Error ? err.name : 'error');
      return fail('read_failed');
    }
  }

  /** Which code a blocked label gets: administrator policy, or only the caller's own list or key. */
  private async labelBlockCode(labelId: string): Promise<LiveReadCode> {
    this.adminLabels ??= loadAdministratorBlockedLabelIds(this.ctx.tenantId).catch(() => null);
    const admin = await this.adminLabels;
    // Unsure whose rule it is: keep the item. A wrong keep costs nothing; a wrong forget drops a good item.
    return admin?.has(labelId.toLowerCase()) ? 'policy_blocked' : 'key_or_personal_rule';
  }

  private async denyCode(type: 'mail' | 'sharepoint', path: string): Promise<LiveReadCode | null> {
    const tier = await denyListTier(this.ctx.tenantId, this.ctx.session.userId, type, path);
    if (tier === 'administrator') return 'policy_blocked';
    if (tier === 'personal') return 'key_or_personal_rule';
    if (tier === 'unavailable') return 'policy_unavailable';
    return null;
  }

  private graphFailure(err: unknown, notFound: LiveReadCode): LiveRead {
    const status = statusOf(err);
    if (isThrottle(status)) return fail('read_throttled');
    if (status === 404 || status === 410 || codeOf(err) === 'ErrorItemNotFound' || codeOf(err) === 'ErrorInvalidIdMalformed') return fail(notFound);
    // Forbidden to this caller: for a file, the caller's access and nothing about the file.
    if (status === 403 && notFound === 'file_unavailable_to_caller') return fail(notFound);
    return fail('read_failed');
  }

  private async readMessage(messageId: string, signal: AbortSignal): Promise<LiveRead> {
    if (!this.ctx.mailAllowed) return fail('key_or_personal_rule');
    if (!validId(messageId)) return fail('not_in_own_mailbox');
    const path = `/me/messages/${messageId}`;
    const labelsOn = await this.gate.active();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    let msg: any;
    try {
      // The index holds immutable ids. Either form finds the message in whatever folder it is in now, and the
      // id reported back is the immutable one, so a hit found by the index and by keyword is one item.
      const req = cancellable(withImmutableIds(this.ctx.graph).api(path), signal).select('id,parentFolderId,subject,from,receivedDateTime,webLink,conversationId,body');
      msg = await (labelsOn ? req.expand(LABEL_PROPERTIES_EXPAND) : req).get();
    } catch (err) {
      return this.graphFailure(err, 'not_in_own_mailbox');
    }
    if (!msg?.id || !msg.receivedDateTime) return fail('not_in_own_mailbox');

    let folderName = '';
    signal.throwIfAborted();
    if (msg.parentFolderId) {
      try {
        folderName = await resolveMailFolderName(this.ctx.graph as Client, msg.parentFolderId, '/me', signal);
      } catch (err) {
        if (signal.aborted) throw err;
        return this.graphFailure(err, 'not_in_own_mailbox');
      }
    }
    signal.throwIfAborted();
    const denied = await this.denyCode('mail', folderName);
    if (denied) return fail(denied);

    const label = await this.gate.outlookItemVerdict(path, msg);
    if (label.kind === 'blocked') return fail(await this.labelBlockCode(label.labelId));
    if (label.kind === 'unreadable') return fail('label_unreadable');

    const raw = msg.body?.content ?? '';
    const chunks = typeof raw === 'string' && raw.length <= INDEX_ITEM_MAX_INPUT_CHARS ? cutChunks(cleanMailBody(msg.body)) : null;
    return {
      ok: true,
      item: {
        type: 'message',
        messageId: msg.id,
        subject: msg.subject ?? '',
        from: msg.from?.emailAddress?.address ?? null,
        receivedDateTime: msg.receivedDateTime,
        webLink: msg.webLink ?? null,
        conversationId: msg.conversationId ?? null,
        chunks,
      },
    };
  }

  private async readFile(target: { siteId: string; driveId: string; itemId: string }, signal: AbortSignal): Promise<LiveRead> {
    if (!this.ctx.sitesAllowed) return fail('key_or_personal_rule');
    if (this.ctx.readableSites && !this.ctx.readableSites.has(target.siteId)) return fail('key_or_personal_rule');
    if (!validId(target.siteId) || !validId(target.driveId) || !validId(target.itemId)) return fail('file_unavailable_to_caller');
    const path = `/sites/${target.siteId}/drives/${target.driveId}/items/${target.itemId}`;
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    let meta: any;
    try {
      meta = await cancellable(this.ctx.graph.api(path), signal).select('id,name,size,file,parentReference,webUrl,lastModifiedDateTime,lastModifiedBy').get();
    } catch (err) {
      return this.graphFailure(err, 'file_unavailable_to_caller');
    }
    if (!meta?.file || meta.parentReference?.driveId !== target.driveId || !meta.lastModifiedDateTime) return fail('file_unavailable_to_caller');

    const denied = await this.denyCode('sharepoint', `${meta.parentReference?.path ?? ''}/${meta.name ?? ''}`);
    if (denied) return fail(denied);

    const size = typeof meta.size === 'number' ? meta.size : undefined;
    const mimeType: string = meta.file.mimeType ?? '';
    const format = textFormatOf(meta.name, mimeType);
    const plain = !format && /^(text\/|application\/(json|xml|javascript))/.test(mimeType);
    const limit = searchReadLimit(plain);
    const fits = size === undefined || size <= limit;
    const item: FileItem = {
      type: 'file',
      siteId: target.siteId,
      driveId: target.driveId,
      itemId: target.itemId,
      name: meta.name ?? '',
      lastModifiedDateTime: meta.lastModifiedDateTime,
      author: meta.lastModifiedBy?.user?.displayName ?? null,
      webUrl: meta.webUrl ?? null,
      chunks: null,
    };

    // Nothing to cut: the label alone decides, judged as a search hit is, the label inside the file included.
    const withoutText = async (): Promise<LiveRead> => {
      signal.throwIfAborted();
      const label = await this.gate.driveItemVerdict(this.ctx.graph, path, meta.name, size, signal);
      if (label.kind === 'blocked') return fail(await this.labelBlockCode(label.labelId));
      if (label.kind === 'unreadable') return fail('label_unreadable');
      return { ok: true, item };
    };
    if (!(format || plain) || !fits) return withoutText();

    let bytes: Buffer;
    try {
      bytes = await this.gate.readDriveFile(this.ctx.graph, path, { name: meta.name, size }, { limit, signal });
    } catch (err) {
      if (signal.aborted) throw err;
      if (err instanceof SensitivityLabelBlockedError) return fail(err.labelId ? await this.labelBlockCode(err.labelId) : 'label_unreadable');
      // Larger than `size` said: the download stopped at the limit, and the file is judged as one too large to cut.
      if (err instanceof FileTooLargeError) return withoutText();
      return this.graphFailure(err, 'file_unavailable_to_caller');
    }
    signal.throwIfAborted();
    let text: string | null = null;
    if (format) {
      try {
        const extracted = await extractText(bytes, format, meta.name);
        if (!extracted.truncated) text = extracted.text;
      } catch (err) {
        // The item passed every control; only its text is missing.
        if (!(err instanceof TextExtractionError)) throw err;
      }
    } else if (bytes.length <= INDEX_ITEM_MAX_INPUT_CHARS) {
      text = bytes.toString('utf8');
    }
    return { ok: true, item: { ...item, chunks: text === null ? null : cutChunks(text) } };
  }
}
