/**
 * Batch read and batch check for an outside retrieval index.
 *
 * Two internal functions for the server's own index sync. Neither is a tool or
 * an HTTP route, and nothing outside this process can call them: they live
 * under `services/`, register nothing with the Functions host, and are
 * reachable only from code in this server that imports them
 * (indexBatch.test.ts holds that).
 *
 *   - batchRead takes up to 20 item ids in one mail folder or one site drive
 *     and returns each as clean text in numbered chunks (indexChunks.ts), with
 *     a content version and the item's date. Mail drops quoted replies,
 *     signatures and footers first (indexMailText.ts).
 *   - batchCheck takes the same and says, for each, whether the item is still
 *     allowed. It returns no content: an id and an outcome, nothing else.
 *
 * Both apply the same controls the live read tools apply, and apply them
 * before any content is read: the service switches, the per-user mail switch,
 * the site allow-list, the folder deny-list and the blocked sensitivity labels.
 * Every item comes back with one of three outcomes:
 *
 *   - `changed` (read) or `allowed` (check): the item is in the source named
 *     and every control lets it through.
 *   - `removed`: the item is gone, is not in the source named, or a control
 *     refuses it. The index deletes it. A refusal and a deletion look the same,
 *     so a deny entry or a label is not revealed as one.
 *   - `try_again`: no verdict now. Graph throttled or failed, the policy store
 *     could not be read, or the item's label could not be read. The index
 *     keeps the item and asks again; its own deadline deletes anything that
 *     stays unconfirmed. A label that can't be read is never `allowed`, and a
 *     store that can't be read is never `removed`, because that would delete
 *     a whole index during a storage outage.
 *
 * The site allow-list is read more strictly here than on the live path. A
 * read tool treats an empty allow-list as "every site", which suits a person
 * browsing. For an index that would turn removing the last site from the list
 * into indexing every site, so here a site must be on the list by name.
 *
 * Output is bounded, so a batch of untrusted items can't hold more than a
 * fixed amount of text however large the items are. Each item's source is
 * looked at only up to INDEX_ITEM_MAX_SOURCE_CHARS before it is cleaned, and
 * only INDEX_ITEM_MAX_CHARS of its normalised text is cut (indexChunks.ts); an
 * item over either is `changed` with its opening indexed and `truncated` set.
 * A batch read returns at most INDEX_BATCH_MAX_CHARS of chunk text, counted in
 * the order given; an item past that is `try_again` (`batch_full`). So a batch
 * retains at most INDEX_BATCH_MAX_ITEMS × INDEX_ITEM_MAX_CHARS of chunk text
 * while it runs, plus the raw bodies or files of the INDEX_BATCH_CONCURRENCY
 * items in flight, and returns at most INDEX_BATCH_MAX_CHARS.
 *
 * Off by default. Both functions refuse with IndexSyncDisabledError unless
 * INDEX_SYNC_ENABLED is `true`, and with it off nothing in this server calls
 * them, so behaviour and the tool list are unchanged.
 */

import type { Client } from '@microsoft/microsoft-graph-client';
import { GraphError } from '@microsoft/microsoft-graph-client';
import { getEnabledServices, getAllowedSites } from './serviceSettings.js';
import { getUserServiceOverrides } from './userServiceOverrides.js';
import { getMailConfig } from './userMailConfig.js';
import { canonicalizePath, denyListVerdict } from './denyList.js';
import { LABEL_PROPERTIES_EXPAND, LabelGate, SensitivityLabelBlockedError, type LabelVerdict } from './sensitivityLabels.js';
import { FileTooLargeError } from './driveFileRead.js';
import { extractText, textExtractionLimits, textFormatOf, TextExtractionError, type TextExtractionFailure } from './textExtraction.js';
import { assertOpaqueId, ValidationError } from './opaqueId.js';
import { contentVersionOf, cutIndexChunks, headOf, INDEX_ITEM_MAX_CHARS, INDEX_ITEM_MAX_SOURCE_CHARS, type TextChunk } from './indexChunks.js';
import { cleanMailBody } from './indexMailText.js';

type GraphLike = Pick<Client, 'api'>;

/** Most items in one batch read or batch check. */
export const INDEX_BATCH_MAX_ITEMS = 20;

/** Graph requests in flight at once for one batch, all against one mailbox or one site. */
export const INDEX_BATCH_CONCURRENCY = 2;

/**
 * Most characters of chunk text one batch read returns. Items are counted in
 * the order given; one that would take the batch past this comes back
 * `try_again` (`batch_full`) with nothing retained, for a later batch. It is
 * ten items at the per-item cap (INDEX_ITEM_MAX_CHARS), so the first item
 * always fits and a sync that asks for deferred items first always moves on.
 */
export const INDEX_BATCH_MAX_CHARS = 10 * INDEX_ITEM_MAX_CHARS;

/** True when INDEX_SYNC_ENABLED is `true`. Read on every call, so turning it off takes effect at once. */
export function indexSyncEnabled(): boolean {
  return (process.env.INDEX_SYNC_ENABLED ?? '').trim().toLowerCase() === 'true';
}

/** The index sync is off on this server (INDEX_SYNC_ENABLED). */
export class IndexSyncDisabledError extends Error {
  constructor() {
    super('Index sync is off on this server (INDEX_SYNC_ENABLED)');
    this.name = 'IndexSyncDisabledError';
  }
}

/** One mail folder of the grant owner's own mailbox, or one drive of a site. */
export type IndexSource =
  | { kind: 'mail_folder'; folderId: string }
  | { kind: 'drive'; siteId: string; driveId: string };

export interface IndexBatchContext {
  /** A Graph client holding the grant owner's delegated token. Mail is read from its `/me`. */
  graph: GraphLike;
  tenantId: string;
  /** The person whose grant this is: whose per-user lists apply, and who the audit rows name. */
  owner: { userId: string; email: string };
}

/** Why an item has no verdict yet. A code, never content. */
export type TryAgainReason = 'throttled' | 'graph_error' | 'policy_unavailable' | 'label_unreadable' | 'extraction_failed' | 'batch_full';

export type ReadOutcome =
  | {
      itemId: string;
      outcome: 'changed';
      /** Changes whenever the chunks do. Same version, same chunks. */
      contentVersion: string;
      /** When the message arrived, or when the file last changed. ISO 8601, UTC. */
      itemDate: string;
      /** For matching tag names: a message's subject, a file's name and path. */
      names: { subject?: string; title?: string; path?: string };
      /** Numbered 0, 1, 2 and so on. Empty for an allowed item with no text to index. */
      chunks: TextChunk[];
      /** True when the item's text passed the per-item budget and only its opening was cut (INDEX_ITEM_MAX_CHARS). */
      truncated: boolean;
    }
  | { itemId: string; outcome: 'removed' }
  | { itemId: string; outcome: 'try_again'; reason: TryAgainReason };

export type CheckOutcome =
  | { itemId: string; outcome: 'allowed' | 'removed' }
  | { itemId: string; outcome: 'try_again'; reason: TryAgainReason };

type Mode = 'read' | 'check';
type Removed = { outcome: 'removed' };
type TryAgain = { outcome: 'try_again'; reason: TryAgainReason };
type Verdict = Removed | TryAgain | null;

const REMOVED: Removed = { outcome: 'removed' };
const tryAgain = (reason: TryAgainReason): TryAgain => ({ outcome: 'try_again', reason });

/** What a failed Graph call means for an item: gone or out of reach is removed, anything else is asked again. */
function graphFailure(err: unknown, throttle: () => void): Removed | TryAgain {
  const status = err instanceof GraphError ? err.statusCode : (err as { statusCode?: unknown })?.statusCode;
  // Not found, gone, or forbidden to the grant's owner: the owner can't open it, so it isn't indexed.
  if (status === 404 || status === 410 || status === 403) return REMOVED;
  if (status === 429 || status === 503 || status === 504) {
    throttle();
    return tryAgain('throttled');
  }
  return tryAgain('graph_error');
}

function labelOutcome(verdict: LabelVerdict): Verdict {
  if (verdict.kind === 'allowed') return null;
  return verdict.kind === 'blocked' ? REMOVED : tryAgain('label_unreadable');
}

/** The tenant and per-user service switches for `service`, and the per-user mail switch for mail. */
async function serviceVerdict(ctx: IndexBatchContext, service: 'mail' | 'sharepoint'): Promise<Verdict> {
  try {
    const [enabled, disabledForUser] = await Promise.all([
      getEnabledServices(ctx.tenantId),
      getUserServiceOverrides(ctx.tenantId, ctx.owner.userId),
    ]);
    if (!enabled.includes(service) || disabledForUser.includes(service)) return REMOVED;
    if (service === 'mail' && (await getMailConfig(ctx.tenantId, ctx.owner.userId)).disable_mail_indexing === true) return REMOVED;
    return null;
  } catch {
    return tryAgain('policy_unavailable');
  }
}

/** A Graph id from the caller, or null when it can't name anything. */
function validId(id: string): boolean {
  try {
    assertOpaqueId(id, 'itemId');
    return true;
  } catch (err) {
    if (err instanceof ValidationError) return false;
    throw err;
  }
}

/** Run `fn` over `items` with at most INDEX_BATCH_CONCURRENCY at once, keeping order. */
async function mapLimit<T, R>(items: readonly T[], fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(INDEX_BATCH_CONCURRENCY, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into local arrays
      out[i] = await fn(items[i]);
    }
  });
  await Promise.all(workers);
  return out;
}

/** The work for one batch: the source-level verdict, then each item's. */
interface SourceRun<R> {
  /** Null when the source passes; otherwise every item gets this outcome. */
  verdict: Verdict;
  item?: (itemId: string, throttle: () => void) => Promise<R>;
}

const TEXT_MIME_PREFIXES = ['text/', 'application/json', 'application/xml', 'application/javascript'];
/** Extraction failures that may pass on their own. Any other leaves the file with no text to index. */
const PASSING_FAILURES: ReadonlySet<TextExtractionFailure> = new Set(['timeout', 'memory', 'busy', 'unavailable', 'internal']);

function changed(itemId: string, chunks: TextChunk[], itemDate: string, names: { subject?: string; title?: string; path?: string }, truncated = false): ReadOutcome {
  return { itemId, outcome: 'changed', contentVersion: contentVersionOf(chunks), itemDate, names, chunks, truncated };
}

/** `text` cut under the per-item budget: its source capped first, then its normalised text (cutIndexChunks). */
function changedText(itemId: string, text: string, sourceTruncated: boolean, itemDate: string, names: { subject?: string; title?: string; path?: string }): ReadOutcome {
  const { chunks, truncated } = cutIndexChunks(text, sourceTruncated);
  return changed(itemId, chunks, itemDate, names, truncated);
}

// ── Mail ──

interface MailMeta {
  id?: string;
  parentFolderId?: string;
  singleValueExtendedProperties?: Array<{ id?: string; value?: string }>;
}

interface MailBody extends MailMeta {
  subject?: string | null;
  receivedDateTime?: string;
  body?: { contentType?: string | null; content?: string | null } | null;
}

async function mailRun(ctx: IndexBatchContext, folderId: string, mode: Mode, gate: LabelGate): Promise<SourceRun<ReadOutcome | CheckOutcome>> {
  const service = await serviceVerdict(ctx, 'mail');
  if (service) return { verdict: service };

  // The folder: that it is there, its canonical id to compare each message's against, and its name for the deny-list.
  let folder: { id?: string; displayName?: string };
  try {
    folder = (await ctx.graph.api(`/me/mailFolders/${folderId}`).select('id,displayName').get()) as typeof folder;
  } catch (err) {
    return { verdict: graphFailure(err, () => undefined) };
  }
  if (!folder.id) return { verdict: REMOVED };
  const deny = await denyListVerdict(ctx.tenantId, ctx.owner.userId, 'mail', folder.displayName ?? '');
  if (deny === 'denied') return { verdict: REMOVED };
  if (deny === 'unavailable') return { verdict: tryAgain('policy_unavailable') };
  const folderCanonicalId = folder.id;
  const labelsOn = await gate.active();

  return {
    verdict: null,
    item: async (itemId, throttle) => {
      const path = `/me/messages/${itemId}`;
      // Metadata and label first; the body is read only for an item that passes.
      let meta: MailMeta;
      try {
        const req = ctx.graph.api(path).select('id,parentFolderId');
        meta = (await (labelsOn ? req.expand(LABEL_PROPERTIES_EXPAND) : req).get()) as MailMeta;
      } catch (err) {
        return { itemId, ...graphFailure(err, throttle) };
      }
      if (meta.parentFolderId !== folderCanonicalId) return { itemId, ...REMOVED };
      const label = labelOutcome(await gate.outlookItemVerdict(path, meta));
      if (label) return { itemId, ...label };
      if (mode === 'check') return { itemId, outcome: 'allowed' };

      let message: MailBody;
      try {
        message = (await ctx.graph.api(path).select('id,parentFolderId,subject,receivedDateTime,body').get()) as MailBody;
      } catch (err) {
        return { itemId, ...graphFailure(err, throttle) };
      }
      // Moved between the two reads: the new folder hasn't been checked, so nothing from it is returned.
      if (message.parentFolderId !== folderCanonicalId) return { itemId, ...REMOVED };
      if (!message.receivedDateTime) return { itemId, ...tryAgain('graph_error') };
      // Only the head of an oversized body is cleaned, so cleaning is bounded too.
      const content = message.body?.content ?? '';
      const head = headOf(content, INDEX_ITEM_MAX_SOURCE_CHARS);
      const text = cleanMailBody(message.body ? { contentType: message.body.contentType, content: head } : message.body);
      return changedText(itemId, text, head.length < content.length, message.receivedDateTime, { subject: message.subject ?? '' });
    },
  };
}

// ── Site drives ──

interface DriveMeta {
  id?: string;
  name?: string;
  size?: number;
  file?: { mimeType?: string };
  folder?: unknown;
  parentReference?: { driveId?: string; path?: string };
  lastModifiedDateTime?: string;
}

async function driveRun(ctx: IndexBatchContext, siteId: string, driveId: string, mode: Mode, gate: LabelGate): Promise<SourceRun<ReadOutcome | CheckOutcome>> {
  const service = await serviceVerdict(ctx, 'sharepoint');
  if (service) return { verdict: service };
  try {
    const allowed = await getAllowedSites(ctx.tenantId);
    if (!allowed.some((s) => s.id === siteId)) return { verdict: REMOVED };
  } catch {
    return { verdict: tryAgain('policy_unavailable') };
  }
  // The drive must belong to the site; items are then read through the site's path, as read_file reads them.
  try {
    const drive = (await ctx.graph.api(`/sites/${siteId}/drives/${driveId}`).select('id').get()) as { id?: string };
    if (!drive.id) return { verdict: REMOVED };
  } catch (err) {
    return { verdict: graphFailure(err, () => undefined) };
  }

  return {
    verdict: null,
    item: async (itemId, throttle) => {
      const path = `/sites/${siteId}/drives/${driveId}/items/${itemId}`;
      let meta: DriveMeta;
      try {
        meta = (await ctx.graph.api(path).select('id,name,size,file,folder,parentReference,lastModifiedDateTime').get()) as DriveMeta;
      } catch (err) {
        return { itemId, ...graphFailure(err, throttle) };
      }
      // Only files are items; a folder, or anything from another drive, is not in this source.
      if (!meta.file || meta.parentReference?.driveId !== driveId) return { itemId, ...REMOVED };
      const parent = meta.parentReference?.path ?? '';
      const filePath = parent ? `${parent}/${meta.name ?? ''}` : `/${meta.name ?? ''}`;
      const deny = await denyListVerdict(ctx.tenantId, ctx.owner.userId, 'sharepoint', filePath);
      if (deny === 'denied') return { itemId, ...REMOVED };
      if (deny === 'unavailable') return { itemId, ...tryAgain('policy_unavailable') };

      const size = typeof meta.size === 'number' ? meta.size : undefined;
      const mimeType = meta.file.mimeType ?? '';
      const format = textFormatOf(meta.name, mimeType);
      const plain = !format && TEXT_MIME_PREFIXES.some((p) => mimeType.startsWith(p));
      const fits = size === undefined || size <= textExtractionLimits().maxInputBytes;
      const readable = (format !== null || plain) && fits;

      // A check, or a file with no text to take: the label alone decides.
      if (mode === 'check' || !readable) {
        const label = labelOutcome(await gate.driveItemVerdict(ctx.graph, path, meta.name, size));
        if (label) return { itemId, ...label };
        if (mode === 'check') return { itemId, outcome: 'allowed' };
      }
      const itemDate = meta.lastModifiedDateTime;
      if (!itemDate) return { itemId, ...tryAgain('graph_error') };
      const names = { title: meta.name ?? '', path: `${canonicalizePath(parent)}/${meta.name ?? ''}`.replace(/^\/\//, '/') };
      if (!readable) return changed(itemId, [], itemDate, names);

      // The label gate's read: Graph's label before the download, the file's own label after it.
      let bytes: Buffer;
      try {
        bytes = await gate.readDriveFile(ctx.graph, path, { name: meta.name, size });
      } catch (err) {
        if (err instanceof SensitivityLabelBlockedError) return { itemId, ...(err.labelId ? REMOVED : tryAgain('label_unreadable')) };
        if (err instanceof FileTooLargeError) return changed(itemId, [], itemDate, names);
        return { itemId, ...graphFailure(err, throttle) };
      }
      let text: string;
      let extractTruncated = false;
      if (format) {
        try {
          const extracted = await extractText(bytes, format, meta.name);
          text = extracted.text;
          extractTruncated = extracted.truncated;
        } catch (err) {
          if (err instanceof TextExtractionError && !PASSING_FAILURES.has(err.code)) return changed(itemId, [], itemDate, names);
          return { itemId, ...tryAgain('extraction_failed') };
        }
      } else {
        // Decode no more bytes than the source cap can use: a UTF-8 character is at least one byte.
        text = bytes.subarray(0, INDEX_ITEM_MAX_SOURCE_CHARS).toString('utf8');
      }
      const head = headOf(text, INDEX_ITEM_MAX_SOURCE_CHARS);
      const sourceTruncated = extractTruncated || head.length < text.length || (!format && bytes.length > INDEX_ITEM_MAX_SOURCE_CHARS);
      return changedText(itemId, head, sourceTruncated, itemDate, names);
    },
  };
}

// ── The two batch calls ──

async function runBatch<R extends { itemId: string }>(ctx: IndexBatchContext, source: IndexSource, itemIds: readonly string[], mode: Mode): Promise<R[]> {
  if (!indexSyncEnabled()) throw new IndexSyncDisabledError();
  if (itemIds.length > INDEX_BATCH_MAX_ITEMS) throw new ValidationError(`At most ${INDEX_BATCH_MAX_ITEMS} items in one batch`);
  if (itemIds.length === 0) return [];
  if (source.kind === 'mail_folder') assertOpaqueId(source.folderId, 'folderId');
  else {
    assertOpaqueId(source.siteId, 'siteId');
    assertOpaqueId(source.driveId, 'driveId');
  }

  const gate = new LabelGate({
    tenantId: ctx.tenantId,
    session: { tenantId: ctx.tenantId, userId: ctx.owner.userId, email: ctx.owner.email },
    subject: ctx.owner.userId,
    operation: mode === 'read' ? 'index.batch_read' : 'index.batch_check',
    source: 'sync',
  });
  const run = source.kind === 'mail_folder'
    ? await mailRun(ctx, source.folderId, mode, gate)
    : await driveRun(ctx, source.siteId, source.driveId, mode, gate);

  let throttled = false;
  const throttle = (): void => {
    throttled = true;
  };
  const out = await mapLimit(itemIds, async (itemId): Promise<R> => {
    if (run.verdict) return { itemId, ...run.verdict } as unknown as R;
    if (!validId(itemId)) return { itemId, ...REMOVED } as unknown as R;
    // Back off: once Graph has throttled this batch, the items not yet started wait for the next one.
    if (throttled) return { itemId, ...tryAgain('throttled') } as unknown as R;
    try {
      return (await run.item!(itemId, throttle)) as unknown as R;
    } catch (err) {
      // One item's failure is that item's, never the batch's.
      console.warn('[indexBatch] Item check failed:', err instanceof Error ? err.name : 'error');
      return { itemId, ...tryAgain('graph_error') } as unknown as R;
    }
  });
  return mode === 'read' ? (withinBatchBudget(out as unknown as ReadOutcome[]) as unknown as R[]) : out;
}

/**
 * The batch's output budget, applied in the order the ids were given so the
 * same batch always splits the same way: an item whose chunks would take the
 * running total past INDEX_BATCH_MAX_CHARS is `try_again` (`batch_full`) and
 * its chunks are dropped. Later items that still fit are kept.
 */
function withinBatchBudget(outcomes: ReadOutcome[]): ReadOutcome[] {
  let total = 0;
  return outcomes.map((o) => {
    if (o.outcome !== 'changed') return o;
    const size = o.chunks.reduce((n, c) => n + c.text.length, 0);
    if (total + size > INDEX_BATCH_MAX_CHARS) return { itemId: o.itemId, ...tryAgain('batch_full') };
    total += size;
    return o;
  });
}

/**
 * Read up to INDEX_BATCH_MAX_ITEMS items of one source as clean, numbered
 * chunks, one outcome per id in the order given. Throws IndexSyncDisabledError
 * when the sync is off, and ValidationError for a malformed source or too many
 * ids. Never throws for one item: an item that fails is `try_again`.
 */
export function batchRead(ctx: IndexBatchContext, source: IndexSource, itemIds: readonly string[]): Promise<ReadOutcome[]> {
  return runBatch<ReadOutcome>(ctx, source, itemIds, 'read');
}

/**
 * Say, for up to INDEX_BATCH_MAX_ITEMS items of one source, whether each is
 * still allowed: `allowed`, `removed` or `try_again`. Reads no body and
 * returns no content. Throws as batchRead does.
 */
export function batchCheck(ctx: IndexBatchContext, source: IndexSource, itemIds: readonly string[]): Promise<CheckOutcome[]> {
  return runBatch<CheckOutcome>(ctx, source, itemIds, 'check');
}
