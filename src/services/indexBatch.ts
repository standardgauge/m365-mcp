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
 * A file's label is judged by what Graph reports and by the label inside the
 * file. An empty answer from Graph is not taken alone: it can lag a new label
 * by hours. A read hands back a `labelCheck` token for a file whose own bytes
 * it judged, naming that version of the file under the blocked-label policy in
 * force. A check given the token back trusts an empty answer from Graph only
 * while the token still matches, that is while neither the file nor the policy
 * has changed; otherwise it reads the file's label from its bytes again.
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
import { withImmutableIds } from './immutableIds.js';
import { contentVersionOf, cutChunks, type TextChunk } from './indexChunks.js';
import { cleanMailBody } from './indexMailText.js';
import { isExcludedFolder, isInWindow, type MailBounds } from './mailBounds.js';

type GraphLike = Pick<Client, 'api'>;

/** Most items in one batch read or batch check. */
export const INDEX_BATCH_MAX_ITEMS = 20;

/** Graph requests in flight at once for one batch, all against one mailbox or one site. */
export const INDEX_BATCH_CONCURRENCY = 2;

/**
 * Most characters of source text one item is read from: a message body as
 * Graph returns it, or a text file's bytes. A larger item is `changed` with
 * no chunks and `tooLarge`, and nothing past this is cleaned or cut.
 */
export const INDEX_ITEM_MAX_INPUT_CHARS = 1_000_000;

/** Most characters of chunk text one item returns. A larger item is `changed` with no chunks and `tooLarge`. */
export const INDEX_ITEM_MAX_CHARS = 200_000;

/**
 * Most characters of chunk text one batch returns. An item that would take the
 * batch past it is `try_again` (`batch_full`), and so is every item not yet
 * started, so a batch never holds more than this. One item always fits, since
 * INDEX_ITEM_MAX_CHARS is smaller.
 */
export const INDEX_BATCH_MAX_CHARS = 2_000_000;

/** True when INDEX_SYNC_ENABLED is `true`. Read on every call, so turning it off takes effect at once. */
export function indexSyncEnabled(env: NodeJS.ProcessEnv = process.env): boolean {
  return (env.INDEX_SYNC_ENABLED ?? '').trim().toLowerCase() === 'true';
}

export const TAG_COLUMNS_ENV = 'INDEX_SYNC_TAG_COLUMNS';

/** Most library columns an administrator can name for tags. */
export const INDEX_TAG_COLUMNS_MAX = 20;

/** Most column values one file sends: the contract's ceiling. */
export const INDEX_COLUMN_VALUES_MAX = 20;

/** Longest column value sent. A longer one can't equal a tag's name, so it is left out. */
export const INDEX_COLUMN_VALUE_MAX_CHARS = 1024;

/** A library column's internal name, as Graph names it in `fields`. Nothing that could leave a `$select`. */
const COLUMN_NAME_RE = /^[A-Za-z_][A-Za-z0-9_]{0,254}$/;

/** INDEX_SYNC_TAG_COLUMNS names a column that can't be one, or too many. */
export class TagColumnsError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'TagColumnsError';
  }
}

/**
 * The library columns an administrator named, in INDEX_SYNC_TAG_COLUMNS, as
 * holding a client, deal or subject: internal names, separated by commas.
 * Empty when unset. Throws TagColumnsError for a name that isn't an internal
 * column name, or more than INDEX_TAG_COLUMNS_MAX. Read on every batch.
 */
export function indexTagColumns(env: NodeJS.ProcessEnv = process.env): string[] {
  // eslint-disable-next-line security/detect-object-injection -- TAG_COLUMNS_ENV is a constant
  const names = [...new Set((env[TAG_COLUMNS_ENV] ?? '').split(',').map((n) => n.trim()).filter((n) => n !== ''))];
  for (const name of names) {
    if (!COLUMN_NAME_RE.test(name)) throw new TagColumnsError(`${TAG_COLUMNS_ENV} names a column that is not an internal column name`);
  }
  if (names.length > INDEX_TAG_COLUMNS_MAX) throw new TagColumnsError(`${TAG_COLUMNS_ENV} names more than ${INDEX_TAG_COLUMNS_MAX} columns`);
  return names;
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
  /**
   * The grant's own limits on the owner's mail: an excluded folder is refused
   * whole and mail outside the window is `removed` before its body is read.
   * Set by the grant (indexGrants/grantUse.ts), never by what the index sent.
   */
  bounds?: MailBounds;
  /**
   * Reads the blocked-label policy for this batch, once, before any Graph
   * call, and may refuse the batch by throwing. The batch's label gate then
   * judges every item by what it returned. The site identity's cycle sets it
   * (siteIndex/siteUse.ts); without it the gate reads the policy itself.
   */
  labelPolicy?: () => Promise<ReadonlySet<string>>;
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
      /** Set when the item is over a size limit, so its chunks are empty. */
      tooLarge?: true;
      /**
       * Files only: set when this read judged the file's own label (or no label
       * was blocked). Opaque. Hand it back to batchCheck for this item, and drop
       * it when a later read returns none.
       */
      labelCheck?: string;
      /**
       * Files only, and only when INDEX_SYNC_TAG_COLUMNS names columns: the
       * text the file's library holds in them, as read, in the order named.
       * Absent when it holds none.
       */
      columns?: string[];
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

type Names = { subject?: string; title?: string; path?: string };

function changed(itemId: string, chunks: TextChunk[], itemDate: string, names: Names): ReadOutcome {
  return { itemId, outcome: 'changed', contentVersion: contentVersionOf(chunks), itemDate, names, chunks };
}

/** An allowed item over a size limit: confirmed, with nothing to index. */
function tooLarge(itemId: string, itemDate: string, names: Names): ReadOutcome {
  return { itemId, outcome: 'changed', contentVersion: contentVersionOf([]), itemDate, names, chunks: [], tooLarge: true };
}

function chunkChars(chunks: readonly TextChunk[]): number {
  return chunks.reduce((n, c) => n + c.text.length, 0);
}

/** `text` cut into chunks, or the too-large outcome when the text or its chunks are over the item limits. */
function chunked(itemId: string, text: string, itemDate: string, names: Names): ReadOutcome {
  if (text.length > INDEX_ITEM_MAX_INPUT_CHARS) return tooLarge(itemId, itemDate, names);
  const chunks = cutChunks(text);
  if (chunkChars(chunks) > INDEX_ITEM_MAX_CHARS) return tooLarge(itemId, itemDate, names);
  return changed(itemId, chunks, itemDate, names);
}

// ── Mail ──

interface MailMeta {
  id?: string;
  parentFolderId?: string;
  receivedDateTime?: string;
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
  const bounds = ctx.bounds;
  if (bounds && isExcludedFolder(bounds, folderId, folder.id)) return { verdict: REMOVED };
  const deny = await denyListVerdict(ctx.tenantId, ctx.owner.userId, 'mail', folder.displayName ?? '');
  if (deny === 'denied') return { verdict: REMOVED };
  if (deny === 'unavailable') return { verdict: tryAgain('policy_unavailable') };
  const folderCanonicalId = folder.id;
  const labelsOn = await gate.active();

  return {
    verdict: null,
    item: async (itemId, throttle) => {
      const path = `/me/messages/${itemId}`;
      // The ids come from the change feed, which reports immutable ones; either form is found where the message is now.
      const mail = withImmutableIds(ctx.graph);
      // Metadata and label first; the body is read only for an item that passes.
      let meta: MailMeta;
      try {
        const req = mail.api(path).select(bounds ? 'id,parentFolderId,receivedDateTime' : 'id,parentFolderId');
        meta = (await (labelsOn ? req.expand(LABEL_PROPERTIES_EXPAND) : req).get()) as MailMeta;
      } catch (err) {
        return { itemId, ...graphFailure(err, throttle) };
      }
      if (meta.parentFolderId !== folderCanonicalId) return { itemId, ...REMOVED };
      // Outside the grant's window: removed before the label or the body is read.
      if (bounds && !isInWindow(bounds, meta.receivedDateTime)) return { itemId, ...REMOVED };
      const label = labelOutcome(await gate.outlookItemVerdict(path, meta));
      if (label) return { itemId, ...label };
      if (mode === 'check') return { itemId, outcome: 'allowed' };

      let message: MailBody;
      try {
        message = (await mail.api(path).select('id,parentFolderId,subject,receivedDateTime,body').get()) as MailBody;
      } catch (err) {
        return { itemId, ...graphFailure(err, throttle) };
      }
      // Moved between the two reads: the new folder hasn't been checked, so nothing from it is returned.
      if (message.parentFolderId !== folderCanonicalId) return { itemId, ...REMOVED };
      if (!message.receivedDateTime) return { itemId, ...tryAgain('graph_error') };
      if (bounds && !isInWindow(bounds, message.receivedDateTime)) return { itemId, ...REMOVED };
      const names = { subject: message.subject ?? '' };
      // The raw body is capped before cleaning, so an oversized message is never parsed.
      if ((message.body?.content?.length ?? 0) > INDEX_ITEM_MAX_INPUT_CHARS) return tooLarge(itemId, message.receivedDateTime, names);
      return chunked(itemId, cleanMailBody(message.body), message.receivedDateTime, names);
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

/** The text of one column's value: a string, a choice or several, or a managed metadata term's label. */
function columnTexts(value: unknown): string[] {
  if (typeof value === 'string') return [value];
  if (Array.isArray(value)) return value.flatMap((v) => (Array.isArray(v) ? [] : columnTexts(v)));
  if (value && typeof value === 'object' && typeof (value as { Label?: unknown }).Label === 'string') return [(value as { Label: string }).Label];
  return [];
}

/**
 * The text of the named columns for one file, read from its list item, or
 * try again when Graph throttled or failed. Graph refusing the list item
 * (a 4xx other than 429) means none: the file itself was already read and
 * judged, its columns don't decide whether it is indexed, and an answer that
 * won't change must not hold back the page it is on.
 */
async function readColumns(ctx: IndexBatchContext, path: string, names: readonly string[], throttle: () => void): Promise<string[] | TryAgain> {
  let item: { fields?: Record<string, unknown> };
  try {
    item = (await ctx.graph.api(`${path}/listItem`).select('id').expand(`fields($select=${names.join(',')})`).get()) as typeof item;
  } catch (err) {
    const status = err instanceof GraphError ? err.statusCode : (err as { statusCode?: unknown })?.statusCode;
    if (typeof status === 'number' && status >= 400 && status < 500 && status !== 429) return [];
    const failure = graphFailure(err, throttle);
    return failure.outcome === 'try_again' ? failure : tryAgain('graph_error');
  }
  const fields = new Map(Object.entries(item.fields ?? {}));
  const texts = names.flatMap((name) => columnTexts(fields.get(name)));
  return texts.filter((t) => t.trim() !== '' && t.length <= INDEX_COLUMN_VALUE_MAX_CHARS).slice(0, INDEX_COLUMN_VALUES_MAX);
}

/** `out` with the label-check token, when it is an allowed read and there is one. */
function withLabelCheck(out: ReadOutcome, labelCheck: string | undefined): ReadOutcome {
  return out.outcome === 'changed' && labelCheck ? { ...out, labelCheck } : out;
}

async function driveRun(
  ctx: IndexBatchContext,
  siteId: string,
  driveId: string,
  mode: Mode,
  gate: LabelGate,
  labelChecks?: ReadonlyMap<string, string>,
): Promise<SourceRun<ReadOutcome | CheckOutcome>> {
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

  // The columns named for tags, read only for a file sent with text.
  let columnNames: string[] = [];
  if (mode === 'read') {
    try {
      columnNames = indexTagColumns();
    } catch {
      return { verdict: tryAgain('policy_unavailable') };
    }
  }
  const withColumns = async (out: ReadOutcome, path: string, throttle: () => void): Promise<ReadOutcome> => {
    if (out.outcome !== 'changed' || out.chunks.length === 0 || columnNames.length === 0) return out;
    const columns = await readColumns(ctx, path, columnNames, throttle);
    if (!Array.isArray(columns)) return { itemId: out.itemId, ...columns };
    return columns.length > 0 ? { ...out, columns } : out;
  };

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
      // A text file is decoded whole, so it is held to the item's input limit; an extracted format to the extractor's.
      const fits = size === undefined || size <= (plain ? INDEX_ITEM_MAX_INPUT_CHARS : textExtractionLimits().maxInputBytes);
      const extractable = format !== null || plain;
      const readable = extractable && fits;

      const itemDate = meta.lastModifiedDateTime;
      const active = await gate.active();
      // A token for this version of the file under the policy now in force, once its own bytes have been judged.
      const token = async (): Promise<string | undefined> => (itemDate ? (await gate.labelCheckToken(path, itemDate)) ?? undefined : undefined);

      // A check, or a file with no text to take: the label alone decides.
      let checkedWithoutRead = false;
      if (mode === 'check' || !readable) {
        // Graph's empty answer stands only for the version and policy a read already judged.
        const held = mode === 'check' && active ? labelChecks?.get(itemId) : undefined;
        const trust = held !== undefined && held === (await token());
        const verdict = await gate.driveItemVerdict(ctx.graph, path, meta.name, size, undefined, trust);
        const label = labelOutcome(verdict);
        if (label) return { itemId, ...label };
        if (mode === 'check') return { itemId, outcome: 'allowed' };
        checkedWithoutRead = !active || (verdict.kind === 'allowed' && verdict.contentChecked === true);
      }
      if (!itemDate) return { itemId, ...tryAgain('graph_error') };
      const names = { title: meta.name ?? '', path: `${canonicalizePath(parent)}/${meta.name ?? ''}`.replace(/^\/\//, '/') };
      if (!readable) {
        const out = extractable ? tooLarge(itemId, itemDate, names) : changed(itemId, [], itemDate, names);
        return checkedWithoutRead ? withLabelCheck(out, await token()) : out;
      }

      // The label gate's read: Graph's label before the download, the file's own label after it.
      let bytes: Buffer;
      try {
        bytes = await gate.readDriveFile(ctx.graph, path, { name: meta.name, size });
      } catch (err) {
        if (err instanceof SensitivityLabelBlockedError) return { itemId, ...(err.labelId ? REMOVED : tryAgain('label_unreadable')) };
        // Not read in full, so its bytes were not judged and it gets no token.
        if (err instanceof FileTooLargeError) return tooLarge(itemId, itemDate, names);
        return { itemId, ...graphFailure(err, throttle) };
      }
      // readDriveFile judged the bytes' own label before releasing them.
      const labelCheck = await token();
      const done = (out: ReadOutcome): ReadOutcome => withLabelCheck(out, labelCheck);
      let text: string;
      if (format) {
        try {
          const extracted = await extractText(bytes, format, meta.name);
          // Cut short by the extractor's own limit: what is left isn't the file's text.
          if (extracted.truncated) return done(tooLarge(itemId, itemDate, names));
          text = extracted.text;
        } catch (err) {
          if (err instanceof TextExtractionError && err.code === 'too-large') return done(tooLarge(itemId, itemDate, names));
          if (err instanceof TextExtractionError && !PASSING_FAILURES.has(err.code)) return done(changed(itemId, [], itemDate, names));
          return { itemId, ...tryAgain('extraction_failed') };
        }
      } else {
        // The size Graph reported may be missing or wrong; the bytes are what is held.
        if (bytes.length > INDEX_ITEM_MAX_INPUT_CHARS) return done(tooLarge(itemId, itemDate, names));
        text = bytes.toString('utf8');
      }
      return withColumns(done(chunked(itemId, text, itemDate, names)), path, throttle);
    },
  };
}

// ── The two batch calls ──

async function runBatch<R extends { itemId: string }>(
  ctx: IndexBatchContext,
  source: IndexSource,
  itemIds: readonly string[],
  mode: Mode,
  labelChecks?: ReadonlyMap<string, string>,
): Promise<R[]> {
  if (!indexSyncEnabled()) throw new IndexSyncDisabledError();
  if (itemIds.length > INDEX_BATCH_MAX_ITEMS) throw new ValidationError(`At most ${INDEX_BATCH_MAX_ITEMS} items in one batch`);
  if (itemIds.length === 0) return [];
  if (source.kind === 'mail_folder') assertOpaqueId(source.folderId, 'folderId');
  else {
    assertOpaqueId(source.siteId, 'siteId');
    assertOpaqueId(source.driveId, 'driveId');
  }

  const blocked = ctx.labelPolicy ? await ctx.labelPolicy() : undefined;
  const gate = new LabelGate({
    tenantId: ctx.tenantId,
    session: { tenantId: ctx.tenantId, userId: ctx.owner.userId, email: ctx.owner.email },
    subject: ctx.owner.userId,
    operation: mode === 'read' ? 'index.batch_read' : 'index.batch_check',
    source: 'sync',
    blocked,
  });
  const run = source.kind === 'mail_folder'
    ? await mailRun(ctx, source.folderId, mode, gate)
    : await driveRun(ctx, source.siteId, source.driveId, mode, gate, labelChecks);

  let throttled = false;
  const throttle = (): void => {
    throttled = true;
  };
  // Chunk text this batch holds, and whether an item has already been turned away for it.
  let held = 0;
  let full = false;
  const budget = (outcome: ReadOutcome | CheckOutcome): ReadOutcome | CheckOutcome => {
    if (outcome.outcome !== 'changed') return outcome;
    const chars = chunkChars(outcome.chunks);
    if (held + chars > INDEX_BATCH_MAX_CHARS) {
      full = true;
      return { itemId: outcome.itemId, ...tryAgain('batch_full') };
    }
    held += chars;
    return outcome;
  };
  return mapLimit(itemIds, async (itemId): Promise<R> => {
    if (run.verdict) return { itemId, ...run.verdict } as unknown as R;
    if (!validId(itemId)) return { itemId, ...REMOVED } as unknown as R;
    // Back off: once Graph has throttled this batch, the items not yet started wait for the next one.
    if (throttled) return { itemId, ...tryAgain('throttled') } as unknown as R;
    // Once the batch is full, the items not yet started wait for the next one without a read.
    if (full) return { itemId, ...tryAgain('batch_full') } as unknown as R;
    try {
      return budget(await run.item!(itemId, throttle)) as unknown as R;
    } catch (err) {
      // One item's failure is that item's, never the batch's.
      console.warn('[indexBatch] Item check failed:', err instanceof Error ? err.name : 'error');
      return { itemId, ...tryAgain('graph_error') } as unknown as R;
    }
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
 * still allowed: `allowed`, `removed` or `try_again`. Returns no content.
 * Throws as batchRead does.
 *
 * `labelChecks` maps a file's id to the `labelCheck` token its last read
 * returned. While a label is blocked, a file Graph reports no label for is
 * judged by the label inside it (a bounded read of its bytes, never returned)
 * unless its token still matches, so an index that keeps its tokens pays that
 * read only for a file or a policy that has changed.
 */
export function batchCheck(
  ctx: IndexBatchContext,
  source: IndexSource,
  itemIds: readonly string[],
  labelChecks?: ReadonlyMap<string, string>,
): Promise<CheckOutcome[]> {
  return runBatch<CheckOutcome>(ctx, source, itemIds, 'check', labelChecks);
}
