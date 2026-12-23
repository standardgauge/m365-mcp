/**
 * Refuse files, messages and events that carry a blocked sensitivity label,
 * before their content goes back to the caller.
 *
 * An administrator names the Purview labels an agent may never read, as deny
 * entries of type `label` (labelPolicy.ts). A user or an agent key can add more,
 * and can't remove the administrator's. Every read path that returns content or a
 * content-derived preview asks a LabelGate first:
 *
 *   - OneDrive and SharePoint files: the label Graph reports through
 *     extractSensitivityLabels, plus the label written into the file itself
 *     (embeddedLabels.ts), checked before content, a download, a mail attachment
 *     built from the file, or a search hit is returned.
 *   - Mail and calendar items: the `msip_labels` property Outlook and Exchange
 *     stamp on a labelled item, read as a single-value extended property, before a
 *     body, a preview, an attachment or a reply draft is produced.
 *   - Mail attachments: the parent message's label, then the label inside the
 *     attachment's own bytes.
 *   - Listings (OneDrive and SharePoint folder listings, search hits, events, a
 *     message's attachments): an item whose label is blocked or can't be read is
 *     dropped, so its name, subject, size and dates don't come back either.
 *     A listed file Graph can't label is judged by its own content, read up to
 *     an inspection bound; an attachment list reads raw bytes within the same
 *     bound and never encodes them.
 *   - An empty answer from Graph is not proof of no label. Graph can report none
 *     for hours after a file is labelled, and for files labelled before label
 *     support was on. A search hit (which carries a summary of the file's text)
 *     and the index's checks read the file's own label as well, within the same
 *     bound. A folder listing, which returns names only, takes Graph's answer.
 *
 * It fails closed. A label-capable file whose label can't be read, an encrypted
 * message with no readable label, and every item while the blocked-label policy
 * itself can't be read are refused, never returned. Every refusal writes an audit
 * row naming the label id (or why no label could be read) and the resource, and
 * never the content.
 *
 * With no blocked labels configured the gate does nothing and makes no Graph
 * call, so a tenant that doesn't use it pays nothing.
 */

import type { Client } from '@microsoft/microsoft-graph-client';
import { GraphError } from '@microsoft/microsoft-graph-client';
import { ToolCallError } from './toolCallError.js';
import { logAccess, auditActor } from './auditLog.js';
import { loadBlockedLabelIds } from './labelPolicy.js';
import type { DenySubject } from './denyList.js';
import { PDF_HEADER_WINDOW, isLabelCapableFile, labelsFromMsipText, readEmbeddedFileLabels, startsLikeLabelCapableFormat } from './embeddedLabels.js';
import { maxReadFileBytes, readDriveFileContent, type DriveFileMetadata } from './driveFileRead.js';
import { macWithSessionKey } from './credentialCrypto.js';
import type { AttachmentKind } from './mailAttachmentContent.js';
import { chunksUntil, untilAborted, withSignal } from './deadline.js';

type GraphLike = Pick<Client, 'api'>;

/** Every refusal message starts with this, so a client and a test can recognise it. */
export const LABEL_REFUSAL_PREFIX = 'Refused by sensitivity label policy';

/**
 * A refusal: the item carries a blocked label, or its label can't be read. A
 * ToolCallError, so its message reaches the agent; the REST routes return it as a
 * 403. Already audited by the gate when thrown.
 */
export class SensitivityLabelBlockedError extends ToolCallError {
  constructor(readonly labelId: string | null, readonly detail: string) {
    super(
      labelId
        ? `${LABEL_REFUSAL_PREFIX}: this item carries sensitivity label ${labelId}, which your organization blocks from AI access.`
        : `${LABEL_REFUSAL_PREFIX}: ${detail}. Items whose label can't be checked are refused while label blocking is on.`,
    );
    this.name = 'SensitivityLabelBlockedError';
  }
}

export interface LabelGateContext {
  tenantId: string;
  session: { tenantId?: string; userId: string; email: string; deviceLabel?: string };
  /** Whose per-user lists apply, as for the deny list (the caller, plus a delegated mailbox's owner). */
  subject: DenySubject;
  /** The audit operation: the tool name on MCP, `<service>.<method>` on REST. */
  operation: string;
  /** `sync` for the server's own index sync, which acts for a grant's owner with no request. */
  source: 'mcp' | 'http' | 'sync';
  /**
   * The blocked-label policy, already read by a caller that refuses its own
   * request when the read fails. The gate then never reads it again, so a
   * failure can't turn into item-by-item refusals.
   */
  blocked?: ReadonlySet<string>;
  /** Items checked at once when filtering a list. Defaults to CHECK_CONCURRENCY. */
  concurrency?: number;
}

type Policy = { ok: true; blocked: ReadonlySet<string> } | { ok: false };

/**
 * A label verdict that keeps "blocked" apart from "can't tell". A read tool
 * refuses both the same way. The index sync can't: a blocked item is deleted
 * from the index, and one whose label can't be read now is asked about again
 * later, never allowed and never deleted on that account.
 */
export type LabelVerdict =
  /** `contentChecked`: the file's own bytes were judged, not only what Graph reported. */
  | { kind: 'allowed'; contentChecked?: boolean }
  | { kind: 'blocked'; labelId: string }
  | { kind: 'unreadable'; detail: string };

/** A verdict: null when the item may be returned. */
type Refusal = { labelId: string | null; detail: string } | null;

/** How a drive item is judged, beyond its path and name. */
interface DriveJudgement {
  /** The file's bytes, when the caller already holds them. */
  bytes?: Buffer;
  /** What Graph already reported for the file, so it isn't asked twice. */
  reported?: { labels: string[] } | { unreadable: string };
  /** The size the file was listed with, to refuse one over the inspection bound before a download. */
  declaredSize?: number;
  signal?: AbortSignal;
  /**
   * Read the file's own label (bounded) when Graph answers with no label at all.
   * For anything that returns a file's text or is taken as a lasting verdict.
   * Graph's empty answer is trusted only without it.
   */
  inspectWhenUnlabelled?: boolean;
}

/** Pointer to the `msip_labels` named property (PS_INTERNET_HEADERS) Outlook and Exchange stamp on labelled items. */
export const MSIP_LABELS_PROPERTY_ID = 'String {00020386-0000-0000-C000-000000000046} Name msip_labels';
/** PidTagMessageClass, to recognise an encrypted message that carries no readable label. */
export const MESSAGE_CLASS_PROPERTY_ID = 'String 0x001A';
export const LABEL_PROPERTIES_EXPAND =
  `singleValueExtendedProperties($filter=id eq '${MSIP_LABELS_PROPERTY_ID}' or id eq '${MESSAGE_CLASS_PROPERTY_ID}')`;

/** Parallel Graph calls when checking a page of items. */
const CHECK_CONCURRENCY = 5;

/**
 * The most bytes the gate pulls to judge an item it won't return itself: a file in
 * a listing or a search hit, an attachment in a message's attachment list. Never
 * more than the read cap (MAX_READ_FILE_BYTES). An item that would need more is
 * refused, as one whose label can't be read.
 */
export const DEFAULT_LABEL_INSPECTION_MAX_BYTES = 32 * 1024 * 1024;

export function labelInspectionMaxBytes(): number {
  return Math.min(DEFAULT_LABEL_INSPECTION_MAX_BYTES, maxReadFileBytes());
}

/** The most bytes one attachment list may pull, across all its attachments, to read their labels. */
export const DEFAULT_LABEL_LISTING_MAX_TOTAL_BYTES = 64 * 1024 * 1024;
/** How long one attachment list may spend reading labels, well under the ingress timeout. */
export const DEFAULT_LABEL_LISTING_DEADLINE_MS = 60_000;

const LISTING_OUT_OF_TIME = 'the list ran out of time to check labels';
const LISTING_ALLOWANCE_SPENT = 'the list used up its byte allowance for checking labels';

/** A positive integer setting, or the default when unset or invalid, so a typo never removes a bound. */
function positiveIntSetting(name: string, fallback: number): number {
  // eslint-disable-next-line security/detect-object-injection -- name is one of this module's own setting constants
  const raw = (process.env[name] ?? '').trim();
  if (raw === '') return fallback;
  if (!/^\d+$/.test(raw) || Number(raw) === 0 || !Number.isSafeInteger(Number(raw))) {
    console.error(`[sensitivityLabels] Ignoring invalid ${name}=${JSON.stringify(raw)}; using ${fallback}`);
    return fallback;
  }
  return Number(raw);
}

/**
 * The work one attachment list may do to read labels: a deadline
 * (LABEL_LISTING_DEADLINE_MS) and a total byte allowance
 * (LABEL_LISTING_MAX_TOTAL_BYTES) on top of the per-item inspection bound. The
 * deadline starts when the budget is made, so a caller makes it before the
 * parent message's label read and passes `signal` to that read as well. Every
 * Graph request under it carries the signal and every await on it is raced
 * against the signal (deadline.ts), so a request or stream that stalls is
 * released on time. An item the budget can't cover is refused.
 */
export class ListingInspectionBudget {
  readonly signal: AbortSignal;
  private remaining: number;

  constructor() {
    this.signal = AbortSignal.timeout(positiveIntSetting('LABEL_LISTING_DEADLINE_MS', DEFAULT_LABEL_LISTING_DEADLINE_MS));
    this.remaining = positiveIntSetting('LABEL_LISTING_MAX_TOTAL_BYTES', DEFAULT_LABEL_LISTING_MAX_TOTAL_BYTES);
  }

  /** Why the next read may not start, or null when it may. */
  refusal(): string | null {
    if (this.signal.aborted) return LISTING_OUT_OF_TIME;
    if (this.remaining <= 0) return LISTING_ALLOWANCE_SPENT;
    return null;
  }

  /**
   * Pass `stream` through, counting each chunk against the allowance, and fail
   * with ListingAllowanceSpent on the chunk that runs past it. Reads in flight
   * at once share the allowance, so none of them reserves bytes it may not pull.
   */
  async *metered(stream: AsyncIterable<unknown>): AsyncGenerator<unknown> {
    for await (const chunk of stream) {
      this.remaining -= Buffer.isBuffer(chunk) || chunk instanceof Uint8Array ? chunk.length : 0;
      if (this.remaining < 0) throw new ListingAllowanceSpent();
      yield chunk;
    }
  }
}

/** A list's byte allowance ran out partway through a read. */
class ListingAllowanceSpent extends Error {}

/** Inspections that may hold a body in memory at once, per gate. */
const INSPECT_CONCURRENCY = 2;

/** A counting semaphore: at most `n` callers inside run() at once. */
class Slots {
  private readonly waiting: Array<() => void> = [];
  constructor(private free: number) {}

  async run<R>(fn: () => Promise<R>): Promise<R> {
    if (this.free > 0) this.free--;
    else await new Promise<void>((resolve) => this.waiting.push(resolve));
    try {
      return await fn();
    } finally {
      const next = this.waiting.shift();
      if (next) next();
      else this.free++;
    }
  }
}

/** Bytes pulled for a label verdict, or why they weren't. */
type Inspected = { kind: 'bytes'; bytes: Buffer } | { kind: 'plain' } | { kind: 'too-large' };

/**
 * Read a body for a label verdict, never holding more than `limit` bytes past
 * the first kilobyte. With `plainStops`, the read stops after the first
 * PDF_HEADER_WINDOW bytes when they open no format that can carry a label, so a
 * large photo or text file costs one chunk; a PDF header may sit anywhere in
 * them, so the verdict waits for all of them. A body whose declared or streamed
 * size is over the limit is `too-large`. Returning out of for-await destroys the
 * stream.
 */
async function readForInspection(
  stream: AsyncIterable<unknown>,
  limit: number,
  opts: { plainStops: boolean; declaredSize?: number },
): Promise<Inspected> {
  const overDeclared = typeof opts.declaredSize === 'number' && opts.declaredSize > limit;
  if (overDeclared && !opts.plainStops) return { kind: 'too-large' };
  const chunks: Buffer[] = [];
  let total = 0;
  let decided = !opts.plainStops;
  for await (const chunk of stream) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as Uint8Array);
    total += buf.length;
    chunks.push(buf);
    if (!decided && total >= PDF_HEADER_WINDOW) {
      if (!startsLikeLabelCapableFormat(Buffer.concat(chunks))) return { kind: 'plain' };
      decided = true;
      if (overDeclared) return { kind: 'too-large' };
    }
    // Undecided means under PDF_HEADER_WINDOW bytes held, so the bound waits for the verdict.
    if (decided && total > limit) return { kind: 'too-large' };
  }
  const bytes = Buffer.concat(chunks);
  if (!decided && !startsLikeLabelCapableFormat(bytes)) return { kind: 'plain' };
  if (total > limit || overDeclared) return { kind: 'too-large' };
  return { kind: 'bytes', bytes };
}

async function mapLimit<T, R>(items: T[], limit: number, fn: (item: T) => Promise<R>): Promise<R[]> {
  const out: R[] = new Array(items.length);
  let next = 0;
  const workers = Array.from({ length: Math.min(limit, items.length) }, async () => {
    while (next < items.length) {
      const i = next++;
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into local arrays
      out[i] = await fn(items[i]);
    }
  });
  await Promise.all(workers);
  return out;
}

/** True for a message class whose body is encrypted (S/MIME envelope or Rights Management). */
function isEncryptedMessageClass(cls: string | undefined): boolean {
  if (!cls) return false;
  const c = cls.toLowerCase();
  if (c.startsWith('ipm.note.smime')) return !c.includes('multipartsigned');
  return c.includes('rpmsg');
}

interface ExtendedProperty { id?: string; value?: string }

/** The label ids and message class from an item's expanded extended properties. */
export function outlookLabelProperties(item: { singleValueExtendedProperties?: ExtendedProperty[] }): { labels: string[]; messageClass?: string } {
  let labels: string[] = [];
  let messageClass: string | undefined;
  for (const p of item.singleValueExtendedProperties ?? []) {
    const id = (p.id ?? '').toLowerCase();
    if (id.endsWith('name msip_labels')) labels = labelsFromMsipText(p.value ?? '');
    else if (id === MESSAGE_CLASS_PROPERTY_ID.toLowerCase()) messageClass = p.value;
  }
  return { labels, messageClass };
}

/** Graph's extractSensitivityLabels result, or a reason it can't be trusted. */
async function extractDriveItemLabels(graph: GraphLike, itemPath: string, signal?: AbortSignal): Promise<{ labels: string[] } | { unreadable: string }> {
  signal?.throwIfAborted();
  try {
    const request = graph.api(`${itemPath}/extractSensitivityLabels`);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const res: any = await (signal ? request.option('signal', signal) : request).post(undefined);
    const list = res?.value?.labels ?? res?.labels;
    if (!Array.isArray(list)) return { unreadable: 'Microsoft Graph returned no label result for the file' };
    const labels = list
      .map((l: { sensitivityLabelId?: unknown }) => (typeof l?.sensitivityLabelId === 'string' ? l.sensitivityLabelId.toLowerCase() : null))
      .filter((id: string | null): id is string => Boolean(id));
    return { labels };
  } catch (err) {
    const code = err instanceof GraphError && err.code ? err.code : err instanceof GraphError ? String(err.statusCode) : 'error';
    return { unreadable: `Microsoft Graph could not read the file's label (${code})` };
  }
}

export class LabelGate {
  private policy: Promise<Policy> | undefined;
  private readonly slots = new Slots(INSPECT_CONCURRENCY);

  constructor(private readonly ctx: LabelGateContext) {}

  private load(): Promise<Policy> {
    if (this.ctx.blocked) this.policy ??= Promise.resolve({ ok: true, blocked: this.ctx.blocked });
    this.policy ??= loadBlockedLabelIds(this.ctx.tenantId, this.ctx.subject).then(
      (blocked): Policy => ({ ok: true, blocked }),
      (err: unknown): Policy => {
        console.error('[sensitivityLabels] Blocked-label policy unavailable — failing closed:', err instanceof Error ? err.message : err);
        return { ok: false };
      },
    );
    return this.policy;
  }

  /** True when there is anything to enforce: a blocked label, or a policy that could not be read. */
  async active(): Promise<boolean> {
    const p = await this.load();
    return !p.ok || p.blocked.size > 0;
  }

  /** The verdict for an item carrying `labels`, or whose label could not be read. */
  private async judge(labels: string[], unreadable?: string): Promise<Refusal> {
    const p = await this.load();
    if (!p.ok) return { labelId: null, detail: 'the blocked-label policy could not be read' };
    const hit = labels.find((id) => p.blocked.has(id.toLowerCase()));
    if (hit) return { labelId: hit.toLowerCase(), detail: `sensitivity label ${hit.toLowerCase()} is blocked` };
    if (unreadable) return { labelId: null, detail: `the item's sensitivity label could not be read: ${unreadable}` };
    return null;
  }

  /** Write the audit row for a refusal. Identifiers and the label id only, never content. */
  private audit(resource: string, refusal: NonNullable<Refusal>, withheld?: string): void {
    const why = refusal.labelId ? `sensitivity label ${refusal.labelId} blocked` : `sensitivity label unreadable: ${refusal.detail}`;
    logAccess({
      ...auditActor({ ...this.ctx.session, tenantId: this.ctx.tenantId }),
      operation: this.ctx.operation,
      resource,
      result: 'denied',
      reason: withheld ? `${withheld} withheld: ${why}` : why,
      source: this.ctx.source,
    });
  }

  private refuse(resource: string, refusal: NonNullable<Refusal>): never {
    this.audit(resource, refusal);
    throw new SensitivityLabelBlockedError(refusal.labelId, refusal.detail);
  }

  private verdictOf(resource: string, refusal: Refusal): LabelVerdict {
    if (!refusal) return { kind: 'allowed' };
    this.audit(resource, refusal);
    return refusal.labelId ? { kind: 'blocked', labelId: refusal.labelId } : { kind: 'unreadable', detail: refusal.detail };
  }

  /**
   * The verdict on a drive item, by what Graph reports and the item's own bytes
   * (bounded), as filterDriveItems judges a search hit. An empty answer from
   * Graph is checked against the file's own label unless `trustUnlabelled` says
   * the caller already holds a verdict on these bytes under this policy (the
   * index's check, labelCheckToken). A refusal is audited. `signal` cancels its
   * Graph calls: the label request and any bounded download of the content.
   */
  async driveItemVerdict(
    graph: GraphLike,
    itemPath: string,
    name: string | undefined,
    size?: number,
    signal?: AbortSignal,
    trustUnlabelled = false,
  ): Promise<LabelVerdict> {
    if (!(await this.active())) return { kind: 'allowed' };
    const { refusal, contentChecked } = await this.judgeDriveItemWith(graph, itemPath, name, {
      declaredSize: size,
      signal,
      inspectWhenUnlabelled: !trustUnlabelled,
    });
    // A verdict reached because the calls were cancelled is no verdict.
    signal?.throwIfAborted();
    if (!refusal) return { kind: 'allowed', contentChecked };
    return this.verdictOf(itemPath, refusal);
  }

  /**
   * An opaque token naming one version of one file as judged under the
   * blocked-label policy now in force: a MAC over the file's path, its
   * last-modified time and the sorted blocked ids, under the server's session
   * key. Null while the policy can't be read. The index keeps the token from the
   * read that judged the file's bytes and hands it back with a check; a token
   * that still matches means neither the file nor the policy has changed since,
   * so an empty answer from Graph needs no second read of the bytes. It reveals
   * nothing about the policy: a different file, version or policy gives an
   * unrelated value. Null too without a session key, which costs only the
   * reads a matching token would have saved.
   */
  async labelCheckToken(itemPath: string, lastModified: string): Promise<string | null> {
    const p = await this.load();
    if (!p.ok) return null;
    const ids = [...p.blocked].sort().join(',');
    try {
      return macWithSessionKey('label-check-v1', `${this.ctx.tenantId}\n${itemPath}\n${lastModified}\n${ids}`);
    } catch {
      return null;
    }
  }

  /**
   * The verdict on a message or event already read with LABEL_PROPERTIES_EXPAND,
   * so the label costs no call of its own. A refusal is audited under `resource`.
   */
  async outlookItemVerdict(resource: string, item: { singleValueExtendedProperties?: ExtendedProperty[] }): Promise<LabelVerdict> {
    if (!(await this.active())) return { kind: 'allowed' };
    return this.verdictOf(resource, await this.judgeOutlookItem(item));
  }

  // ── Files ──

  /**
   * The verdict for a drive item from what Graph reports, plus the item's own
   * bytes when the caller has them. A label-capable file whose label Graph can't
   * read is refused, unless its bytes are in hand and carry a readable label.
   *
   * Every file is asked about, whatever it is called: a labelled document renamed
   * to `.zip` keeps its label, in SharePoint and in its bytes. Graph reports no
   * label for a type it doesn't label, so a failed Graph read of a file whose
   * name isn't label-capable doesn't refuse it by itself. Its name can't be
   * trusted to say what it is, though, so without bytes in hand the gate reads
   * its content (bounded): bytes that open no label-capable format are kept,
   * bytes that do are judged by their own label, and content that can't be read
   * within the bound is refused.
   */
  private async judgeDriveItem(graph: GraphLike, itemPath: string, name: string | undefined, opts: DriveJudgement = {}): Promise<Refusal> {
    return (await this.judgeDriveItemWith(graph, itemPath, name, opts)).refusal;
  }

  /**
   * judgeDriveItem, saying also whether the file's own bytes were judged.
   *
   * With `inspectWhenUnlabelled`, an empty answer from Graph is a reason to
   * read the file as well: Graph can report no label for hours after a file is
   * labelled, and for a file labelled before label support was turned on. Bytes
   * that open no label-capable format settle it after one chunk; any other file
   * is judged by the label inside it, and one that can't be read within the
   * bound is refused.
   */
  private async judgeDriveItemWith(
    graph: GraphLike,
    itemPath: string,
    name: string | undefined,
    opts: DriveJudgement,
  ): Promise<{ refusal: Refusal; contentChecked: boolean }> {
    const { declaredSize, signal } = opts;
    let bytes = opts.bytes;
    let contentChecked = bytes !== undefined;
    // A policy that can't be read refuses everything; Graph needn't be asked.
    const unpoliced = await this.judge([]);
    if (unpoliced) return { refusal: unpoliced, contentChecked };
    const reported = opts.reported ?? await extractDriveItemLabels(graph, itemPath, signal);
    const labels = 'labels' in reported ? [...reported.labels] : [];
    let unreadable = 'unreadable' in reported && isLabelCapableFile(name) ? reported.unreadable : undefined;
    // A label Graph reports and the policy blocks settles it without a download.
    const early = await this.judge(labels);
    if (early) return { refusal: early, contentChecked };
    const unlabelled = 'labels' in reported && reported.labels.length === 0;
    if (!bytes && (('unreadable' in reported && !isLabelCapableFile(name)) || (unlabelled && opts.inspectWhenUnlabelled))) {
      const inspected = await this.inspectDriveContent(graph, itemPath, declaredSize, signal);
      if (inspected.kind === 'bytes') bytes = inspected.bytes;
      else if (inspected.kind === 'unreadable') {
        const graphSaid = 'unreadable' in reported ? reported.unreadable : 'Microsoft Graph reported no label for the file';
        unreadable = `${graphSaid}, and ${inspected.reason}`;
      }
      contentChecked = inspected.kind !== 'unreadable';
    }
    if (bytes) {
      const embedded = readEmbeddedFileLabels(name, bytes);
      if (embedded.kind === 'labels') {
        labels.push(...embedded.labels);
        if (embedded.labels.length > 0) unreadable = undefined;
      } else if (embedded.kind === 'unreadable') {
        // Whatever labels the bytes did show still count, so a blocked one is named.
        // With none from Graph, the file's own label is unknown (an encrypted file
        // SharePoint never processed, or a PDF part that couldn't be read).
        const graphLabelled = labels.length > 0;
        labels.push(...(embedded.labels ?? []));
        if (!graphLabelled) unreadable ??= embedded.reason;
      }
    }
    return { refusal: await this.judge(labels, unreadable), contentChecked };
  }

  /** A drive file's content read for a label verdict only, bounded by labelInspectionMaxBytes. */
  private async inspectDriveContent(
    graph: GraphLike,
    itemPath: string,
    declaredSize?: number,
    signal?: AbortSignal,
  ): Promise<{ kind: 'plain' } | { kind: 'bytes'; bytes: Buffer } | { kind: 'unreadable'; reason: string }> {
    const limit = labelInspectionMaxBytes();
    try {
      const r = await this.slots.run(async () => {
        signal?.throwIfAborted();
        const request = graph.api(`${itemPath}/content`);
        const stream = (await (signal ? request.option('signal', signal) : request).getStream()) as AsyncIterable<unknown> & { destroy?: (err?: Error) => void };
        // An abort mid-download destroys the stream, so the read stops pulling bytes.
        const onAbort = (): void => stream.destroy?.(signal?.reason instanceof Error ? signal.reason : new Error('aborted'));
        signal?.addEventListener('abort', onAbort, { once: true });
        try {
          signal?.throwIfAborted();
          return await readForInspection(stream, limit, { plainStops: true, declaredSize });
        } finally {
          signal?.removeEventListener('abort', onAbort);
        }
      });
      if (r.kind === 'too-large') return { kind: 'unreadable', reason: `its content is over the ${limit}-byte limit for checking a label` };
      return r;
    } catch {
      return { kind: 'unreadable', reason: 'its content could not be read to check for a label' };
    }
  }

  /** Refuse a drive item before any of it is returned. `itemPath` is the Graph `.../items/{id}` path. */
  async assertDriveItem(graph: GraphLike, itemPath: string, name: string | undefined): Promise<void> {
    if (!(await this.active())) return;
    const refusal = await this.judgeDriveItem(graph, itemPath, name);
    if (refusal) this.refuse(itemPath, refusal);
  }

  /**
   * Download a drive file for a read tool, refusing it when its label is blocked
   * or can't be read. The label Graph reports is checked before the download;
   * the label inside the bytes after it, before anything is returned. Both are
   * checked for every file, not only those with a label-capable name.
   * `read.limit` narrows the byte cap below MAX_READ_FILE_BYTES, and
   * `read.signal` cancels the label request and the download (readDriveFileContent).
   */
  async readDriveFile(graph: GraphLike, itemPath: string, metadata: DriveFileMetadata, read: { limit?: number; signal?: AbortSignal } = {}): Promise<Buffer> {
    const limit = read.limit ?? maxReadFileBytes();
    if (!(await this.active())) return readDriveFileContent(graph, `${itemPath}/content`, metadata, limit, read.signal);
    const unpoliced = await this.judge([]);
    if (unpoliced) this.refuse(itemPath, unpoliced);
    const reported = await extractDriveItemLabels(graph, itemPath, read.signal);
    read.signal?.throwIfAborted();
    // A blocked label Graph reports stops the read before a byte is pulled.
    const early = await this.judge('labels' in reported ? reported.labels : []);
    if (early) this.refuse(itemPath, early);
    read.signal?.throwIfAborted();
    const bytes = await readDriveFileContent(graph, `${itemPath}/content`, metadata, limit, read.signal);
    const refusal = await this.judgeDriveItem(graph, itemPath, metadata.name, { bytes, reported });
    if (refusal) this.refuse(itemPath, refusal);
    return bytes;
  }

  /** Refuse file bytes already in hand (a drive file fetched to attach to mail). */
  async assertDriveBytes(graph: GraphLike, itemPath: string, name: string | undefined, bytes: Buffer): Promise<void> {
    if (!(await this.active())) return;
    const refusal = await this.judgeDriveItem(graph, itemPath, name, { bytes });
    if (refusal) this.refuse(itemPath, refusal);
  }

  /**
   * Drop drive items (search hits, folder listings) whose label is blocked or
   * can't be read. Each drop is audited. Folders carry no file label and are
   * kept. `itemPathOf` returns null when the item can't be addressed, which drops
   * the file whatever it is called: a name can't vouch for a file nobody can read.
   *
   * `kind` says what the caller returns. A search hit carries a summary drawn
   * from the file's text, so a file Graph reports no label for is also judged by
   * the label inside it (bounded), and dropped when that can't be read. A folder
   * listing returns names only and takes Graph's empty answer: reading every
   * Office file in a 200-item page to check it costs a download per file
   * (docs/sensitivity-labels.md, "What it does not cover").
   */
  async filterDriveItems<T extends { id?: string; name?: string; type?: string; folder?: unknown; size?: number | null }>(
    graph: GraphLike,
    items: T[],
    itemPathOf: (item: T) => string | null,
    kind: 'search' | 'listing',
  ): Promise<T[]> {
    if (items.length === 0 || !(await this.active())) return items;
    const verdicts = await mapLimit(items, this.ctx.concurrency ?? CHECK_CONCURRENCY, async (item): Promise<{ refusal: Refusal; resource: string }> => {
      if (item.type === 'folder' || item.folder !== undefined) return { refusal: await this.judge([]), resource: '' };
      const path = itemPathOf(item);
      if (!path) return { refusal: await this.judge([], 'the file could not be addressed to read its label'), resource: `item:${item.id ?? 'unknown'}` };
      const size = typeof item.size === 'number' ? item.size : undefined;
      return { refusal: await this.judgeDriveItem(graph, path, item.name, { declaredSize: size, inspectWhenUnlabelled: kind === 'search' }), resource: path };
    });
    return items.filter((_item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the filter index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return true;
      this.audit(v.resource, v.refusal);
      return false;
    });
  }

  // ── Mail and calendar ──

  private async judgeOutlookItem(item: { singleValueExtendedProperties?: ExtendedProperty[] }): Promise<Refusal> {
    const { labels, messageClass } = outlookLabelProperties(item);
    const unreadable = labels.length === 0 && isEncryptedMessageClass(messageClass) ? 'encrypted message with no readable label' : undefined;
    return this.judge(labels, unreadable);
  }

  private async fetchOutlookLabels(graph: GraphLike, itemPath: string, signal?: AbortSignal): Promise<{ singleValueExtendedProperties?: ExtendedProperty[] }> {
    signal?.throwIfAborted();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return (await untilAborted(withSignal(graph.api(itemPath).select('id').expand(LABEL_PROPERTIES_EXPAND), signal).get(), signal)) as any;
  }

  /**
   * Refuse a message or event (`itemPath` is its Graph path) whose label is
   * blocked. A failed label read refuses the item.
   */
  async assertOutlookItem(graph: GraphLike, itemPath: string, signal?: AbortSignal): Promise<void> {
    if (!(await this.active())) return;
    let refusal: Refusal;
    try {
      refusal = await this.judgeOutlookItem(await this.fetchOutlookLabels(graph, itemPath, signal));
    } catch (err) {
      // An item that isn't there is the caller's own error to report.
      if (err instanceof GraphError && err.statusCode === 404) throw err;
      refusal = await this.judge([], 'Microsoft Graph could not read the item\'s label');
    }
    if (refusal) this.refuse(itemPath, refusal);
  }

  /**
   * The subject a write may echo back for the message or event at `itemPath`
   * (move, update): the subject, or undefined when the item's label is blocked
   * or can't be read. The write itself has already happened; only the echo is
   * withheld, and the withholding is audited.
   */
  async echoableSubject(graph: GraphLike, itemPath: string, subject: string | undefined): Promise<string | undefined> {
    if (subject === undefined || !(await this.active())) return subject;
    let refusal: Refusal;
    try {
      refusal = await this.judgeOutlookItem(await this.fetchOutlookLabels(graph, itemPath));
    } catch {
      refusal = await this.judge([], 'Microsoft Graph could not read the item\'s label');
    }
    if (!refusal) return subject;
    this.audit(itemPath, refusal, 'subject');
    return undefined;
  }

  /** Drop messages or events (by id under `collectionPath`, e.g. `/me/messages`) whose label is blocked or unreadable. */
  async filterOutlookItems<T extends { id?: string }>(graph: GraphLike, collectionPath: string, items: T[]): Promise<T[]> {
    if (items.length === 0 || !(await this.active())) return items;
    const verdicts = await mapLimit(items, this.ctx.concurrency ?? CHECK_CONCURRENCY, async (item): Promise<{ refusal: Refusal; resource: string }> => {
      const path = `${collectionPath}/${item.id ?? ''}`;
      if (!item.id) return { refusal: await this.judge([], 'the item has no id to read its label by'), resource: collectionPath };
      try {
        return { refusal: await this.judgeOutlookItem(await this.fetchOutlookLabels(graph, path)), resource: path };
      } catch {
        return { refusal: await this.judge([], 'Microsoft Graph could not read the item\'s label'), resource: path };
      }
    });
    return items.filter((_item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the filter index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return true;
      this.audit(v.resource, v.refusal);
      return false;
    });
  }

  /** The verdict on an attachment's bytes: a file by the label inside it, an attached email by its MIME `msip_labels`. */
  private async judgeAttachmentBytes(attachment: { name?: string; attachmentType: string }, bytes: Buffer): Promise<Refusal> {
    if (attachment.attachmentType === 'item') return this.judge(labelsFromMsipText(bytes.toString('latin1')));
    const embedded = readEmbeddedFileLabels(attachment.name, bytes);
    if (embedded.kind === 'labels') return this.judge(embedded.labels);
    // An unreadable file is refused, by its blocked label when one was found.
    return embedded.kind === 'unreadable' ? this.judge(embedded.labels ?? [], embedded.reason) : this.judge([]);
  }

  /**
   * Refuse an attachment's bytes: a file attachment by the label inside the file,
   * an attached email by the `msip_labels` header in its MIME. The parent message
   * has already been checked with assertOutlookItem.
   */
  async assertAttachment(resource: string, attachment: { name?: string; attachmentType: string; contentType?: string }, bytes: Buffer): Promise<void> {
    if (!(await this.active())) return;
    const refusal = await this.judgeAttachmentBytes(attachment, bytes);
    if (refusal) this.refuse(resource, refusal);
  }

  /**
   * Drop attachments from a message's attachment list whose own label is blocked
   * or can't be read. Graph reports no label for an attachment, so every file
   * attachment and attached item is fetched and judged by its bytes, whatever its
   * name (a labelled document attached as `.bin` or with no extension still
   * carries its label). Links to cloud files are kept. The parent message has
   * already been checked with assertOutlookItem. Each drop is audited.
   *
   * The bytes are read for the verdict only, from `$value`, never encoded, and
   * bounded by labelInspectionMaxBytes, at most INSPECT_CONCURRENCY at a time. An
   * attached item, or a file with a label-capable name, whose listed size is
   * over the bound is refused before any GET. Any other file is read until its
   * first bytes show whether it is a label-capable format; one that isn't is
   * kept, one that is and is over the bound by its listed or streamed size is
   * refused.
   *
   * The whole list runs under one ListingInspectionBudget: a deadline and a total
   * byte allowance. The caller makes it before the parent message's label read
   * and passes its signal there too. An attachment the budget can't cover, or
   * whose read the deadline cuts off, is dropped.
   */
  async filterAttachments<T extends { id?: string; name?: string; size?: number; '@odata.type'?: string }>(
    graph: GraphLike,
    messagePath: string,
    items: T[],
    budget: ListingInspectionBudget = new ListingInspectionBudget(),
  ): Promise<T[]> {
    if (items.length === 0 || !(await this.active())) return items;
    const verdicts = await mapLimit(items, this.ctx.concurrency ?? CHECK_CONCURRENCY, async (item): Promise<{ refusal: Refusal; resource: string }> => {
      const kind: AttachmentKind = item['@odata.type'] === '#microsoft.graph.itemAttachment' ? 'item'
        : item['@odata.type'] === '#microsoft.graph.referenceAttachment' ? 'reference' : 'file';
      if (kind === 'reference') return { refusal: await this.judge([]), resource: '' };
      const resource = `${messagePath}/attachments/${item.id ?? ''}`;
      if (!item.id) return { refusal: await this.judge([], 'the attachment has no id to read its label by'), resource };
      const limit = labelInspectionMaxBytes();
      const declaredSize = typeof item.size === 'number' ? item.size : undefined;
      const plainStops = kind === 'file' && !isLabelCapableFile(item.name);
      const tooLarge = (): Promise<Refusal> => this.judge([], `the attachment is over the ${limit}-byte limit for checking its label`);
      if (!plainStops && declaredSize !== undefined && declaredSize > limit) return { refusal: await tooLarge(), resource };
      const { signal } = budget;
      let verdict: Refusal | undefined;
      let spent = false;
      try {
        verdict = await this.slots.run(async () => {
          const refused = budget.refusal();
          if (refused) return this.judge([], refused);
          const stream = await untilAborted(withSignal(graph.api(`${resource}/$value`), signal).getStream(), signal);
          const r = await readForInspection(budget.metered(chunksUntil(stream as AsyncIterable<unknown>, signal)), limit, { plainStops, declaredSize });
          if (r.kind === 'plain') return this.judge([]);
          if (r.kind === 'too-large') return tooLarge();
          return this.judgeAttachmentBytes({ name: item.name, attachmentType: kind }, r.bytes);
        });
      } catch (err) {
        spent = err instanceof ListingAllowanceSpent;
        verdict = undefined;
      }
      const failed = signal.aborted ? LISTING_OUT_OF_TIME : spent ? LISTING_ALLOWANCE_SPENT : 'the attachment could not be read to check its label';
      return { refusal: verdict === undefined ? await this.judge([], failed) : verdict, resource };
    });
    return items.filter((_item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the filter index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return true;
      this.audit(v.resource, v.refusal);
      return false;
    });
  }
}
