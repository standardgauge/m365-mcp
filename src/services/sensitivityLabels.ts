/**
 * Refuse files, messages and events that carry a blocked sensitivity label,
 * before their content goes back to the caller.
 *
 * An administrator names the Purview labels an agent may never read, as deny
 * entries of type `label` (labelPolicy.ts). A user or an agent key can add more,
 * and can't remove the administrator's. Every read path that returns content, a
 * content-derived preview, or a labelled item's name, subject, size or dates in a
 * listing asks a LabelGate first:
 *
 *   - OneDrive and SharePoint files: the label Graph reports through
 *     extractSensitivityLabels, plus the label written into the file itself
 *     (embeddedLabels.ts), checked before content, a download, a mail attachment
 *     built from the file, a search hit, or a folder listing entry is returned.
 *   - Mail and calendar items: the `msip_labels` property Outlook and Exchange
 *     stamp on a labelled item, read as a single-value extended property, before a
 *     body, a preview, an attachment, a reply draft or an event listing entry is
 *     produced.
 *   - Mail attachments, read or listed: the parent message's label, then the
 *     label inside the attachment's own bytes.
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
import { isLabelCapableFile, labelsFromMsipText, readEmbeddedFileLabels } from './embeddedLabels.js';
import { readDriveFileContent, maxReadFileBytes, FileTooLargeError, type DriveFileMetadata } from './driveFileRead.js';
import { readMailAttachmentBytes, AttachmentTooLargeError } from './mailAttachmentContent.js';
import { untilAborted, withSignal } from './deadline.js';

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
  source: 'mcp' | 'http';
}

type Policy = { ok: true; blocked: ReadonlySet<string> } | { ok: false };

/** A verdict: null when the item may be returned. */
type Refusal = { labelId: string | null; detail: string } | null;

/** Pointer to the `msip_labels` named property (PS_INTERNET_HEADERS) Outlook and Exchange stamp on labelled items. */
export const MSIP_LABELS_PROPERTY_ID = 'String {00020386-0000-0000-C000-000000000046} Name msip_labels';
/** PidTagMessageClass, to recognise an encrypted message that carries no readable label. */
export const MESSAGE_CLASS_PROPERTY_ID = 'String 0x001A';
export const LABEL_PROPERTIES_EXPAND =
  `singleValueExtendedProperties($filter=id eq '${MSIP_LABELS_PROPERTY_ID}' or id eq '${MESSAGE_CLASS_PROPERTY_ID}')`;

/** Parallel Graph label calls when checking a page of items. Downloads run one at a time. */
const CHECK_CONCURRENCY = 5;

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

/**
 * Bounds on the downloads one listing makes to read the labels inside its files
 * and attachments. A listing returns no content, so it gets a far smaller allowance
 * than a read (MAX_READ_FILE_BYTES): without one, a folder of 200 large Office
 * files would download all of them, several at once, in a single call.
 */
export const DEFAULT_LISTING_LABEL_FILE_BYTES = 32 * 1024 * 1024;
export const DEFAULT_LISTING_LABEL_TOTAL_BYTES = 64 * 1024 * 1024;
export const DEFAULT_LISTING_LABEL_DEADLINE_MS = 60_000;

/** A positive integer setting, or the default when unset or invalid, so a typo never removes a bound. */
function positiveIntSetting(name: string, raw: string | undefined, fallback: number): number {
  const v = (raw ?? '').trim();
  if (v === '') return fallback;
  if (!/^\d+$/.test(v) || Number(v) === 0 || !Number.isSafeInteger(Number(v))) {
    console.error(`[sensitivityLabels] Ignoring invalid ${name}=${JSON.stringify(v)}; using ${fallback}`);
    return fallback;
  }
  return Number(v);
}

const LISTING_OUT_OF_TIME = 'the listing ran out of time to read the labels inside its files';
const LISTING_FILE_TOO_LARGE = 'the file is over the size limit for reading its label in a listing';

/**
 * What one listing may spend reading labels inside items: a per-item byte cap
 * (LABEL_LISTING_MAX_FILE_BYTES), a total across the listing
 * (LABEL_LISTING_MAX_TOTAL_BYTES) and a deadline (LABEL_LISTING_DEADLINE_MS, well
 * under the ingress timeout). Callers download one item at a time, so at most one
 * capped item is in memory. An item the budget can't cover is refused.
 */
export class ListingInspectionBudget {
  private remaining: number;
  private readonly perItem: number;
  readonly signal: AbortSignal;

  constructor() {
    this.perItem = positiveIntSetting('LABEL_LISTING_MAX_FILE_BYTES', process.env.LABEL_LISTING_MAX_FILE_BYTES, DEFAULT_LISTING_LABEL_FILE_BYTES);
    this.remaining = positiveIntSetting('LABEL_LISTING_MAX_TOTAL_BYTES', process.env.LABEL_LISTING_MAX_TOTAL_BYTES, DEFAULT_LISTING_LABEL_TOTAL_BYTES);
    this.signal = AbortSignal.timeout(positiveIntSetting('LABEL_LISTING_DEADLINE_MS', process.env.LABEL_LISTING_DEADLINE_MS, DEFAULT_LISTING_LABEL_DEADLINE_MS));
  }

  /** The byte limit for the next download, or why the item may not be downloaded. `size` is the listed size, when known. */
  allow(size: number | undefined): { limit: number } | { refused: string } {
    if (this.signal.aborted) return { refused: LISTING_OUT_OF_TIME };
    if (size !== undefined && size > this.perItem) return { refused: LISTING_FILE_TOO_LARGE };
    const limit = Math.min(this.perItem, this.remaining);
    if (limit <= 0 || (size !== undefined && size > limit)) {
      return { refused: 'the listing used up its byte budget for reading the labels inside its files' };
    }
    return { limit };
  }

  /** Count bytes a download pulled (or may have pulled, when it failed) against the total. */
  charge(bytes: number): void {
    this.remaining -= bytes;
  }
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
  try {
    const request = withSignal(graph.api(`${itemPath}/extractSensitivityLabels`), signal);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    const res: any = await untilAborted(request.post(undefined) as Promise<unknown>, signal);
    const list = res?.value?.labels ?? res?.labels;
    if (!Array.isArray(list)) return { unreadable: 'Microsoft Graph returned no label result for the file' };
    const labels = list
      .map((l: { sensitivityLabelId?: unknown }) => (typeof l?.sensitivityLabelId === 'string' ? l.sensitivityLabelId.toLowerCase() : null))
      .filter((id: string | null): id is string => Boolean(id));
    return { labels };
  } catch (err) {
    if (signal?.aborted) return { unreadable: LISTING_OUT_OF_TIME };
    const code = err instanceof GraphError && err.code ? err.code : err instanceof GraphError ? String(err.statusCode) : 'error';
    return { unreadable: `Microsoft Graph could not read the file's label (${code})` };
  }
}

export class LabelGate {
  private policy: Promise<Policy> | undefined;

  constructor(private readonly ctx: LabelGateContext) {}

  private load(): Promise<Policy> {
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
  private audit(resource: string, refusal: NonNullable<Refusal>): void {
    logAccess({
      ...auditActor({ ...this.ctx.session, tenantId: this.ctx.tenantId }),
      operation: this.ctx.operation,
      resource,
      result: 'denied',
      reason: refusal.labelId ? `sensitivity label ${refusal.labelId} blocked` : `sensitivity label unreadable: ${refusal.detail}`,
      source: this.ctx.source,
    });
  }

  private refuse(resource: string, refusal: NonNullable<Refusal>): never {
    this.audit(resource, refusal);
    throw new SensitivityLabelBlockedError(refusal.labelId, refusal.detail);
  }

  // ── Files ──

  /**
   * The verdict for a drive item from what Graph reports, plus the item's own
   * bytes when the caller has them. A label-capable file whose label Graph can't
   * read is refused, unless its bytes are in hand and carry a readable label.
   */
  private async judgeDriveItem(
    graph: GraphLike,
    itemPath: string,
    name: string | undefined,
    bytes?: Buffer,
    alreadyReported?: { labels: string[] } | { unreadable: string },
  ): Promise<Refusal> {
    if (!isLabelCapableFile(name)) return this.judge([]);
    const reported = alreadyReported ?? await extractDriveItemLabels(graph, itemPath);
    const labels = 'labels' in reported ? [...reported.labels] : [];
    let unreadable = 'unreadable' in reported ? reported.unreadable : undefined;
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
    return this.judge(labels, unreadable);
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
   * the label inside the bytes after it, before anything is returned.
   */
  async readDriveFile(graph: GraphLike, itemPath: string, metadata: DriveFileMetadata): Promise<Buffer> {
    if (!(await this.active())) return readDriveFileContent(graph, `${itemPath}/content`, metadata);
    if (!isLabelCapableFile(metadata.name)) {
      // Nothing reports a label for this type; only a policy that can't be read refuses it.
      const refusal = await this.judge([]);
      if (refusal) this.refuse(itemPath, refusal);
      return readDriveFileContent(graph, `${itemPath}/content`, metadata);
    }
    const reported = await extractDriveItemLabels(graph, itemPath);
    // A blocked label Graph reports stops the read before a byte is pulled.
    const early = await this.judge('labels' in reported ? reported.labels : []);
    if (early) this.refuse(itemPath, early);
    const bytes = await readDriveFileContent(graph, `${itemPath}/content`, metadata);
    const refusal = await this.judgeDriveItem(graph, itemPath, metadata.name, bytes, reported);
    if (refusal) this.refuse(itemPath, refusal);
    return bytes;
  }

  /** Refuse file bytes already in hand (a drive file fetched to attach to mail). */
  async assertDriveBytes(graph: GraphLike, itemPath: string, name: string | undefined, bytes: Buffer): Promise<void> {
    if (!(await this.active())) return;
    const refusal = await this.judgeDriveItem(graph, itemPath, name, bytes);
    if (refusal) this.refuse(itemPath, refusal);
  }

  /**
   * Drop drive items (search hits, folder listings) whose label is blocked or
   * can't be read. Each drop is audited. Folders carry no file label and are
   * kept. `itemPathOf` returns null when the item can't be addressed, which drops
   * a label-capable item rather than letting it through unchecked.
   */
  async filterDriveItems<T extends { id?: string; name?: string; type?: string; folder?: unknown }>(graph: GraphLike, items: T[], itemPathOf: (item: T) => string | null): Promise<T[]> {
    if (items.length === 0 || !(await this.active())) return items;
    const verdicts = await mapLimit(items, CHECK_CONCURRENCY, async (item): Promise<{ refusal: Refusal; resource: string }> => {
      if (item.type === 'folder' || item.folder !== undefined) return { refusal: await this.judge([]), resource: '' };
      const path = itemPathOf(item);
      if (!path) {
        if (!isLabelCapableFile(item.name)) return { refusal: await this.judge([]), resource: '' };
        return { refusal: await this.judge([], 'the file could not be addressed to read its label'), resource: `item:${item.id ?? 'unknown'}` };
      }
      return { refusal: await this.judgeDriveItem(graph, path, item.name), resource: path };
    });
    return items.filter((_item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the filter index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return true;
      this.audit(v.resource, v.refusal);
      return false;
    });
  }

  /**
   * The verdict a read would reach on a listed file whose reported label is not
   * blocked: the label inside its bytes, downloaded under the listing's budget. A
   * download the budget doesn't allow, or that fails, leaves the label unknown and
   * refuses the item.
   */
  private async judgeListedDriveBytes(
    graph: GraphLike,
    budget: ListingInspectionBudget,
    itemPath: string,
    name: string | undefined,
    size: number | undefined,
    reported: { labels: string[] } | { unreadable: string },
  ): Promise<Refusal> {
    if (size !== undefined && size > maxReadFileBytes()) {
      return this.judge([], 'the file is over the read size limit, so the label inside it could not be read');
    }
    const allowance = budget.allow(size);
    if ('refused' in allowance) return this.judge([], `${allowance.refused}, so the label inside the file was not read`);
    let bytes: Buffer;
    try {
      bytes = await readDriveFileContent(graph, `${itemPath}/content`, { name, size }, allowance.limit, budget.signal);
    } catch (err) {
      budget.charge(Math.min(size ?? allowance.limit, allowance.limit));
      const why = budget.signal.aborted
        ? LISTING_OUT_OF_TIME
        : err instanceof FileTooLargeError ? LISTING_FILE_TOO_LARGE : 'the file could not be downloaded';
      return this.judge([], `${why}, so the label inside it could not be read`);
    }
    budget.charge(bytes.length);
    return this.judgeDriveItem(graph, itemPath, name, bytes, reported);
  }

  /**
   * Drop files from a folder listing that a read would refuse: a file's name,
   * size and dates are its metadata, so a listing names only files a read would
   * return. Each label-capable file is judged as readDriveFile judges it, by the
   * label Graph reports and the label inside its bytes, because Graph reports no
   * label for a file labelled before label support was on or while a new label
   * replicates. Folders carry no sensitivity label and pass. Each drop is audited.
   *
   * The whole check runs under one ListingInspectionBudget, whose deadline starts
   * before the first Graph call and is attached to every request. The reported
   * labels are read five files at a time; the downloads run one at a time, so a
   * listing holds one bounded file in memory, pulls a bounded total, and stops by
   * the deadline even if a request or stream stalls. A file the budget can't cover
   * is dropped, not listed unchecked.
   */
  async filterDriveListing<T extends { id?: string; name?: string; type: string; size?: number | null }>(graph: GraphLike, items: T[], itemPathOf: (item: T) => string | null): Promise<T[]> {
    const files = items.filter((it) => it.type === 'file');
    if (files.length === 0 || !(await this.active())) return items;
    type Verdict = { refusal: Refusal; resource: string };
    type Pending = { path: string; reported: { labels: string[] } | { unreadable: string } };
    const budget = new ListingInspectionBudget();
    const first = await mapLimit(files, CHECK_CONCURRENCY, async (item): Promise<Verdict | Pending> => {
      const path = itemPathOf(item);
      if (!path) {
        if (!isLabelCapableFile(item.name)) return { refusal: await this.judge([]), resource: '' };
        return { refusal: await this.judge([], 'the file could not be addressed to read its label'), resource: `item:${item.id ?? 'unknown'}` };
      }
      if (!isLabelCapableFile(item.name)) return { refusal: await this.judge([]), resource: path };
      if (budget.signal.aborted) return { refusal: await this.judge([], `${LISTING_OUT_OF_TIME}, so the file's label was not read`), resource: path };
      const reported = await extractDriveItemLabels(graph, path, budget.signal);
      // A blocked label Graph reports drops the file before a byte is pulled.
      const early = await this.judge('labels' in reported ? reported.labels : []);
      if (early) return { refusal: early, resource: path };
      return { path, reported };
    });
    const verdicts: Verdict[] = [];
    for (let i = 0; i < files.length; i++) {
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into the parallel local arrays
      const v = first[i];
      // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into the parallel local arrays
      const item = files[i];
      if ('resource' in v) {
        verdicts.push(v);
        continue;
      }
      const size = typeof item.size === 'number' ? item.size : undefined;
      verdicts.push({ refusal: await this.judgeListedDriveBytes(graph, budget, v.path, item.name, size, v.reported), resource: v.path });
    }
    const dropped = new Set<T>();
    files.forEach((item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the forEach index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return;
      this.audit(v.resource, v.refusal);
      dropped.add(item);
    });
    return items.filter((it) => !dropped.has(it));
  }

  // ── Mail and calendar ──

  private async judgeOutlookItem(item: { singleValueExtendedProperties?: ExtendedProperty[] }): Promise<Refusal> {
    const { labels, messageClass } = outlookLabelProperties(item);
    const unreadable = labels.length === 0 && isEncryptedMessageClass(messageClass) ? 'encrypted message with no readable label' : undefined;
    return this.judge(labels, unreadable);
  }

  private async fetchOutlookLabels(graph: GraphLike, itemPath: string, signal?: AbortSignal): Promise<{ singleValueExtendedProperties?: ExtendedProperty[] }> {
    const request = withSignal(graph.api(itemPath).select('id').expand(LABEL_PROPERTIES_EXPAND), signal);
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return (await untilAborted(request.get() as Promise<unknown>, signal)) as any;
  }

  /**
   * Refuse a message or event (`itemPath` is its Graph path) whose label is
   * blocked. A failed label read refuses the item, and so does one still pending
   * when `signal` (a listing's deadline) aborts.
   */
  async assertOutlookItem(graph: GraphLike, itemPath: string, signal?: AbortSignal): Promise<void> {
    if (!(await this.active())) return;
    let refusal: Refusal;
    try {
      refusal = await this.judgeOutlookItem(await this.fetchOutlookLabels(graph, itemPath, signal));
    } catch (err) {
      // An item that isn't there is the caller's own error to report.
      if (err instanceof GraphError && err.statusCode === 404) throw err;
      refusal = await this.judge([], signal?.aborted ? LISTING_OUT_OF_TIME : 'Microsoft Graph could not read the item\'s label');
    }
    if (refusal) this.refuse(itemPath, refusal);
  }

  /** Drop messages or events (by id under `collectionPath`, e.g. `/me/messages`) whose label is blocked or unreadable. */
  async filterOutlookItems<T extends { id?: string }>(graph: GraphLike, collectionPath: string, items: T[]): Promise<T[]> {
    if (items.length === 0 || !(await this.active())) return items;
    const verdicts = await mapLimit(items, CHECK_CONCURRENCY, async (item): Promise<{ refusal: Refusal; resource: string }> => {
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
  private async judgeAttachment(attachment: { name?: string; attachmentType: string }, bytes: Buffer): Promise<Refusal> {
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
    const refusal = await this.judgeAttachment(attachment, bytes);
    if (refusal) this.refuse(resource, refusal);
  }

  /**
   * Gate a message's attachment list. A name and a size are metadata of the
   * message, so a message whose label is blocked or unreadable refuses the whole
   * list, as read_message would. Then each attachment that can carry a label of
   * its own (an Office or PDF file, an attached email) is read and dropped when
   * that label is blocked or unreadable, so the list names only what
   * get_attachments would return. Each drop is audited. `messagePath` is the
   * message's Graph path; each attachment is read at `${messagePath}/attachments/{id}`.
   * The reads run one at a time under a ListingInspectionBudget, as for a folder
   * listing, whose deadline covers the parent message's label read too, and an
   * attachment the budget can't cover is dropped.
   */
  async filterAttachments<T extends { id?: string; name?: string; size?: number | null; '@odata.type'?: string }>(graph: GraphLike, messagePath: string, items: T[]): Promise<T[]> {
    if (!(await this.active())) return items;
    const budget = new ListingInspectionBudget();
    await this.assertOutlookItem(graph, messagePath, budget.signal);
    if (items.length === 0) return items;
    const verdicts: Array<{ refusal: Refusal; resource: string }> = [];
    for (const item of items) {
      const type = item['@odata.type'];
      const plainFile = type === '#microsoft.graph.fileAttachment' && !isLabelCapableFile(item.name);
      if (type === '#microsoft.graph.referenceAttachment' || plainFile) {
        verdicts.push({ refusal: await this.judge([]), resource: messagePath });
        continue;
      }
      if (!item.id) {
        verdicts.push({ refusal: await this.judge([], 'the attachment has no id to read its label by'), resource: messagePath });
        continue;
      }
      const path = `${messagePath}/attachments/${item.id}`;
      const size = typeof item.size === 'number' ? item.size : undefined;
      const allowance = budget.allow(size);
      if ('refused' in allowance) {
        verdicts.push({ refusal: await this.judge([], `${allowance.refused}, so the label inside the attachment was not read`), resource: path });
        continue;
      }
      try {
        const { meta, bytes } = await readMailAttachmentBytes(graph, path, allowance.limit, budget.signal);
        budget.charge(bytes?.length ?? 0);
        verdicts.push({ refusal: bytes ? await this.judgeAttachment({ name: meta.name, attachmentType: meta.attachmentType }, bytes) : await this.judge([]), resource: path });
      } catch (err) {
        budget.charge(Math.min(size ?? allowance.limit, allowance.limit));
        const why = budget.signal.aborted
          ? LISTING_OUT_OF_TIME
          : err instanceof AttachmentTooLargeError ? LISTING_FILE_TOO_LARGE : 'Microsoft Graph could not read the attachment';
        verdicts.push({ refusal: await this.judge([], `${why}, so the label inside it could not be read`), resource: path });
      }
    }
    return items.filter((_item, i) => {
      // eslint-disable-next-line security/detect-object-injection -- i is the filter index into the parallel verdicts array
      const v = verdicts[i];
      if (!v.refusal) return true;
      this.audit(v.resource, v.refusal);
      return false;
    });
  }
}
