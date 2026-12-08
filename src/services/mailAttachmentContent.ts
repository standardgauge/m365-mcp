/**
 * Read one email attachment's content for the MCP `get_attachments` tool and the
 * REST `GET /api/mail/messages/{messageId}/attachments?attachmentId=` route.
 *
 * Graph returns three attachment shapes from `GET .../attachments/{id}`:
 *   - `#microsoft.graph.fileAttachment` carries the bytes inline as `contentBytes`.
 *   - `#microsoft.graph.itemAttachment` (an email, event or contact attached to an
 *     email, e.g. a forwarded thread) carries NO `contentBytes`. Its content is only
 *     reachable through `GET .../attachments/{id}/$value`, which returns the item's
 *     raw MIME (`message/rfc822` for an attached email).
 *   - `#microsoft.graph.referenceAttachment` is a link to a cloud file and has no
 *     content to return.
 *
 * Before both call sites read `contentBytes` unconditionally, so an attached
 * email came back as metadata only and the forwarded thread was unreadable. Both
 * call sites now go through this one helper so the HTTP and MCP paths cannot drift.
 */

import type { Client } from '@microsoft/microsoft-graph-client';
import { chunksUntil, untilAborted, withSignal } from './deadline.js';

type GraphLike = Pick<Client, 'api'>;

const TEXT_MIME_PREFIXES = ['text/', 'application/json', 'application/xml', 'application/javascript', 'application/csv', 'application/vnd.ms-excel', 'message/rfc822'];

export function isTextMime(mimeType: string): boolean {
  return TEXT_MIME_PREFIXES.some((prefix) => mimeType.startsWith(prefix));
}

export type AttachmentKind = 'file' | 'item' | 'reference';

export interface MailAttachmentContent {
  id: string;
  name: string;
  contentType: string;
  size: number;
  attachmentType: AttachmentKind;
  content?: string;
  encoding?: 'utf-8' | 'base64';
}

function kindOf(odataType: unknown): AttachmentKind {
  if (odataType === '#microsoft.graph.itemAttachment') return 'item';
  if (odataType === '#microsoft.graph.referenceAttachment') return 'reference';
  return 'file';
}

const strictUtf8 = new TextDecoder('utf-8', { fatal: true });

/**
 * Encode bytes for the JSON response: text MIME types come back as a UTF-8 string
 * when the bytes are valid UTF-8, everything else (and text that is not valid
 * UTF-8, e.g. an 8-bit latin-1 MIME body) as base64 so no byte is lost.
 */
function encodeContent(bytes: Buffer, mime: string): { content: string; encoding: 'utf-8' | 'base64' } {
  if (isTextMime(mime)) {
    try {
      return { content: strictUtf8.decode(bytes), encoding: 'utf-8' };
    } catch {
      // fall through to base64
    }
  }
  return { content: bytes.toString('base64'), encoding: 'base64' };
}

/** An attachment over the byte limit a caller passed to readMailAttachmentBytes. */
export class AttachmentTooLargeError extends Error {
  constructor(readonly limit: number) {
    super(`The attachment is over the ${limit}-byte limit for this read`);
    this.name = 'AttachmentTooLargeError';
  }
}

async function readStream(stream: AsyncIterable<unknown>, limit: number, signal?: AbortSignal): Promise<Buffer> {
  const chunks: Buffer[] = [];
  let total = 0;
  // Throwing out of for-await calls the iterator's return(), which destroys the stream.
  for await (const chunk of chunksUntil(stream, signal)) {
    const buf = Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk as Uint8Array);
    total += buf.length;
    if (total > limit) throw new AttachmentTooLargeError(limit);
    chunks.push(buf);
  }
  return Buffer.concat(chunks);
}

/** One attachment's metadata and raw bytes, before they are encoded for a response. */
export interface MailAttachmentBytes {
  meta: { id: string; name: string; size: number; attachmentType: AttachmentKind };
  contentType: string;
  /** Null for a reference attachment, which has no content. */
  bytes: Buffer | null;
}

/**
 * Fetch one attachment's raw bytes: a file attachment's `contentBytes`, an
 * attached item's raw MIME from `/$value`, nothing for a reference attachment.
 * Used by readMailAttachment and by the sensitivity label check on attachment
 * lists, which needs the bytes but never returns them, and passes a `limit` and a
 * deadline `signal`. Over the limit throws AttachmentTooLargeError: an attached
 * item's MIME stream stops as soon as it crosses it, and a file attachment, whose
 * bytes arrive inline in one response, is refused once they are decoded.
 */
export async function readMailAttachmentBytes(graph: GraphLike, attachmentPath: string, limit = Infinity, signal?: AbortSignal): Promise<MailAttachmentBytes> {
  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  const att: any = await untilAborted(withSignal(graph.api(attachmentPath), signal).get() as Promise<unknown>, signal);
  const attachmentType = kindOf(att['@odata.type']);
  const meta = { id: att.id, name: att.name, size: att.size, attachmentType };

  if (attachmentType === 'reference') {
    return { meta, contentType: att.contentType ?? 'application/octet-stream', bytes: null };
  }
  if (attachmentType === 'item') {
    // An attached Outlook item has no contentBytes; its raw MIME is served at /$value.
    const valueRequest = withSignal(graph.api(`${attachmentPath}/$value`), signal);
    const stream = (await untilAborted(valueRequest.getStream() as Promise<unknown>, signal)) as AsyncIterable<unknown>;
    const bytes = await readStream(stream, limit, signal);
    return { meta, contentType: att.contentType ?? 'message/rfc822', bytes };
  }
  const bytes = Buffer.from(att.contentBytes ?? '', 'base64');
  if (bytes.length > limit) throw new AttachmentTooLargeError(limit);
  return { meta, contentType: att.contentType ?? 'application/octet-stream', bytes };
}

/**
 * Called with an attachment's raw bytes before they are encoded for the response.
 * Throwing refuses the attachment; the sensitivity label gate uses it.
 */
export type AttachmentInspector = (
  attachment: { name?: string; attachmentType: AttachmentKind; contentType: string },
  bytes: Buffer,
) => Promise<void>;

/**
 * Fetch one attachment and its content. `attachmentPath` is the Graph path to the
 * attachment resource, e.g. `/me/messages/{messageId}/attachments/{attachmentId}`.
 * The caller is responsible for the deny-list check on the parent message.
 */
export async function readMailAttachment(graph: GraphLike, attachmentPath: string, inspect?: AttachmentInspector): Promise<MailAttachmentContent> {
  const { meta, contentType, bytes } = await readMailAttachmentBytes(graph, attachmentPath);
  if (!bytes) return { ...meta, contentType };
  if (inspect) await inspect({ name: meta.name, attachmentType: meta.attachmentType, contentType }, bytes);
  return { ...meta, contentType, ...encodeContent(bytes, contentType) };
}
