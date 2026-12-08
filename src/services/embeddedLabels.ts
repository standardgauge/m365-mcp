/**
 * Read the sensitivity label a file or message carries inside its own bytes.
 *
 * Graph reports a drive item's label (extractSensitivityLabels), but nothing
 * reports the label of an email attachment, and SharePoint reports no label for
 * a file it could not process (a label applied before the tenant enabled label
 * support, or a tenant without it). Office and Exchange also write the label into
 * the item itself, so the label gate (sensitivityLabels.ts) reads it here too:
 *
 *   - Word, Excel and PowerPoint (Open XML) carry `MSIP_Label_<id>_Enabled` in
 *     `docProps/custom.xml`, and newer Office writes `docMetadata/LabelInfo.xml`.
 *   - PDF carries the same `MSIP_Label_<id>_Enabled` keys in its XMP metadata or
 *     its document information dictionary. Either can sit inside a compressed
 *     stream (a Flate-encoded metadata stream, or an object stream holding the
 *     information dictionary), so every stream that could hold them is decoded.
 *   - Mail and calendar items carry them in the `msip_labels` header, which an
 *     attached email keeps in its MIME.
 *
 * A file of a type that can carry a label but whose label can't be read is
 * reported as unreadable, so the gate can refuse it. An encrypted Open XML file
 * is an OLE compound file, not a zip, and is the common case.
 */

import { constants as zlibConstants, inflateRawSync, inflateSync } from 'node:zlib';

/** What the bytes say about the label. */
export type EmbeddedLabelResult =
  | { kind: 'labels'; labels: string[] }
  | { kind: 'unreadable'; reason: string }
  | { kind: 'not-applicable' };

const OOXML_EXTENSIONS: ReadonlySet<string> = new Set([
  'docx', 'docm', 'dotx', 'dotm',
  'xlsx', 'xlsm', 'xlsb', 'xltx', 'xltm', 'xlam',
  'pptx', 'pptm', 'potx', 'potm', 'ppsx', 'ppsm', 'ppam',
]);

/**
 * File types SharePoint and OneDrive label and report a label for: Open XML Office
 * files and PDF. A label-capable file whose label can't be read is refused; any
 * other file type is not checked, because nothing in Microsoft 365 reports a label
 * for it.
 */
export function isLabelCapableFile(name: string | undefined | null): boolean {
  const ext = fileExtension(name);
  return ext === 'pdf' || OOXML_EXTENSIONS.has(ext);
}

export function fileExtension(name: string | undefined | null): string {
  if (!name) return '';
  const dot = name.lastIndexOf('.');
  return dot === -1 ? '' : name.slice(dot + 1).toLowerCase();
}

const GUID = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}';

function unique(ids: string[]): string[] {
  return [...new Set(ids.map((id) => id.toLowerCase()))];
}

/**
 * Label ids marked enabled in an `msip_labels` header value or anywhere in a
 * MIME message, e.g. `MSIP_Label_<id>_Enabled=True; MSIP_Label_<id>_SiteId=...`.
 */
export function labelsFromMsipText(text: string): string[] {
  const re = new RegExp(`MSIP_Label_(${GUID})_Enabled\\s*=\\s*"?true`, 'gi');
  return unique([...text.matchAll(re)].map((m) => m[1]));
}

/** Label ids enabled in an Open XML `docProps/custom.xml` part. */
export function labelsFromCustomXml(xml: string): string[] {
  const re = new RegExp(`name="MSIP_Label_(${GUID})_Enabled"[^>]*>\\s*<vt:lpwstr>\\s*true\\s*</vt:lpwstr>`, 'gi');
  return unique([...xml.matchAll(re)].map((m) => m[1]));
}

/** Label ids in a `docMetadata/LabelInfo.xml` part (`<clbl:label id="{...}" enabled="1" .../>`). */
export function labelsFromLabelInfoXml(xml: string): string[] {
  const out: string[] = [];
  for (const tag of xml.matchAll(/<[\w:]*label\b[^>]*>/gi)) {
    const id = new RegExp(`\\bid="\\{?(${GUID})\\}?"`, 'i').exec(tag[0]);
    const enabled = /\benabled="(1|true)"/i.exec(tag[0]);
    if (id && enabled) out.push(id[1]);
  }
  return unique(out);
}

/** Label ids in a PDF's XMP metadata or information dictionary. */
export function labelsFromPdfText(text: string): string[] {
  // <pdfx:MSIP_Label_<id>_Enabled>true<...>, pdfx:MSIP_Label_<id>_Enabled="true", /MSIP_Label_<id>_Enabled (true),
  // or the information dictionary's hex string form /MSIP_Label_<id>_Enabled <74727565>.
  // The value is read from the characters after the key rather than in one pattern.
  // UTF-16 text (an XMP packet may be UTF-16, an information dictionary string may
  // be UTF-16BE) is read with its zero bytes dropped.
  const plain = text.includes('\0') ? text.replace(/\0/g, '') : text;
  const re = new RegExp(`MSIP_Label_(${GUID})_Enabled`, 'gi');
  const out: string[] = [];
  for (const m of plain.matchAll(re)) {
    const after = plain.slice((m.index ?? 0) + m[0].length, (m.index ?? 0) + m[0].length + 24);
    if (/^[\s>=("'\xfe\xff]*true/i.test(after) || /^\s*<\s*(?:feff)?(?:00)?74(?:00)?72(?:00)?75(?:00)?65/i.test(after)) out.push(m[1]);
  }
  return unique(out);
}

// ── Minimal zip reader: enough to find two small parts in an Open XML package ──

const ZIP_LOCAL = 0x04034b50;
const ZIP_CENTRAL = 0x02014b50;
const ZIP_EOCD = 0x06054b50;
/** Largest label part inflated. The real parts are a few kilobytes. */
const MAX_PART_BYTES = 2 * 1024 * 1024;

interface ZipEntry { name: string; method: number; compressedSize: number; size: number; localOffset: number }

class ZipReadError extends Error {}

function zipEntries(buf: Buffer): ZipEntry[] {
  const floor = Math.max(0, buf.length - (0xffff + 22));
  let eocd = -1;
  for (let i = buf.length - 22; i >= floor; i--) {
    if (buf.readUInt32LE(i) === ZIP_EOCD) { eocd = i; break; }
  }
  if (eocd === -1) throw new ZipReadError('no zip directory');
  const count = buf.readUInt16LE(eocd + 10);
  let pos = buf.readUInt32LE(eocd + 16);
  if (pos === 0xffffffff || count === 0xffff) throw new ZipReadError('zip64 package');
  const entries: ZipEntry[] = [];
  for (let n = 0; n < count; n++) {
    if (pos + 46 > buf.length || buf.readUInt32LE(pos) !== ZIP_CENTRAL) throw new ZipReadError('bad zip directory entry');
    const nameLen = buf.readUInt16LE(pos + 28);
    const extraLen = buf.readUInt16LE(pos + 30);
    const commentLen = buf.readUInt16LE(pos + 32);
    entries.push({
      method: buf.readUInt16LE(pos + 10),
      compressedSize: buf.readUInt32LE(pos + 20),
      size: buf.readUInt32LE(pos + 24),
      localOffset: buf.readUInt32LE(pos + 42),
      name: buf.toString('utf8', pos + 46, pos + 46 + nameLen),
    });
    pos += 46 + nameLen + extraLen + commentLen;
  }
  return entries;
}

function zipPart(buf: Buffer, entry: ZipEntry): string {
  if (entry.size > MAX_PART_BYTES) throw new ZipReadError(`${entry.name} is too large`);
  const at = entry.localOffset;
  if (at + 30 > buf.length || buf.readUInt32LE(at) !== ZIP_LOCAL) throw new ZipReadError('bad zip local header');
  const start = at + 30 + buf.readUInt16LE(at + 26) + buf.readUInt16LE(at + 28);
  const data = buf.subarray(start, start + entry.compressedSize);
  if (entry.method === 0) return data.toString('utf8');
  if (entry.method === 8) return inflateRawSync(data, { maxOutputLength: MAX_PART_BYTES }).toString('utf8');
  throw new ZipReadError(`unsupported compression in ${entry.name}`);
}

const OLE_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

function ooxmlLabels(bytes: Buffer): EmbeddedLabelResult {
  if (bytes.subarray(0, 8).equals(OLE_MAGIC)) {
    return { kind: 'unreadable', reason: 'encrypted or password-protected Office file' };
  }
  if (bytes.length < 4 || bytes.readUInt32LE(0) !== ZIP_LOCAL) {
    return { kind: 'unreadable', reason: 'not a readable Office package' };
  }
  try {
    const labels: string[] = [];
    for (const entry of zipEntries(bytes)) {
      const name = entry.name.toLowerCase();
      if (name === 'docprops/custom.xml') labels.push(...labelsFromCustomXml(zipPart(bytes, entry)));
      else if (name === 'docmetadata/labelinfo.xml') labels.push(...labelsFromLabelInfoXml(zipPart(bytes, entry)));
    }
    return { kind: 'labels', labels: unique(labels) };
  } catch (err) {
    return { kind: 'unreadable', reason: `Office package could not be read (${err instanceof Error ? err.message : 'unknown error'})` };
  }
}

// ── PDF: the raw bytes plus every stream that could hold label metadata ──
//
// A label is metadata, so it is in the XMP packet (a /Metadata stream) or the
// information dictionary, and either can be compressed: a Flate-encoded XMP
// stream, or an object stream (/Type /ObjStm, PDF 1.5) holding the information
// dictionary. So the raw bytes are scanned and then every stream is decoded and
// scanned too. A stream that can't be decoded, an encoding this reader doesn't
// implement, or a file whose streams can't all be located makes the label
// unreadable: no label found is only proof of no label when every place a label
// can live was read.

/** Largest single stream decoded. */
const MAX_PDF_STREAM_BYTES = 32 * 1024 * 1024;
/** Most decoded output read from one PDF before giving up on it. */
const MAX_PDF_DECODED_BYTES = 256 * 1024 * 1024;
/** Longest stream dictionary looked for. Real ones are a few hundred bytes. */
const MAX_PDF_DICT_CHARS = 64 * 1024;

/** Filters whose output is image data, which carries no metadata. */
const IMAGE_FILTERS: ReadonlySet<string> = new Set(['DCTDecode', 'DCT', 'JPXDecode', 'CCITTFaxDecode', 'CCF', 'JBIG2Decode']);

class PdfReadError extends Error {}

/** The dictionary text starting at `start` (which must be `<<`), or null if it isn't one. */
function pdfDictAt(text: string, start: number): { dict: string; end: number } | null {
  if (!text.startsWith('<<', start)) return null;
  let depth = 0;
  const limit = Math.min(text.length, start + MAX_PDF_DICT_CHARS);
  for (let i = start; i < limit; i++) {
    const c = text.charAt(i);
    if (c === '(') {
      // Literal string: balanced parentheses, backslash escapes.
      let nest = 1;
      for (i++; i < limit && nest > 0; i++) {
        if (text.charAt(i) === '\\') i++;
        else if (text.charAt(i) === '(') nest++;
        else if (text.charAt(i) === ')') nest--;
      }
      i--;
    } else if (c === '%') {
      while (i < limit && text.charAt(i) !== '\n' && text.charAt(i) !== '\r') i++;
    } else if (c === '<' && text.charAt(i + 1) === '<') {
      depth++; i++;
    } else if (c === '<') {
      const close = text.indexOf('>', i);
      if (close === -1 || close >= limit) return null;
      i = close;
    } else if (c === '>' && text.charAt(i + 1) === '>') {
      depth--; i++;
      if (depth === 0) return { dict: text.slice(start, i + 1), end: i + 1 };
    }
  }
  return null;
}

function skipPdfWhitespace(text: string, at: number): number {
  let i = at;
  while (i < text.length && /[\0\t\n\f\r ]/.test(text.charAt(i))) i++;
  return i;
}

/** The filter names a stream dictionary declares, in decode order. */
function pdfFilters(dict: string): string[] {
  const m = /\/Filter\s*(\[[^\]]*\]|\/[^\s/<>[\]()]+|\d+\s+\d+\s+R)/.exec(dict);
  if (!m) return [];
  if (/R$/.test(m[1])) throw new PdfReadError('indirect stream filter');
  return [...m[1].matchAll(/\/([^\s/<>[\]()]+)/g)].map((f) => f[1]);
}

function asciiHexDecode(data: Buffer): Buffer {
  const text = data.toString('latin1');
  const end = text.indexOf('>');
  const hex = (end === -1 ? text : text.slice(0, end)).replace(/[\0\t\n\f\r ]/g, '');
  if (/[^0-9a-f]/i.test(hex)) throw new PdfReadError('bad ASCIIHex data');
  return Buffer.from(hex.length % 2 ? `${hex}0` : hex, 'hex');
}

function ascii85Decode(data: Buffer): Buffer {
  let text = data.toString('latin1').replace(/[\0\t\n\f\r ]/g, '');
  if (text.startsWith('<~')) text = text.slice(2);
  const end = text.indexOf('~>');
  if (end !== -1) text = text.slice(0, end);
  const out: number[] = [];
  let group: number[] = [];
  const flush = (n: number): void => {
    let v = 0;
    for (const d of group) v = v * 85 + d;
    const bytes = [(v >>> 24) & 0xff, (v >>> 16) & 0xff, (v >>> 8) & 0xff, v & 0xff];
    out.push(...bytes.slice(0, n));
  };
  for (const ch of text) {
    if (ch === 'z' && group.length === 0) { out.push(0, 0, 0, 0); continue; }
    const d = ch.charCodeAt(0) - 33;
    if (d < 0 || d > 84) throw new PdfReadError('bad ASCII85 data');
    group.push(d);
    if (group.length === 5) { flush(4); group = []; }
  }
  if (group.length === 1) throw new PdfReadError('bad ASCII85 data');
  if (group.length > 0) {
    const n = group.length - 1;
    while (group.length < 5) group.push(84);
    flush(n);
  }
  return Buffer.from(out);
}

function runLengthDecode(data: Buffer): Buffer {
  const out: Buffer[] = [];
  for (let i = 0; i < data.length;) {
    const len = data.readUInt8(i++);
    if (len === 128) break;
    if (len < 128) { out.push(data.subarray(i, i + len + 1)); i += len + 1; }
    else { out.push(Buffer.alloc(257 - len, i < data.length ? data.readUInt8(i) : 0)); i++; }
  }
  return Buffer.concat(out);
}

/** One stream's data with its filters applied, or null when it holds image data. */
function decodePdfStream(dict: string, data: Buffer): Buffer | null {
  if (/\/Subtype\s*\/Image\b/.test(dict)) return null;
  const filters = pdfFilters(dict);
  if (filters.some((f) => IMAGE_FILTERS.has(f))) return null;
  const predictor = /\/Predictor\s+(\d+)/.exec(dict);
  if (predictor && Number(predictor[1]) > 1) {
    // A predictor reorders the decoded bytes, so text in them can't be scanned.
    // Cross-reference streams always use one and hold only offsets.
    if (/\/Type\s*\/XRef\b/.test(dict)) return null;
    throw new PdfReadError('stream uses a predictor');
  }
  let out = data;
  for (const filter of filters) {
    switch (filter) {
      case 'FlateDecode': case 'Fl':
        out = inflateSync(out, { maxOutputLength: MAX_PDF_STREAM_BYTES, finishFlush: zlibConstants.Z_SYNC_FLUSH });
        break;
      case 'ASCIIHexDecode': case 'AHx': out = asciiHexDecode(out); break;
      case 'ASCII85Decode': case 'A85': out = ascii85Decode(out); break;
      case 'RunLengthDecode': case 'RL': out = runLengthDecode(out); break;
      default: throw new PdfReadError(`unsupported stream filter ${filter.slice(0, 32)}`);
    }
  }
  return out;
}

/** Every stream's dictionary and raw data, in file order. Throws if any `endstream` is left unaccounted for. */
function pdfStreams(text: string, bytes: Buffer): Array<{ dict: string; data: Buffer }> {
  const streams: Array<{ dict: string; data: Buffer }> = [];
  const claimed: Array<[number, number]> = [];
  const objRe = /\d+\s+\d+\s+obj\b/g;
  for (let m = objRe.exec(text); m; m = objRe.exec(text)) {
    const found = pdfDictAt(text, skipPdfWhitespace(text, m.index + m[0].length));
    if (!found) continue;
    const kw = skipPdfWhitespace(text, found.end);
    if (!text.startsWith('stream', kw)) continue;
    let start = kw + 6;
    if (text.charAt(start) === '\r') start++;
    if (text.charAt(start) === '\n') start++;
    // Trust a direct /Length when `endstream` follows it; otherwise (an indirect
    // length, or one that is wrong) take the data up to the next `endstream`.
    let end = -1;
    const length = /\/Length\s+(\d+)(?!\s+\d+\s+R)/.exec(found.dict);
    if (length) {
      const candidate = start + Number(length[1]);
      if (text.startsWith('endstream', skipPdfWhitespace(text, candidate))) end = candidate;
    }
    if (end === -1) {
      const at = text.indexOf('endstream', start);
      if (at === -1) throw new PdfReadError('stream with no end');
      end = at;
      while (end > start && (text.charAt(end - 1) === '\n' || text.charAt(end - 1) === '\r')) end--;
    }
    const after = text.indexOf('endstream', end);
    streams.push({ dict: found.dict, data: bytes.subarray(start, end) });
    claimed.push([start, after + 9]);
    objRe.lastIndex = after + 9;
  }
  // Every `endstream` outside a stream's own data must close a stream found above.
  // One that doesn't means a stream this reader failed to locate.
  let c = 0;
  for (let at = text.indexOf('endstream'); at !== -1; at = text.indexOf('endstream', at + 9)) {
    while ((claimed.at(c)?.[1] ?? Infinity) <= at) c++;
    const range = claimed.at(c);
    if (!range || at < range[0]) throw new PdfReadError('a stream could not be located');
  }
  return streams;
}

function pdfLabels(bytes: Buffer): EmbeddedLabelResult {
  if (bytes.subarray(0, 1024).indexOf('%PDF') === -1) return { kind: 'unreadable', reason: 'not a readable PDF' };
  const text = bytes.toString('latin1');
  // An encrypted PDF's strings and streams are ciphertext, so a label in them
  // can't be told apart from no label, even when another label is in clear text.
  if (/\/Encrypt(?=[\s/<[\d])/.test(text)) return { kind: 'unreadable', reason: 'encrypted PDF' };
  const labels = labelsFromPdfText(text);
  try {
    let budget = MAX_PDF_DECODED_BYTES;
    for (const stream of pdfStreams(text, bytes)) {
      const decoded = decodePdfStream(stream.dict, stream.data);
      if (!decoded || decoded === stream.data) continue;
      budget -= decoded.length;
      if (budget < 0) throw new PdfReadError('too much compressed data');
      labels.push(...labelsFromPdfText(decoded.toString('latin1')));
    }
  } catch (err) {
    return { kind: 'unreadable', reason: `PDF streams could not be read (${err instanceof Error ? err.message : 'unknown error'})` };
  }
  return { kind: 'labels', labels: unique(labels) };
}

/**
 * The labels a file carries in its own bytes, judged by its name's extension.
 * Types that can't carry a label are `not-applicable`.
 */
export function readEmbeddedFileLabels(name: string | undefined | null, bytes: Buffer): EmbeddedLabelResult {
  const ext = fileExtension(name);
  if (OOXML_EXTENSIONS.has(ext)) return ooxmlLabels(bytes);
  if (ext === 'pdf') return pdfLabels(bytes);
  return { kind: 'not-applicable' };
}
