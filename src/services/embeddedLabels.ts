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
 *   - Legacy Word, Excel, PowerPoint and Visio files (compound files) carry the
 *     same keys as custom properties in `\x05DocumentSummaryInformation`.
 *   - PDF carries the same `MSIP_Label_<id>_Enabled` keys in its XMP metadata or
 *     its document information dictionary, often inside a compressed stream.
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
  'vsdx', 'vsdm', 'vssx', 'vssm', 'vstx', 'vstm',
]);

/** Legacy binary Office formats: compound (OLE) files with the label in their property streams. */
const LEGACY_OFFICE_EXTENSIONS: ReadonlySet<string> = new Set([
  'doc', 'dot', 'xls', 'xlt', 'xla', 'xlc', 'xlm', 'xlw', 'ppt', 'pot', 'pps', 'ppa', 'vsd', 'vss', 'vst',
]);

/**
 * Every file type Microsoft documents SharePoint and OneDrive extracting and
 * displaying an uploaded file's label from, copied from
 * https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files#supported-file-types
 * ("Uploading a labeled Office document, and then extracting and displaying
 * that sensitivity label"), plus PDF and MP4, which take a label in SharePoint
 * too. This list decides which files are checked through Graph. It is kept
 * apart from the extensions the embedded reader below understands, so a type
 * Graph labels is checked whether or not its bytes can be parsed here.
 */
export const GRAPH_LABEL_EXTENSIONS: ReadonlySet<string> = new Set([
  // Word
  'doc', 'docx', 'docm', 'dot', 'dotx', 'dotm',
  // Excel
  'xls', 'xlt', 'xla', 'xlc', 'xlm', 'xlw', 'xlsx', 'xltx', 'xlsm', 'xltm', 'xlam', 'xlsb',
  // PowerPoint
  'ppt', 'pot', 'pps', 'ppa', 'pptx', 'ppsx', 'ppsxm', 'potx', 'ppam', 'pptm', 'potm', 'ppsm',
  'pdf', 'mp4',
]);

/**
 * File types that can carry a sensitivity label: everything Graph labels
 * (GRAPH_LABEL_EXTENSIONS), and the Office and Visio types whose bytes carry a
 * label Office wrote. Every one of these is checked through Graph, and one whose
 * label can't be read is refused. Any other file type is not checked, because
 * nothing in Microsoft 365 reports a label for it.
 */
export function isLabelCapableFile(name: string | undefined | null): boolean {
  const ext = fileExtension(name);
  return GRAPH_LABEL_EXTENSIONS.has(ext) || OOXML_EXTENSIONS.has(ext) || LEGACY_OFFICE_EXTENSIONS.has(ext);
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

/**
 * Label ids in a PDF's XMP metadata or information dictionary. Pass text whose
 * names have been decoded (decodePdfNames).
 *
 * A label is counted when its `_Enabled` key is present, unless the value right
 * after it reads `false`. The value can be written many ways in a PDF (a literal
 * or hex string, UTF-16, an indirect object), and refusing a file whose label
 * was switched off is the fail-closed side of a spelling this reader doesn't
 * decode.
 */
export function labelsFromPdfText(text: string): string[] {
  // <pdfx:MSIP_Label_<id>_Enabled>true<...>, pdfx:MSIP_Label_<id>_Enabled="true", /MSIP_Label_<id>_Enabled (true).
  const re = new RegExp(`MSIP_Label_(${GUID})_Enabled`, 'gi');
  const out: string[] = [];
  for (const m of text.matchAll(re)) {
    const after = text.slice((m.index ?? 0) + m[0].length, (m.index ?? 0) + m[0].length + 16);
    if (!/^[\s>=("]*false/i.test(after)) out.push(m[1]);
  }
  return unique(out);
}

/**
 * PDF names with `#xx` escapes decoded (`/M#65tadata` is `/Metadata`), so a
 * name can be matched on its plain spelling.
 */
export function decodePdfNames(text: string): string {
  return text.replace(/\/[^\s/<>[\]()%{}]*#[0-9A-Fa-f]{2}[^\s/<>[\]()%{}]*/g, (name) =>
    name.replace(/#([0-9A-Fa-f]{2})/g, (_m, hex: string) => String.fromCharCode(parseInt(hex, 16))));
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

/** Largest single PDF stream inflated, and the total across one file. */
const MAX_PDF_STREAM_BYTES = 8 * 1024 * 1024;
const MAX_PDF_INFLATE_TOTAL = 32 * 1024 * 1024;

/** The dictionary text that opens at the `<<` matching the `>>` ending at `end`. */
function dictBefore(text: string, end: number): string | null {
  let depth = 0;
  for (let i = end - 2; i >= 0 && end - i < 16384; i--) {
    if (text.startsWith('>>', i)) { depth++; i--; continue; }
    if (text.startsWith('<<', i)) {
      depth--;
      if (depth === 0) return text.slice(i, end);
      i--;
    }
  }
  return null;
}

/**
 * Text from the PDF streams that can hold a label: XMP metadata streams and
 * object streams (which can hold the information dictionary), and any stream
 * whose type is an indirect reference, since its type is unknown here.
 *
 * Only an encoding this reader positively recognises is decoded: no `/Filter`,
 * or a direct `/FlateDecode` with no predictor, which is what Office, Acrobat
 * and the MIP SDK write. Every other candidate stream (another filter, a filter
 * chain, a `/Filter` or `/DecodeParms` given by reference, a stream with no end
 * or no readable dictionary) is counted as undecodable so the caller can fail
 * closed, rather than being read as plain text.
 */
function pdfStreamTexts(text: string, bytes: Buffer): { texts: string[]; undecodable: number } {
  const texts: string[] = [];
  let undecodable = 0;
  let inflated = 0;
  const re = />>\s*stream(\r\n|\n|\r)/g;
  for (const m of text.matchAll(re)) {
    const close = (m.index ?? 0) + 2;
    const raw = dictBefore(text, close);
    if (!raw) { undecodable++; continue; }
    const dict = decodePdfNames(raw);
    const candidate = /\/Type\s*\/(Metadata|ObjStm)\b/.test(dict) || /\/Subtype\s*\/XML\b/.test(dict)
      || /\/(Type|Subtype)\s+\d+\s+\d+\s+R\b/.test(dict);
    if (!candidate) continue;
    const start = (m.index ?? 0) + m[0].length;
    const stop = text.indexOf('endstream', start);
    if (stop === -1) { undecodable++; continue; }
    const data = bytes.subarray(start, stop);
    const encoding = pdfStreamEncoding(dict);
    if (encoding === 'plain') { texts.push(data.toString('latin1')); continue; }
    if (encoding === 'unknown' || inflated >= MAX_PDF_INFLATE_TOTAL) { undecodable++; continue; }
    try {
      const out = inflateSync(data, { maxOutputLength: MAX_PDF_STREAM_BYTES, finishFlush: zlibConstants.Z_SYNC_FLUSH });
      inflated += out.length;
      texts.push(out.toString('latin1'));
    } catch {
      undecodable++;
    }
  }
  return { texts, undecodable };
}

/**
 * How a stream dictionary says its data is encoded, when that is established
 * from the dictionary alone. Anything else is `unknown`.
 */
function pdfStreamEncoding(dict: string): 'plain' | 'flate' | 'unknown' {
  // The dictionary's own keys: nested dictionaries (`/DecodeParms << ... >>`)
  // removed innermost first. One that can't be removed leaves its keys in,
  // which can only make the answer `unknown`.
  let top = dict.slice(2, -2);
  for (let guard = 0; guard < 32 && /<<[^<>]*>>/.test(top); guard++) top = top.replace(/<<[^<>]*>>/g, ' ');
  if (/\/DecodeParms\s+\d+\s+\d+\s+R\b/.test(top)) return 'unknown';
  const predictor = /\/Predictor\s+(\d+)/.exec(dict);
  if (predictor && Number(predictor[1]) > 1) return 'unknown';
  if (/\/Predictor\s+\d+\s+\d+\s+R\b/.test(dict)) return 'unknown';
  // An /F key puts the data in an external file.
  if (/\/F(Filter|DecodeParms)?\b/.test(top)) return 'unknown';
  const filters = [...top.matchAll(/\/Filter\b/g)];
  if (filters.length === 0) return 'plain';
  if (filters.length > 1) return 'unknown';
  const value = /\/Filter\s*(\/[A-Za-z0-9]+|\[\s*\/[A-Za-z0-9]+\s*\])\s*(?=[/>]|$)/.exec(top);
  if (!value) return 'unknown';
  return value[1].replace(/[[\]\s]/g, '') === '/FlateDecode' ? 'flate' : 'unknown';
}

function pdfLabels(bytes: Buffer): EmbeddedLabelResult {
  if (bytes.subarray(0, 1024).indexOf('%PDF') === -1) return { kind: 'unreadable', reason: 'not a readable PDF' };
  const text = bytes.toString('latin1');
  const streams = pdfStreamTexts(text, bytes);
  const named = decodePdfNames(text);
  const labels = unique([named, ...streams.texts.map(decodePdfNames)].flatMap(labelsFromPdfText));
  // With a label found the label decides. With none, an encrypted PDF or a
  // metadata stream that couldn't be decoded can still hide one.
  if (labels.length === 0 && /\/Encrypt\b/.test(named)) return { kind: 'unreadable', reason: 'encrypted PDF' };
  if (labels.length === 0 && streams.undecodable > 0) return { kind: 'unreadable', reason: 'PDF metadata stream could not be decoded' };
  return { kind: 'labels', labels };
}

// ── Minimal compound file (OLE) reader: enough to find the property streams of a legacy Office file ──

const OLE_END_OF_CHAIN = 0xfffffffe;
const OLE_FREE = 0xffffffff;
/** Largest property stream read. The real streams are a few kilobytes. */
const MAX_OLE_STREAM_BYTES = 2 * 1024 * 1024;

class OleReadError extends Error {}

interface OleEntry { name: string; type: number; start: number; size: number }

interface OleFile { entries: OleEntry[]; stream(entry: OleEntry): Buffer }

function readOle(buf: Buffer): OleFile {
  if (buf.length < 512) throw new OleReadError('truncated compound file');
  const sectorShift = buf.readUInt16LE(0x1e);
  const miniShift = buf.readUInt16LE(0x20);
  if ((sectorShift !== 9 && sectorShift !== 12) || miniShift !== 6) throw new OleReadError('unsupported compound file sector size');
  const sectorSize = 1 << sectorShift;
  const sectorCount = Math.floor((buf.length - sectorSize) / sectorSize) + 1;
  const sectorAt = (n: number): Buffer => {
    if (n >= sectorCount) throw new OleReadError('sector out of range');
    const at = (n + 1) * sectorSize;
    return buf.subarray(at, Math.min(at + sectorSize, buf.length));
  };

  // The FAT's own sectors: 109 in the header, the rest in a DIFAT chain.
  const fatSectors: number[] = [];
  for (let i = 0; i < 109; i++) {
    const s = buf.readUInt32LE(0x4c + i * 4);
    if (s !== OLE_FREE) fatSectors.push(s);
  }
  let difat = buf.readUInt32LE(0x44);
  for (let guard = 0; difat !== OLE_END_OF_CHAIN && difat !== OLE_FREE; guard++) {
    if (guard > sectorCount) throw new OleReadError('DIFAT loop');
    const sec = sectorAt(difat);
    const per = sectorSize / 4 - 1;
    for (let i = 0; i < per; i++) {
      const s = sec.readUInt32LE(i * 4);
      if (s !== OLE_FREE) fatSectors.push(s);
    }
    difat = sec.readUInt32LE(per * 4);
  }
  const fat = Buffer.concat(fatSectors.map(sectorAt));
  const next = (table: Buffer, n: number): number => {
    if (n * 4 + 4 > table.length) throw new OleReadError('chain out of range');
    return table.readUInt32LE(n * 4);
  };
  const chain = (table: Buffer, start: number, read: (n: number) => Buffer, limit: number): Buffer => {
    const parts: Buffer[] = [];
    let total = 0;
    for (let s = start, guard = 0; s !== OLE_END_OF_CHAIN; s = next(table, s), guard++) {
      if (s === OLE_FREE || guard > table.length / 4) throw new OleReadError('broken sector chain');
      const part = read(s);
      parts.push(part);
      total += part.length;
      if (total > limit) throw new OleReadError('stream too large');
    }
    return Buffer.concat(parts);
  };

  const dir = chain(fat, buf.readUInt32LE(0x30), sectorAt, 16 * 1024 * 1024);
  const entries: OleEntry[] = [];
  for (let at = 0; at + 128 <= dir.length; at += 128) {
    const type = dir[at + 0x42];
    if (type === 0) continue;
    const nameLen = Math.min(dir.readUInt16LE(at + 0x40), 64);
    entries.push({
      name: dir.toString('utf16le', at, at + Math.max(0, nameLen - 2)),
      type,
      start: dir.readUInt32LE(at + 0x74),
      size: dir.readUInt32LE(at + 0x78),
    });
  }
  const root = entries.find((e) => e.type === 5);
  if (!root) throw new OleReadError('no root entry');
  const cutoff = buf.readUInt32LE(0x38);
  let mini: { fat: Buffer; data: Buffer } | undefined;
  const miniTables = () => {
    mini ??= {
      fat: chain(fat, buf.readUInt32LE(0x3c), sectorAt, 64 * 1024 * 1024),
      data: chain(fat, root.start, sectorAt, 64 * 1024 * 1024),
    };
    return mini;
  };
  return {
    entries,
    stream(entry) {
      if (entry.size > MAX_OLE_STREAM_BYTES) throw new OleReadError(`${entry.name} is too large`);
      if (entry.size === 0) return Buffer.alloc(0);
      const data = entry.size < cutoff
        ? (() => {
          const m = miniTables();
          return chain(m.fat, entry.start, (n) => {
            const at = n * 64;
            if (at + 64 > m.data.length) throw new OleReadError('mini sector out of range');
            return m.data.subarray(at, at + 64);
          }, MAX_OLE_STREAM_BYTES + 64);
        })()
        : chain(fat, entry.start, sectorAt, MAX_OLE_STREAM_BYTES + sectorSize);
      return data.subarray(0, entry.size);
    },
  };
}

/**
 * Label ids named in a legacy Office file's custom properties. Office writes the
 * label as user-defined properties `MSIP_Label_<id>_Enabled` and friends in the
 * `\x05DocumentSummaryInformation` stream, with the names as codepage or UTF-16
 * strings. A label is counted when its `_Enabled` property is present at all,
 * whatever its value: refusing a file whose label was switched off is the
 * fail-closed side of a property-set value this reader doesn't decode.
 */
function labelsFromPropertyStream(stream: Buffer): string[] {
  const re = new RegExp(`MSIP_Label_(${GUID})_Enabled`, 'gi');
  return unique([
    ...[...stream.toString('latin1').matchAll(re)].map((m) => m[1]),
    ...[...stream.toString('utf16le').matchAll(re)].map((m) => m[1]),
    // A UTF-16 name that starts on an odd byte offset.
    ...[...stream.subarray(1).toString('utf16le').matchAll(re)].map((m) => m[1]),
  ]);
}

function legacyOfficeLabels(bytes: Buffer): EmbeddedLabelResult {
  let ole: OleFile;
  try {
    ole = readOle(bytes);
  } catch (err) {
    return { kind: 'unreadable', reason: `Office file could not be read (${err instanceof Error ? err.message : 'unknown error'})` };
  }
  const names = new Set(ole.entries.map((e) => e.name.toLowerCase()));
  // An Open XML file saved encrypted, under a legacy extension.
  if (names.has('encryptedpackage')) return { kind: 'unreadable', reason: 'encrypted or password-protected Office file' };
  const labels: string[] = [];
  try {
    for (const entry of ole.entries) {
      if (entry.type === 2 && entry.name.toLowerCase() === '\u0005documentsummaryinformation') labels.push(...labelsFromPropertyStream(ole.stream(entry)));
    }
  } catch (err) {
    return { kind: 'unreadable', reason: `Office file properties could not be read (${err instanceof Error ? err.message : 'unknown error'})` };
  }
  // Rights Management protection on a legacy file lives in \x06DataSpaces; its
  // properties may be readable, but with no label in them the label is unknown.
  if (labels.length === 0 && names.has('\u0006dataspaces')) return { kind: 'unreadable', reason: 'protected Office file with no readable label' };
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
  if (ext === 'mp4' || !isLabelCapableFile(name)) return { kind: 'not-applicable' };
  // A legacy Office type, or one Graph labels that this reader has no format
  // for (.ppsxm): judged by what the bytes are.
  if (bytes.subarray(0, 8).equals(OLE_MAGIC)) return legacyOfficeLabels(bytes);
  if (bytes.length >= 4 && bytes.readUInt32LE(0) === ZIP_LOCAL) return ooxmlLabels(bytes);
  // Word also saves RTF and HTML as .doc, and Excel 4 sheets are plain BIFF;
  // none of them carries a label Office writes. Graph's report still decides.
  return { kind: 'not-applicable' };
}
