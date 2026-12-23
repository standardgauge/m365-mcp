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

import { inflateRawSync, inflateSync } from 'node:zlib';

/** What the bytes say about the label. */
export type EmbeddedLabelResult =
  | { kind: 'labels'; labels: string[] }
  | { kind: 'unreadable'; reason: string; labels?: string[] }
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
 * label can't be read is refused. A file of any other type is still checked,
 * by what Graph reports and by its bytes (sniffEmbeddedFileLabels), because a
 * name is only a name: renaming a labelled file must not hide its label.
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

// ── Minimal PDF reader: a tokenizer for the file's objects, enough to decode every stream ──

/** Largest single PDF stream inflated, and the total across one file. */
const MAX_PDF_STREAM_BYTES = 8 * 1024 * 1024;
const MAX_PDF_INFLATE_TOTAL = 32 * 1024 * 1024;
/** Deepest nesting of arrays and dictionaries, and longest reference chain, followed. */
const MAX_PDF_DEPTH = 64;

type PdfValue =
  | { t: 'num'; v: number; int: boolean }
  | { t: 'name'; v: string }
  | { t: 'str' }
  | { t: 'kw'; v: string }
  | { t: 'ref'; key: string }
  | { t: 'arr'; v: PdfValue[] }
  | { t: 'dict'; v: Map<string, PdfValue>; duplicateKey: boolean };

type PdfToken = PdfValue | { t: 'open-dict' } | { t: 'close-dict' } | { t: 'open-arr' } | { t: 'close-arr' };

class PdfSyntaxError extends Error {}

const PDF_WHITESPACE = new Set([0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20]);
const PDF_DELIMITERS = new Set([0x28, 0x29, 0x3c, 0x3e, 0x5b, 0x5d, 0x7b, 0x7d, 0x2f, 0x25]);

/**
 * PDF lexical syntax (ISO 32000-1 §7.2, §7.3): whitespace and comments separate
 * tokens, names decode `#xx`, literal strings nest and escape, and hex strings
 * run to `>`. Strings are skipped, not decoded: only their extent matters here.
 */
class PdfLexer {
  pos = 0;
  private queue: PdfToken[] = [];
  /** A name token `/Encrypt`, wherever it appears. */
  sawEncrypt = false;

  constructor(private readonly b: Buffer) {}

  peek(n = 0): PdfToken | null {
    while (this.queue.length <= n) {
      const tok = this.lex();
      if (!tok) return null;
      this.queue.push(tok);
    }
    return this.queue.at(n) ?? null;
  }

  next(): PdfToken | null {
    const tok = this.peek();
    if (tok) this.queue.shift();
    return tok;
  }

  /** Move to `pos`, dropping lookahead. Only called with nothing queued past a `stream` keyword. */
  seek(pos: number): void {
    this.queue = [];
    this.pos = pos;
  }

  /** The offset just past the token last returned by next(), when nothing is queued. */
  get queued(): number { return this.queue.length; }

  private lex(): PdfToken | null {
    const b = this.b;
    for (;;) {
      while (this.pos < b.length && PDF_WHITESPACE.has(b[this.pos])) this.pos++;
      if (this.pos < b.length && b[this.pos] === 0x25) {
        while (this.pos < b.length && b[this.pos] !== 0x0a && b[this.pos] !== 0x0d) this.pos++;
        continue;
      }
      break;
    }
    if (this.pos >= b.length) return null;
    const c = b[this.pos];
    if (c === 0x28) { this.skipLiteralString(); return { t: 'str' }; }
    if (c === 0x3c) {
      if (b[this.pos + 1] === 0x3c) { this.pos += 2; return { t: 'open-dict' }; }
      const close = b.indexOf(0x3e, this.pos);
      if (close === -1) throw new PdfSyntaxError('unterminated hex string');
      this.pos = close + 1;
      return { t: 'str' };
    }
    if (c === 0x3e) {
      if (b[this.pos + 1] !== 0x3e) throw new PdfSyntaxError('stray >');
      this.pos += 2;
      return { t: 'close-dict' };
    }
    if (c === 0x5b) { this.pos++; return { t: 'open-arr' }; }
    if (c === 0x5d) { this.pos++; return { t: 'close-arr' }; }
    if (c === 0x7b || c === 0x7d || c === 0x29) { this.pos++; return { t: 'kw', v: String.fromCharCode(c) }; }
    if (c === 0x2f) {
      const begin = ++this.pos;
      while (this.pos < b.length && !PDF_WHITESPACE.has(b[this.pos]) && !PDF_DELIMITERS.has(b[this.pos])) this.pos++;
      const name = b.toString('latin1', begin, this.pos)
        .replace(/#([0-9A-Fa-f]{2})/g, (_m, hex: string) => String.fromCharCode(parseInt(hex, 16)));
      if (name === 'Encrypt') this.sawEncrypt = true;
      return { t: 'name', v: name };
    }
    const begin = this.pos;
    while (this.pos < b.length && !PDF_WHITESPACE.has(b[this.pos]) && !PDF_DELIMITERS.has(b[this.pos])) this.pos++;
    const word = b.toString('latin1', begin, this.pos);
    if (/^[+-]?(\d+\.?\d*|\.\d+)$/.test(word)) return { t: 'num', v: Number(word), int: /^[+-]?\d+$/.test(word) };
    return { t: 'kw', v: word };
  }

  private skipLiteralString(): void {
    const b = this.b;
    let depth = 0;
    for (; this.pos < b.length; this.pos++) {
      const c = b[this.pos];
      if (c === 0x5c) { this.pos++; continue; }
      if (c === 0x28) depth++;
      else if (c === 0x29 && --depth === 0) { this.pos++; return; }
    }
    throw new PdfSyntaxError('unterminated string');
  }
}

function isInt(tok: PdfToken | null): tok is { t: 'num'; v: number; int: true } {
  return tok?.t === 'num' && tok.int && tok.v >= 0;
}

/** One value: `n g R` is a reference, `<< >>` and `[ ]` nest. */
function parsePdfValue(lx: PdfLexer, depth = 0): PdfValue {
  if (depth > MAX_PDF_DEPTH) throw new PdfSyntaxError('nested too deeply');
  const tok = lx.next();
  if (!tok) throw new PdfSyntaxError('unexpected end of file');
  if (isInt(tok)) {
    const g = lx.peek(0);
    const r = lx.peek(1);
    if (isInt(g) && r?.t === 'kw' && r.v === 'R') {
      lx.next(); lx.next();
      return { t: 'ref', key: `${tok.v} ${g.v}` };
    }
    return tok;
  }
  if (tok.t === 'open-arr') {
    const v: PdfValue[] = [];
    for (;;) {
      const p = lx.peek();
      if (!p) throw new PdfSyntaxError('unterminated array');
      if (p.t === 'close-arr') { lx.next(); return { t: 'arr', v }; }
      v.push(parsePdfValue(lx, depth + 1));
    }
  }
  if (tok.t === 'open-dict') {
    const v = new Map<string, PdfValue>();
    let duplicateKey = false;
    for (;;) {
      const key = lx.next();
      if (!key) throw new PdfSyntaxError('unterminated dictionary');
      if (key.t === 'close-dict') return { t: 'dict', v, duplicateKey };
      if (key.t !== 'name') throw new PdfSyntaxError('dictionary key is not a name');
      if (v.has(key.v)) duplicateKey = true;
      v.set(key.v, parsePdfValue(lx, depth + 1));
    }
  }
  if (tok.t === 'close-arr' || tok.t === 'close-dict') throw new PdfSyntaxError('unbalanced delimiter');
  return tok;
}

interface PdfStream {
  dict: Extract<PdfValue, { t: 'dict' }>;
  /** Offset of the `stream` keyword, and of the data and the end of the data. */
  keyword: number;
  start: number;
  end: number;
}

interface PdfFile {
  objects: Map<string, PdfValue>;
  streams: PdfStream[];
  encrypted: boolean;
}

const ENDSTREAM = Buffer.from('endstream', 'latin1');

/** Where a stream's data ends: at `/Length` when the bytes there close the stream, else at `endstream`. */
function streamEnd(bytes: Buffer, start: number, length: number | null): { end: number; unconfirmed: boolean } | null {
  if (length !== null && start + length <= bytes.length) {
    let at = start + length;
    while (at < bytes.length && PDF_WHITESPACE.has(bytes.at(at) ?? -1)) at++;
    if (bytes.subarray(at, at + ENDSTREAM.length).equals(ENDSTREAM)) return { end: start + length, unconfirmed: false };
  }
  const stop = bytes.indexOf(ENDSTREAM, start);
  return stop === -1 ? null : { end: stop, unconfirmed: true };
}

/**
 * Every top-level `n g obj ... endobj` in the file, later definitions replacing
 * earlier ones as incremental updates do, and every stream with its extent.
 * Anything between objects (`xref` tables, `trailer` dictionaries) is tokenized
 * the same way, so a string or comment there can't hide where an object starts.
 */
function readPdf(bytes: Buffer): PdfFile {
  const lx = new PdfLexer(bytes);
  const objects = new Map<string, PdfValue>();
  const streams: PdfStream[] = [];
  const pendingLengths: Array<{ stream: PdfStream; ref: string }> = [];
  for (;;) {
    const tok = lx.peek();
    if (!tok) break;
    const g = lx.peek(1);
    const kw = lx.peek(2);
    if (isInt(tok) && isInt(g) && kw?.t === 'kw' && kw.v === 'obj') {
      lx.next(); lx.next(); lx.next();
      const key = `${tok.v} ${g.v}`;
      const value = parsePdfValue(lx);
      objects.set(key, value);
      const after = lx.peek();
      if (value.t === 'dict' && after?.t === 'kw' && after.v === 'stream') {
        if (lx.queued !== 1) throw new PdfSyntaxError('lookahead past stream keyword');
        const keyword = lx.pos - 'stream'.length;
        let start = lx.pos;
        const eol = bytes.at(start);
        if (eol === 0x0d && bytes.at(start + 1) === 0x0a) start += 2;
        else if (eol === 0x0a || eol === 0x0d) start += 1;
        else throw new PdfSyntaxError('stream keyword not followed by an end of line');
        const len = value.v.get('Length');
        const directLength = len && len.t === 'num' && len.int && len.v >= 0 ? len.v : null;
        const ext = streamEnd(bytes, start, directLength);
        if (!ext) throw new PdfSyntaxError('stream with no endstream');
        const stream: PdfStream = { dict: value, keyword, start, end: ext.end };
        streams.push(stream);
        if (len?.t === 'ref') pendingLengths.push({ stream, ref: len.key });
        lx.seek(ext.end);
        const close = lx.next();
        if (close?.t !== 'kw' || close.v !== 'endstream') throw new PdfSyntaxError('stream data not followed by endstream');
      }
      continue;
    }
    parsePdfValue(lx);
  }
  // A `/Length` given by reference is known once every object has been read. A
  // stream whose referenced length closes it at a different place than the
  // `endstream` scan did is ambiguous, and the scan's answer can't be trusted.
  // (A stream cut short at a stray `endstream` in its data is otherwise safe:
  // compressed data then fails to inflate, and plain data is in the raw bytes
  // the clear-text scan reads.)
  for (const { stream, ref } of pendingLengths) {
    const len = objects.get(ref);
    if (!len || len.t !== 'num' || !len.int) continue;
    const ext = streamEnd(bytes, stream.start, len.v);
    if (!ext || ext.unconfirmed) continue;
    let keyword = ext.end;
    while (keyword < bytes.length && PDF_WHITESPACE.has(bytes.at(keyword) ?? -1)) keyword++;
    if (keyword !== stream.end) throw new PdfSyntaxError('stream length disagrees with endstream');
    stream.end = ext.end;
  }
  return { objects, streams, encrypted: lx.sawEncrypt };
}

function resolvePdf(file: PdfFile, value: PdfValue | undefined): PdfValue | undefined {
  for (let guard = 0; value?.t === 'ref'; guard++) {
    if (guard > MAX_PDF_DEPTH) return undefined;
    value = file.objects.get(value.key);
  }
  return value;
}

/** Filters that only image data uses; a stream with one of them holds pixels, not text. */
const IMAGE_FILTERS: ReadonlySet<string> = new Set(['DCTDecode', 'JPXDecode', 'CCITTFaxDecode', 'JBIG2Decode']);

type StreamDecode =
  | { kind: 'filters'; filters: string[]; parms: Array<Extract<PdfValue, { t: 'dict' }> | null> }
  | { kind: 'unknown' };

/** A stream's filters and their parameters, each resolved, or `unknown` if any part can't be. */
function streamDecode(file: PdfFile, dict: Extract<PdfValue, { t: 'dict' }>): StreamDecode {
  if (dict.duplicateKey) return { kind: 'unknown' };
  // An /F key puts the data in an external file.
  if (dict.v.has('F')) return { kind: 'unknown' };
  const asList = (key: string): Array<PdfValue | undefined> | null => {
    if (!dict.v.has(key)) return [];
    const v = resolvePdf(file, dict.v.get(key));
    if (!v) return null;
    if (v.t === 'kw' && v.v === 'null') return [];
    return v.t === 'arr' ? v.v.map((item) => resolvePdf(file, item)) : [v];
  };
  const filterValues = asList('Filter');
  const parmValues = asList('DecodeParms');
  if (!filterValues || !parmValues) return { kind: 'unknown' };
  const filters: string[] = [];
  for (const f of filterValues) {
    if (f?.t !== 'name') return { kind: 'unknown' };
    filters.push(f.v);
  }
  const parms: Array<Extract<PdfValue, { t: 'dict' }> | null> = [];
  for (let i = 0; i < filters.length; i++) {
    const p = parmValues.at(i);
    if (p === undefined && i >= parmValues.length) { parms.push(null); continue; }
    if (p?.t === 'kw' && p.v === 'null') { parms.push(null); continue; }
    if (p?.t !== 'dict' || p.duplicateKey) return { kind: 'unknown' };
    parms.push(p);
  }
  if (parmValues.length > filters.length) return { kind: 'unknown' };
  return { kind: 'filters', filters, parms };
}

/** An integer parameter of a decode-parameters dictionary, its default when absent. */
function intParam(file: PdfFile, parms: Extract<PdfValue, { t: 'dict' }> | null, key: string, fallback: number): number | null {
  if (!parms?.v.has(key)) return fallback;
  const v = resolvePdf(file, parms.v.get(key));
  return v?.t === 'num' && v.int && v.v >= 0 ? v.v : null;
}

/** Undo a PNG predictor (ISO 32000-1 §7.4.4.4). Returns null on a malformed row. */
function unpredictPng(data: Buffer, colors: number, bits: number, columns: number): Buffer | null {
  const bpp = Math.max(1, Math.ceil((colors * bits) / 8));
  const rowLen = Math.ceil((colors * bits * columns) / 8);
  if (rowLen <= 0 || data.length % (rowLen + 1) !== 0) return null;
  const rows = data.length / (rowLen + 1);
  const out = Buffer.alloc(rows * rowLen);
  for (let r = 0; r < rows; r++) {
    const type = data[r * (rowLen + 1)];
    const src = r * (rowLen + 1) + 1;
    const dst = r * rowLen;
    for (let i = 0; i < rowLen; i++) {
      const left = i >= bpp ? out[dst + i - bpp] : 0;
      const up = r > 0 ? out[dst - rowLen + i] : 0;
      const upLeft = r > 0 && i >= bpp ? out[dst - rowLen + i - bpp] : 0;
      let pred: number;
      if (type === 0) pred = 0;
      else if (type === 1) pred = left;
      else if (type === 2) pred = up;
      else if (type === 3) pred = (left + up) >> 1;
      else if (type === 4) {
        const p = left + up - upLeft;
        const pa = Math.abs(p - left); const pb = Math.abs(p - up); const pc = Math.abs(p - upLeft);
        pred = pa <= pb && pa <= pc ? left : pb <= pc ? up : upLeft;
      } else return null;
      out[dst + i] = (data[src + i] + pred) & 0xff;
    }
  }
  return out;
}

/**
 * Every PDF stream's decoded text, and how many streams couldn't be decoded.
 *
 * The streams are found by tokenizing the file (readPdf), not by matching
 * dictionary spellings, and every stream is decoded whatever its `/Type`: a
 * label reader follows the catalog's `/Metadata` reference to whichever stream
 * it names, so no stream is ruled out by what its dictionary claims to be. The
 * one exception is a stream whose only filters are image codecs: decoding it
 * yields pixels, so there is no text in it for any reader to find.
 *
 * Only no filter and `/FlateDecode` (optionally with a PNG predictor) are
 * decoded. Every other stream, including one whose filter or parameters can't
 * be resolved, is counted as undecodable so the caller can fail closed.
 */
function pdfStreamTexts(file: PdfFile, bytes: Buffer): { texts: string[]; undecodable: number } {
  const texts: string[] = [];
  let undecodable = 0;
  let inflated = 0;
  for (const s of file.streams) {
    const decode = streamDecode(file, s.dict);
    if (decode.kind === 'unknown') { undecodable++; continue; }
    if (decode.filters.length > 0 && decode.filters.every((f) => IMAGE_FILTERS.has(f))) continue;
    let data: Buffer = bytes.subarray(s.start, s.end);
    let ok = true;
    for (let i = 0; i < decode.filters.length && ok; i++) {
      if (decode.filters.at(i) !== 'FlateDecode' || inflated >= MAX_PDF_INFLATE_TOTAL) { ok = false; break; }
      try {
        data = inflateSync(data, { maxOutputLength: MAX_PDF_STREAM_BYTES });
      } catch {
        ok = false;
        break;
      }
      inflated += data.length;
      const parms = decode.parms.at(i) ?? null;
      const predictor = intParam(file, parms, 'Predictor', 1);
      if (predictor === null) { ok = false; break; }
      if (predictor === 1) continue;
      if (predictor < 10) { ok = false; break; }
      const colors = intParam(file, parms, 'Colors', 1);
      const bits = intParam(file, parms, 'BitsPerComponent', 8);
      const columns = intParam(file, parms, 'Columns', 1);
      const out = colors && bits && columns ? unpredictPng(data, colors, bits, columns) : null;
      if (!out) { ok = false; break; }
      data = out;
    }
    if (ok) texts.push(data.toString('latin1'));
    else undecodable++;
  }
  return { texts, undecodable };
}

/**
 * Whether every `stream` keyword in the raw bytes is one readPdf parsed or sits
 * inside a stream's data. One that isn't is a stream the tokenizer didn't see,
 * so the file's structure can't be trusted to show every stream.
 */
function everyStreamKeywordAccounted(text: string, file: PdfFile): boolean {
  const known = new Set(file.streams.map((s) => s.keyword));
  const sorted = [...file.streams].sort((a, b) => a.start - b.start);
  for (const m of text.matchAll(/(?<![A-Za-z0-9])stream(?=\r|\n)/g)) {
    const at = m.index ?? 0;
    if (known.has(at)) continue;
    if (sorted.some((s) => at >= s.start && at < s.end)) continue;
    return false;
  }
  return true;
}

/**
 * How far into a file a PDF header may sit. PDF readers accept junk ahead of
 * `%PDF` in the first kilobyte, so the parser does, and so does the format
 * sniffer: a preamble must not make a labelled PDF read as plain bytes.
 */
export const PDF_HEADER_WINDOW = 1024;

/** True when `%PDF` opens within the first PDF_HEADER_WINDOW bytes, the one rule the parser and the sniffer share. */
function hasPdfHeader(bytes: Buffer): boolean {
  return bytes.subarray(0, PDF_HEADER_WINDOW).indexOf('%PDF', 0, 'latin1') !== -1;
}

function pdfLabels(bytes: Buffer): EmbeddedLabelResult {
  if (!hasPdfHeader(bytes)) return { kind: 'unreadable', reason: 'not a readable PDF' };
  const text = bytes.toString('latin1');
  const named = decodePdfNames(text);
  const clearLabels = labelsFromPdfText(named);
  let file: PdfFile;
  try {
    file = readPdf(bytes);
  } catch (err) {
    return { kind: 'unreadable', reason: `PDF structure could not be read (${err instanceof Error ? err.message : 'unknown error'})`, labels: clearLabels };
  }
  const streams = pdfStreamTexts(file, bytes);
  const labels = unique([...clearLabels, ...streams.texts.map(decodePdfNames).flatMap(labelsFromPdfText)]);
  // A label found doesn't prove there is no other: an encrypted PDF, a stream that
  // couldn't be decoded, or a stream the tokenizer didn't see can still hide one.
  // So any of those makes the result unreadable, carrying the labels found so the
  // gate can still name a blocked one.
  if (file.encrypted || /\/Encrypt\b/.test(named)) return { kind: 'unreadable', reason: 'encrypted PDF', labels };
  if (streams.undecodable > 0) return { kind: 'unreadable', reason: 'PDF stream could not be decoded', labels };
  if (!everyStreamKeywordAccounted(text, file)) return { kind: 'unreadable', reason: 'PDF structure could not be read (unparsed stream)', labels };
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

  // The FAT's own sectors: 109 in the header, the rest in a DIFAT chain. A FAT
  // sector maps sectorSize / 4 sectors, so a file of sectorCount sectors needs no
  // more than this many; a DIFAT that lists more, or lists one twice, is crafted
  // to make the table below copy the same bytes over and over, and is
  // refused before anything is copied. That keeps the FAT near 1/128 of the file.
  // One sector of slack covers a writer that left the file's last free sectors off.
  const maxFatSectors = Math.ceil(sectorCount / (sectorSize / 4)) + 1;
  const fatSectors: number[] = [];
  const seenFat = new Set<number>();
  const addFatSector = (s: number) => {
    if (s === OLE_FREE) return;
    if (s >= sectorCount) throw new OleReadError('sector out of range');
    if (seenFat.has(s)) throw new OleReadError('FAT sector listed twice');
    if (fatSectors.length >= maxFatSectors) throw new OleReadError('more FAT sectors than the file can need');
    seenFat.add(s);
    fatSectors.push(s);
  };
  for (let i = 0; i < 109; i++) addFatSector(buf.readUInt32LE(0x4c + i * 4));
  let difat = buf.readUInt32LE(0x44);
  for (let guard = 0; difat !== OLE_END_OF_CHAIN && difat !== OLE_FREE; guard++) {
    if (guard > sectorCount) throw new OleReadError('DIFAT loop');
    const sec = sectorAt(difat);
    const per = sectorSize / 4 - 1;
    for (let i = 0; i < per; i++) addFatSector(sec.readUInt32LE(i * 4));
    difat = sec.readUInt32LE(per * 4);
  }
  const fat = Buffer.concat(fatSectors.map(sectorAt));
  type Table = (n: number) => number;
  const fatNext: Table = (n) => {
    if (n * 4 + 4 > fat.length) throw new OleReadError('chain out of range');
    return fat.readUInt32LE(n * 4);
  };
  // The sector numbers of a chain, without copying a byte. A chain that comes back
  // to a sector it already visited is a loop, refused at once, so no chain is
  // longer than the sectors that exist and no sector is read twice.
  const chainSectors = (next: Table, start: number, limit: number): number[] => {
    const out: number[] = [];
    const seen = new Set<number>();
    for (let s = start; s !== OLE_END_OF_CHAIN; s = next(s)) {
      if (s === OLE_FREE || seen.has(s)) throw new OleReadError('broken sector chain');
      if (out.length >= limit) throw new OleReadError('stream too large');
      seen.add(s);
      out.push(s);
    }
    return out;
  };

  const dir = Buffer.concat(chainSectors(fatNext, buf.readUInt32LE(0x30), (16 * 1024 * 1024) / sectorSize).map(sectorAt));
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
  // The mini stream holds every small stream in the file, and it and its FAT can
  // be most of a large file. Both are read in place through their sector lists,
  // never copied whole.
  const inPlace = (sectors: number[], at: number, len: number): Buffer => {
    const host = sectors.at(Math.floor(at / sectorSize));
    if (host === undefined) throw new OleReadError('mini sector out of range');
    const sec = sectorAt(host);
    const off = at % sectorSize;
    if (off + len > sec.length) throw new OleReadError('mini sector out of range');
    return sec.subarray(off, off + len);
  };
  let mini: { next: Table; sectors: number[] } | undefined;
  const miniTables = () => {
    if (!mini) {
      const fatList = chainSectors(fatNext, buf.readUInt32LE(0x3c), sectorCount);
      mini = { next: (n) => inPlace(fatList, n * 4, 4).readUInt32LE(0), sectors: chainSectors(fatNext, root.start, sectorCount) };
    }
    return mini;
  };
  return {
    entries,
    stream(entry) {
      if (entry.size > MAX_OLE_STREAM_BYTES) throw new OleReadError(`${entry.name} is too large`);
      if (entry.size === 0) return Buffer.alloc(0);
      let parts: Buffer[];
      if (entry.size < cutoff) {
        const m = miniTables();
        parts = chainSectors(m.next, entry.start, Math.ceil(MAX_OLE_STREAM_BYTES / 64) + 1).map((n) => inPlace(m.sectors, n * 64, 64));
      } else {
        parts = chainSectors(fatNext, entry.start, Math.ceil(MAX_OLE_STREAM_BYTES / sectorSize) + 1).map(sectorAt);
      }
      return Buffer.concat(parts).subarray(0, entry.size);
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

/** True when a zip's directory names an Open XML package part list, the mark of an Office file. */
function isOpenXmlPackage(bytes: Buffer): boolean {
  try {
    return zipEntries(bytes).some((e) => e.name.toLowerCase() === '[content_types].xml');
  } catch {
    return false;
  }
}

/**
 * The labels in bytes whose name says nothing, judged by what they are: a
 * compound file (legacy Office, or an encrypted Open XML file), an Open XML
 * package, or a PDF. A labelled document renamed to `.zip` or `.bin`, or saved
 * with no extension, keeps its label in its bytes, and is read here. Bytes of
 * any other kind are `not-applicable`. A plain zip archive is not an Office
 * package and isn't judged, so an ordinary archive is not refused for having no
 * label.
 */
export function sniffEmbeddedFileLabels(bytes: Buffer): EmbeddedLabelResult {
  if (bytes.subarray(0, 8).equals(OLE_MAGIC)) return legacyOfficeLabels(bytes);
  if (bytes.length >= 4 && bytes.readUInt32LE(0) === ZIP_LOCAL && isOpenXmlPackage(bytes)) return ooxmlLabels(bytes);
  if (hasPdfHeader(bytes)) return pdfLabels(bytes);
  return { kind: 'not-applicable' };
}

/**
 * True when the first bytes of a file open one of the formats that can carry a
 * label (a compound file, a zip, a PDF), whatever the file is called. The first
 * PDF_HEADER_WINDOW bytes are enough to decide, because a PDF header may sit
 * anywhere in them. A plain zip archive answers true here; only its full bytes
 * tell it apart from an Office package.
 */
export function startsLikeLabelCapableFormat(head: Buffer): boolean {
  if (head.subarray(0, 8).equals(OLE_MAGIC)) return true;
  if (head.length >= 4 && head.readUInt32LE(0) === ZIP_LOCAL) return true;
  return hasPdfHeader(head);
}

/**
 * The labels a file carries in its own bytes. A label-capable name decides the
 * format; any other name (or none) is judged by what the bytes are, so renaming
 * a labelled file doesn't hide its label.
 */
export function readEmbeddedFileLabels(name: string | undefined | null, bytes: Buffer): EmbeddedLabelResult {
  const ext = fileExtension(name);
  if (OOXML_EXTENSIONS.has(ext)) return ooxmlLabels(bytes);
  if (ext === 'pdf') return pdfLabels(bytes);
  if (ext === 'mp4' || !isLabelCapableFile(name)) return sniffEmbeddedFileLabels(bytes);
  // A legacy Office type, or one Graph labels that this reader has no format
  // for (.ppsxm): judged by what the bytes are.
  if (bytes.subarray(0, 8).equals(OLE_MAGIC)) return legacyOfficeLabels(bytes);
  if (bytes.length >= 4 && bytes.readUInt32LE(0) === ZIP_LOCAL) return ooxmlLabels(bytes);
  // Word also saves RTF and HTML as .doc, and Excel 4 sheets are plain BIFF;
  // none of them carries a label Office writes. Graph's report still decides.
  return { kind: 'not-applicable' };
}
