/**
 * Text out of Word, PowerPoint and Excel Open XML packages.
 *
 * Runs inside the extraction child process, on parts read through the bounded
 * zip reader (zip.ts) and scanned by the DTD-refusing XML scanner (xml.ts).
 *
 * Only parts inside the package are read. A relationship whose TargetMode is
 * External (a linked image, an attached template, an external data connection,
 * a linked OLE object) is never followed, and an internal target that resolves
 * outside the package root is ignored, so nothing here opens a file, a URL or a
 * network connection. Macros, embedded objects, comments, headers, footers and
 * speaker notes are not read.
 */

import { ZipArchive, ZipError } from './zip.js';
import { XmlError, attr, localName, prefixedAttr, xmlEvents } from './xml.js';

/** Collects output up to a character cap and records whether anything was cut. */
export class TextSink {
  private parts: string[] = [];
  private length = 0;
  truncated = false;

  constructor(private readonly maxChars: number) {}

  get full(): boolean {
    return this.truncated;
  }

  push(text: string): void {
    if (this.truncated || !text) return;
    const room = this.maxChars - this.length;
    if (text.length > room) {
      this.parts.push(text.slice(0, room));
      this.length = this.maxChars;
      this.truncated = true;
      return;
    }
    this.parts.push(text);
    this.length += text.length;
  }

  text(): string {
    return this.parts.join('');
  }
}

export class OfficeError extends Error {
  constructor(message: string, readonly code: 'malformed' | 'limits' | 'encrypted' | 'unsupported') {
    super(message);
    this.name = 'OfficeError';
  }
}

const REL_OFFICE_DOCUMENT = '/officeDocument';

interface Relationship {
  type: string;
  target: string;
}

function partText(zip: ZipArchive, name: string): string | undefined {
  const bytes = zip.read(name);
  return bytes?.toString('utf8');
}

/** The directory a part lives in: `ppt/slides/slide1.xml` -> `ppt/slides`. */
function partDir(part: string): string {
  const slash = part.lastIndexOf('/');
  return slash === -1 ? '' : part.slice(0, slash);
}

/** The rels part for a part: `ppt/presentation.xml` -> `ppt/_rels/presentation.xml.rels`. */
function relsPartFor(part: string): string {
  const dir = partDir(part);
  const base = part.slice(dir ? dir.length + 1 : 0);
  return `${dir ? `${dir}/` : ''}_rels/${base}.rels`;
}

/**
 * Resolve a relationship target against the source part's directory, inside the
 * package. Returns null for a target that climbs out of the package root.
 */
export function resolveTarget(sourceDir: string, target: string): string | null {
  const segments = target.startsWith('/') ? [] : sourceDir.split('/').filter(Boolean);
  for (const seg of target.split('/')) {
    if (seg === '' || seg === '.') continue;
    if (seg === '..') {
      if (!segments.length) return null;
      segments.pop();
    } else {
      segments.push(seg);
    }
  }
  return segments.join('/');
}

/** Internal relationships of `part`, by id. External ones are dropped here and never seen again. */
function relationships(zip: ZipArchive, part: string): Map<string, Relationship> {
  const out = new Map<string, Relationship>();
  const xml = partText(zip, relsPartFor(part));
  if (xml === undefined) return out;
  for (const ev of xmlEvents(xml)) {
    if (ev.type !== 'open' || localName(ev.name) !== 'Relationship') continue;
    if ((attr(ev.tag, 'TargetMode') ?? '').toLowerCase() === 'external') continue;
    const id = attr(ev.tag, 'Id');
    const type = attr(ev.tag, 'Type') ?? '';
    const rawTarget = attr(ev.tag, 'Target');
    if (!id || !rawTarget) continue;
    const target = resolveTarget(partDir(part), rawTarget);
    if (target) out.set(id, { type, target });
  }
  return out;
}

/** The package's main part, from the root relationships, or `fallback` when they don't name one. */
function mainPart(zip: ZipArchive, fallback: string): string {
  for (const rel of relationships(zip, '').values()) {
    if (rel.type.endsWith(REL_OFFICE_DOCUMENT) && zip.has(rel.target)) return rel.target;
  }
  if (zip.has(fallback)) return fallback;
  throw new OfficeError('the package has no main document part', 'malformed');
}

/**
 * Paragraph text from a WordprocessingML or DrawingML part. `t` elements carry
 * the text; a paragraph end, `br` and `cr` are line breaks and `tab` inside a run
 * is a tab. `mc:Fallback` is skipped because it repeats its `mc:Choice` (a text
 * box written twice, once for old readers). Deleted text and field codes live
 * in `delText` and `instrText`, which are not `t`, so they are left out.
 */
function paragraphText(xml: string, sink: TextSink): void {
  let inText = 0;
  let inRun = 0;
  let skip = 0;
  for (const ev of xmlEvents(xml)) {
    if (sink.full) return;
    if (ev.type === 'text') {
      if (inText > 0 && skip === 0) sink.push(ev.text);
      continue;
    }
    const name = localName(ev.name);
    if (ev.type === 'open') {
      if (name === 'Fallback' && !ev.selfClosing) skip++;
      if (skip > 0) continue;
      if (name === 't' && !ev.selfClosing) inText++;
      else if (name === 'r' && !ev.selfClosing) inRun++;
      else if (name === 'br' || name === 'cr' || (name === 'p' && ev.selfClosing)) sink.push('\n');
      // A tab inside a run is text; a `tab` in paragraph properties is a tab stop.
      else if (name === 'tab' && inRun > 0) sink.push('\t');
      continue;
    }
    if (name === 'Fallback') {
      if (skip > 0) skip--;
      continue;
    }
    if (skip > 0) continue;
    if (name === 't' && inText > 0) inText--;
    else if (name === 'r' && inRun > 0) inRun--;
    else if (name === 'p') sink.push('\n');
  }
}

function docxText(zip: ZipArchive, sink: TextSink): number {
  const main = mainPart(zip, 'word/document.xml');
  paragraphText(partText(zip, main) ?? '', sink);
  return 1;
}

function pptxText(zip: ZipArchive, sink: TextSink): number {
  const main = mainPart(zip, 'ppt/presentation.xml');
  const rels = relationships(zip, main);
  const slides: string[] = [];
  // Presentation order is the sldIdLst, which can differ from the part names after a reorder.
  for (const ev of xmlEvents(partText(zip, main) ?? '')) {
    if (ev.type !== 'open' || localName(ev.name) !== 'sldId') continue;
    const id = prefixedAttr(ev.tag, 'id');
    const rel = id ? rels.get(id) : undefined;
    if (rel && zip.has(rel.target)) slides.push(rel.target);
  }
  slides.forEach((slide, i) => {
    if (sink.full) return;
    sink.push(`${i === 0 ? '' : '\n'}--- Slide ${i + 1} ---\n`);
    paragraphText(partText(zip, slide) ?? '', sink);
  });
  return slides.length;
}

/** Shared strings: each `si` is the concatenation of its `t` elements, phonetic runs (`rPh`) excluded. */
function sharedStrings(xml: string): string[] {
  const out: string[] = [];
  let current: string | null = null;
  let inText = 0;
  let inPhonetic = 0;
  for (const ev of xmlEvents(xml)) {
    if (ev.type === 'text') {
      if (current !== null && inText > 0 && inPhonetic === 0) current += ev.text;
      continue;
    }
    const name = localName(ev.name);
    if (ev.type === 'open') {
      if (name === 'si') {
        if (ev.selfClosing) out.push('');
        else current = '';
      } else if (!ev.selfClosing && name === 't') inText++;
      else if (!ev.selfClosing && name === 'rPh') inPhonetic++;
      continue;
    }
    if (name === 'si' && current !== null) {
      out.push(current);
      current = null;
    } else if (name === 't' && inText > 0) inText--;
    else if (name === 'rPh' && inPhonetic > 0) inPhonetic--;
  }
  return out;
}

/** Zero-based column from a cell reference: `C7` -> 2. */
function columnOf(ref: string | undefined): number | null {
  const m = /^([A-Z]{1,3})[0-9]+$/.exec(ref ?? '');
  if (!m) return null;
  let col = 0;
  for (const ch of m[1]) col = col * 26 + (ch.charCodeAt(0) - 64);
  return col - 1;
}

/** Empty columns between two cells are kept as tabs, up to this many, so a far-off cell can't fill the output with tabs. */
const MAX_COLUMN_GAP = 64;

function sheetText(xml: string, strings: readonly string[], sink: TextSink): void {
  let cells: Array<{ col: number; value: string }> = [];
  let cellType = '';
  let cellCol: number | null = null;
  let value = '';
  let inValue = 0;
  let inInline = 0;
  let inInlineText = 0;
  for (const ev of xmlEvents(xml)) {
    if (sink.full) return;
    if (ev.type === 'text') {
      if (inValue > 0 || (inInline > 0 && inInlineText > 0)) value += ev.text;
      continue;
    }
    const name = localName(ev.name);
    if (ev.type === 'open') {
      if (ev.selfClosing) continue;
      if (name === 'row') cells = [];
      else if (name === 'c') {
        cellType = attr(ev.tag, 't') ?? 'n';
        cellCol = columnOf(attr(ev.tag, 'r'));
        value = '';
      } else if (name === 'v') inValue++;
      else if (name === 'is') inInline++;
      else if (name === 't' && inInline > 0) inInlineText++;
      continue;
    }
    if (name === 'v' && inValue > 0) inValue--;
    else if (name === 't' && inInlineText > 0) inInlineText--;
    else if (name === 'is' && inInline > 0) inInline--;
    else if (name === 'c') {
      let text = value;
      if (cellType === 's') {
        const index = Number.parseInt(value, 10);
        text = Number.isInteger(index) && index >= 0 && index < strings.length ? strings.at(index) ?? '' : '';
      } else if (cellType === 'b') {
        text = value === '1' ? 'TRUE' : 'FALSE';
      }
      const col = cellCol ?? (cells.length ? cells[cells.length - 1].col + 1 : 0);
      if (text !== '') cells.push({ col, value: text });
    } else if (name === 'row') {
      if (!cells.length) continue;
      let line = '';
      let at = cells[0].col;
      cells.forEach((cell, i) => {
        if (i > 0) line += '\t'.repeat(Math.min(Math.max(cell.col - at, 1), MAX_COLUMN_GAP));
        line += cell.value.replace(/[\t\r\n]+/g, ' ');
        at = cell.col;
      });
      sink.push(`${line}\n`);
      cells = [];
    }
  }
}

function xlsxText(zip: ZipArchive, sink: TextSink): number {
  const main = mainPart(zip, 'xl/workbook.xml');
  const rels = relationships(zip, main);
  let strings: string[] = [];
  for (const rel of rels.values()) {
    if (rel.type.endsWith('/sharedStrings')) {
      strings = sharedStrings(partText(zip, rel.target) ?? '');
      break;
    }
  }
  const sheets: Array<{ name: string; part: string }> = [];
  for (const ev of xmlEvents(partText(zip, main) ?? '')) {
    if (ev.type !== 'open' || localName(ev.name) !== 'sheet') continue;
    const id = prefixedAttr(ev.tag, 'id');
    const rel = id ? rels.get(id) : undefined;
    // Chart sheets and dialog sheets have no cells.
    if (rel && rel.type.endsWith('/worksheet') && zip.has(rel.target)) sheets.push({ name: attr(ev.tag, 'name') ?? '', part: rel.target });
  }
  sheets.forEach((sheet, i) => {
    if (sink.full) return;
    sink.push(`${i === 0 ? '' : '\n'}--- Sheet: ${sheet.name} ---\n`);
    sheetText(partText(zip, sheet.part) ?? '', strings, sink);
  });
  return sheets.length;
}

export type OfficeFormat = 'docx' | 'pptx' | 'xlsx';

/**
 * Extract text from an Open XML package. Returns the number of units read
 * (1 for a document, slides for a presentation, worksheets for a workbook).
 * Throws OfficeError with a stable code; the message names the structural
 * problem, never the content.
 */
export function officeText(bytes: Buffer, format: OfficeFormat, sink: TextSink, limits: { maxEntries: number; maxEntryBytes: number; maxTotalBytes: number }): number {
  try {
    const zip = ZipArchive.open(bytes, limits);
    if (format === 'docx') return docxText(zip, sink);
    if (format === 'pptx') return pptxText(zip, sink);
    return xlsxText(zip, sink);
  } catch (err) {
    if (err instanceof OfficeError) throw err;
    if (err instanceof ZipError) throw new OfficeError(err.message, err.code);
    if (err instanceof XmlError) throw new OfficeError(`a package part is not well-formed XML: ${err.message}`, 'malformed');
    throw err;
  }
}
