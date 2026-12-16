/**
 * Text out of a PDF, through Mozilla's pdf.js (`pdfjs-dist`, legacy Node build).
 *
 * Runs inside the extraction child process. pdf.js is the reader here rather
 * than a hand-written one because PDF is too large a format to parse correctly
 * by hand: fonts, CMaps, encodings, object streams and broken cross-reference
 * tables all decide what text a page holds.
 *
 * The options close everything pdf.js could reach beyond the bytes it is given:
 * no font faces, no system fonts, no XFA, no WebAssembly decoders, no fetch, no
 * scripting. CMaps and the standard font metrics are read from pdf.js's own
 * package directory, which is the only filesystem path the child may read. The
 * 6.x line contains no `eval` or `new Function`, and the child also runs with
 * code generation from strings disallowed.
 */

import type { TextSink } from './office.js';

/** The slice of the pdf.js API this module uses. */
interface PdfTextItem {
  str?: string;
  hasEOL?: boolean;
}
interface PdfPage {
  getTextContent(): Promise<{ items: PdfTextItem[] }>;
  cleanup(): void;
}
interface PdfDocument {
  numPages: number;
  getPage(n: number): Promise<PdfPage>;
}
interface PdfLoadingTask {
  promise: Promise<PdfDocument>;
  destroy(): Promise<void>;
}
export interface PdfJs {
  getDocument(params: Record<string, unknown>): PdfLoadingTask;
}

export class PdfError extends Error {
  constructor(message: string, readonly code: 'malformed' | 'encrypted') {
    super(message);
    this.name = 'PdfError';
  }
}

/** Extract every page's text into the sink. Returns the page count. */
export async function pdfText(pdfjs: PdfJs, bytes: Uint8Array, sink: TextSink, assets: { cMapUrl: string; standardFontDataUrl: string }): Promise<number> {
  const task = pdfjs.getDocument({
    data: bytes,
    cMapUrl: assets.cMapUrl,
    cMapPacked: true,
    standardFontDataUrl: assets.standardFontDataUrl,
    disableFontFace: true,
    useSystemFonts: false,
    useWasm: false,
    useWorkerFetch: false,
    enableXfa: false,
    disableAutoFetch: true,
    disableStream: true,
    verbosity: 0,
  });
  let doc: PdfDocument;
  try {
    doc = await task.promise;
  } catch (err) {
    await task.destroy();
    const name = err instanceof Error ? err.name : '';
    if (name === 'PasswordException') throw new PdfError('the PDF is password protected', 'encrypted');
    throw new PdfError(`pdf.js could not open the file (${name || 'unknown error'})`, 'malformed');
  }
  try {
    for (let n = 1; n <= doc.numPages && !sink.full; n++) {
      sink.push(`${n === 1 ? '' : '\n'}--- Page ${n} ---\n`);
      const page = await doc.getPage(n);
      const { items } = await page.getTextContent();
      for (const item of items) {
        sink.push(item.str ?? '');
        if (item.hasEOL) sink.push('\n');
      }
      page.cleanup();
    }
    return doc.numPages;
  } finally {
    await task.destroy();
  }
}
