/**
 * Entry point of the text extraction child process. Not imported by the server;
 * textExtraction.ts spawns it with `node` under the permission model, an empty
 * environment and the limits it enforces from outside (see that file).
 *
 * Protocol: one JSON argument carrying the format and limits; the file's bytes
 * on stdin; one JSON line on stdout, `{ ok: true, text, truncated, units }` or
 * `{ ok: false, code, name }`. `code` is one of a fixed set and `name` is an
 * error class name, so nothing the parser read from the file is ever echoed
 * back as an error.
 *
 * Everything pdf.js or Node would print goes to stderr, which the parent drops,
 * so stdout carries the result line and nothing else.
 */

import { OfficeError, TextSink, officeText, type OfficeFormat } from './office.js';
import { PdfError, pdfText, type PdfJs } from './pdf.js';

interface ChildConfig {
  format: OfficeFormat | 'pdf';
  maxChars: number;
  maxEntries: number;
  maxEntryBytes: number;
  maxTotalBytes: number;
  pdfjsDir: string;
}

type Result =
  | { ok: true; text: string; truncated: boolean; units: number }
  | { ok: false; code: 'malformed' | 'limits' | 'encrypted' | 'unsupported' | 'internal'; name: string };

const toStderr = (...args: unknown[]): void => {
  process.stderr.write(`${args.map(String).join(' ')}\n`);
};
console.log = toStderr;
console.info = toStderr;
console.warn = toStderr;
console.debug = toStderr;

async function readStdin(): Promise<Buffer> {
  const chunks: Buffer[] = [];
  for await (const chunk of process.stdin) chunks.push(chunk as Buffer);
  return Buffer.concat(chunks);
}

async function run(config: ChildConfig): Promise<Result> {
  const bytes = await readStdin();
  const sink = new TextSink(config.maxChars);
  try {
    let units: number;
    if (config.format === 'pdf') {
      // pdf.js ships as an ES module; Node 22 loads it through require. The path
      // is the parent's own resolution of the package, inside the directory this
      // process is allowed to read.
      const pdfjs = require(`${config.pdfjsDir}/legacy/build/pdf.mjs`) as PdfJs;
      units = await pdfText(pdfjs, new Uint8Array(bytes.buffer, bytes.byteOffset, bytes.length), sink, {
        cMapUrl: `${config.pdfjsDir}/cmaps/`,
        standardFontDataUrl: `${config.pdfjsDir}/standard_fonts/`,
      });
    } else {
      units = officeText(bytes, config.format, sink, config);
    }
    return { ok: true, text: sink.text(), truncated: sink.truncated, units };
  } catch (err) {
    if (err instanceof OfficeError || err instanceof PdfError) return { ok: false, code: err.code, name: err.name };
    return { ok: false, code: 'internal', name: err instanceof Error ? err.name : 'unknown' };
  }
}

function main(): void {
  let config: ChildConfig;
  try {
    config = JSON.parse(process.argv[2] ?? '') as ChildConfig;
  } catch {
    process.exit(2);
  }
  run(config)
    .then((result) => {
      process.stdout.write(`${JSON.stringify(result)}\n`, () => process.exit(0));
    })
    .catch(() => process.exit(3));
}

main();
