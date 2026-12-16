/**
 * Text extraction (services/textExtraction.ts and services/textExtraction/):
 * readable text out of Word, PowerPoint, Excel and PDF files, run in a child
 * process with its limits enforced from outside.
 *
 * Every file here is synthetic, built by scripts/text-extraction-fixtures.js.
 * The child is the real one, compiled from source, run as a real process with
 * the real permission flags and the real pdf.js. Covered:
 *   - each format comes back as readable text, in reading order;
 *   - malformed, mistyped, encrypted and oversized files fail cleanly with a
 *     stable code and a message that says how to get the raw bytes;
 *   - decompression bombs: a zip entry past its cap, a zip entry that lies
 *     about its size, and a PDF stream that inflates to 512 MiB, which only the
 *     memory watchdog stops;
 *   - hangs: the wall-clock limit kills the child;
 *   - external references in a docx and a PDF are never fetched;
 *   - the child runs with no environment, no filesystem access outside its
 *     code and pdf.js, and no way to write, spawn, start a worker or eval;
 *   - concurrency is capped and excess calls are refused, not queued forever.
 */

import { createServer, type Server } from 'node:http';
import { writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { textExtractionChildScript } from './fixtures/textExtractionChild.js';
import {
  DEFAULT_LIMITS,
  TextExtractionError,
  extractText,
  textExtractionLimits,
  textFormatOf,
  type TextExtractionLimits,
  type TextFormat,
} from '../services/textExtraction.js';
import { decodeEntities, xmlEvents, XmlError } from '../services/textExtraction/xml.js';
import { ZipArchive, ZipError } from '../services/textExtraction/zip.js';

interface Fixtures {
  zip(entries: Array<[string, string | Buffer]>, opts?: { declare?: Record<string, number> }): Buffer;
  docx(paragraphs: string[], opts?: { textBox?: string; externalUrl?: string; documentXml?: string; zip?: { declare?: Record<string, number> } }): Buffer;
  pptx(slides: string[][]): Buffer;
  xlsx(sheets: Array<{ name: string; rows: Array<Array<string | number | boolean | null | { inline: string }>> }>): Buffer;
  pdf(pages: string[][], opts?: { compress?: boolean; linkUrl?: string }): Buffer;
  pdfBomb(mb: number): Buffer;
  XML: string;
}
const fx = require('../../scripts/text-extraction-fixtures.js') as Fixtures;

jest.setTimeout(60_000);

let childScript: string;
beforeAll(() => {
  childScript = textExtractionChildScript();
});

function extract(bytes: Buffer, format: TextFormat, limits: Partial<TextExtractionLimits> = {}) {
  return extractText(bytes, format, `fixture.${format}`, { childScript, limits: { ...DEFAULT_LIMITS, ...limits } });
}

async function refusal(promise: Promise<unknown>): Promise<TextExtractionError> {
  try {
    await promise;
  } catch (err) {
    expect(err).toBeInstanceOf(TextExtractionError);
    const e = err as TextExtractionError;
    expect(e.message).toContain('Call again without format to get the raw bytes.');
    return e;
  }
  throw new Error('expected a refusal, got text');
}

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';

describe('readable text per format', () => {
  it('docx: paragraphs, tabs and entities; a tab stop is not a tab; a text box is read once', async () => {
    const r = await extract(fx.docx(['Synthetic quarterly plan', 'Fabrikam\tNorthwind', 'R&D <draft> "v2" — naïve'], { textBox: 'Callout text' }), 'docx');
    expect(r.text).toBe('Synthetic quarterly plan\nFabrikam\tNorthwind\nR&D <draft> "v2" — naïve\nCallout text\n\n');
    expect(r).toMatchObject({ format: 'docx', truncated: false, units: 1 });
  });

  it('docx: deleted text and field codes are left out; line breaks are kept', async () => {
    const xml = `${fx.XML}<w:document ${W}><w:body><w:p><w:r><w:t>Kept</w:t></w:r><w:del><w:r><w:delText>Removed</w:delText></w:r></w:del><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:br/><w:t>after break</w:t></w:r></w:p></w:body></w:document>`;
    const r = await extract(fx.docx([], { documentXml: xml }), 'docx');
    expect(r.text).toBe('Kept\nafter break\n');
  });

  it('pptx: slides in presentation order, not part-name order', async () => {
    const r = await extract(fx.pptx([['Opening title', 'Subtitle line'], ['Second slide body'], ['Closing slide']]), 'pptx');
    expect(r.text).toBe('--- Slide 1 ---\nOpening title\nSubtitle line\n\n--- Slide 2 ---\nSecond slide body\n\n--- Slide 3 ---\nClosing slide\n');
    expect(r.units).toBe(3);
  });

  it('xlsx: shared and inline strings, numbers, booleans, gaps as tabs, one block per sheet', async () => {
    const r = await extract(fx.xlsx([
      { name: 'Budget', rows: [['Item', 'Amount', 'Approved'], ['Contoso widgets', 42.5, true], ['Gap', null, null, { inline: 'far cell' }]] },
      { name: 'Notes', rows: [['Item'], ['Line one\nwith a newline']] },
    ]), 'xlsx');
    expect(r.text).toBe('--- Sheet: Budget ---\nItem\tAmount\tApproved\nContoso widgets\t42.5\tTRUE\nGap\t\t\tfar cell\n\n--- Sheet: Notes ---\nItem\nLine one with a newline\n');
    expect(r.units).toBe(2);
  });

  it('pdf: every page, plain and flate-compressed content streams', async () => {
    for (const compress of [false, true]) {
      const r = await extract(fx.pdf([['Synthetic PDF page one', 'second line'], ['Synthetic PDF page two']], { compress }), 'pdf');
      expect(r.text).toContain('--- Page 1 ---');
      expect(r.text).toContain('Synthetic PDF page one');
      expect(r.text).toContain('second line');
      expect(r.text).toContain('--- Page 2 ---\nSynthetic PDF page two');
      expect(r.units).toBe(2);
    }
  });

  it('cuts long output at the character cap and says so', async () => {
    const r = await extract(fx.docx(['a'.repeat(5000)]), 'docx', { maxChars: 100 });
    expect(r.text).toHaveLength(100);
    expect(r.truncated).toBe(true);
    const p = await extract(fx.pdf([['b'.repeat(200)], ['never reached']]), 'pdf', { maxChars: 50 });
    expect(p.text).toHaveLength(50);
    expect(p.truncated).toBe(true);
  });
});

describe('malformed and mistyped files fail cleanly', () => {
  it('refuses bytes that are not the named format before starting a child', async () => {
    expect((await refusal(extract(Buffer.from('plain text, not a zip'), 'docx'))).code).toBe('not-format');
    expect((await refusal(extract(fx.docx(['x']), 'pdf'))).code).toBe('not-format');
    // An encrypted Office file is an OLE compound file, not a zip.
    expect((await refusal(extract(Buffer.from('d0cf11e0a1b11ae1' + '00'.repeat(504), 'hex'), 'xlsx'))).code).toBe('not-format');
  });

  it('a truncated zip, a package with no main part and broken XML are malformed', async () => {
    const whole = fx.docx(['Synthetic text']);
    expect((await refusal(extract(whole.subarray(0, whole.length - 30), 'docx'))).code).toBe('malformed');
    expect((await refusal(extract(fx.zip([['readme.txt', 'no package here']]), 'pptx'))).code).toBe('malformed');
    expect((await refusal(extract(fx.docx([], { documentXml: `<w:document ${W}><w:body><w:p><w:r><w:t>unterminated` }), 'docx'))).code).toBe('malformed');
  });

  it('a DTD is refused outright, so entity expansion never starts', async () => {
    const laughs = `${fx.XML}<!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;&lol;">]><w:document ${W}><w:body><w:p><w:r><w:t>&lol2;</w:t></w:r></w:p></w:body></w:document>`;
    expect((await refusal(extract(fx.docx([], { documentXml: laughs }), 'docx'))).code).toBe('malformed');
    const xxe = `${fx.XML}<!DOCTYPE d [<!ENTITY x SYSTEM "file:///etc/passwd">]><w:document ${W}><w:body><w:p><w:r><w:t>&x;</w:t></w:r></w:p></w:body></w:document>`;
    expect((await refusal(extract(fx.docx([], { documentXml: xxe }), 'docx'))).code).toBe('malformed');
  });

  it('a PDF pdf.js cannot open is malformed', async () => {
    expect((await refusal(extract(Buffer.from('%PDF-1.7\n this is not a PDF body at all'), 'pdf'))).code).toBe('malformed');
  });

  it('a file over the input cap is refused before a child starts', async () => {
    const e = await refusal(extract(fx.docx(['x'.repeat(4096)]), 'docx', { maxInputBytes: 100 }));
    expect(e.code).toBe('too-large');
    expect(e.message).toContain('TEXT_EXTRACT_MAX_INPUT_BYTES');
  });
});

describe('decompression bombs, hangs and runaway output are bounded', () => {
  it('a zip entry whose declared size is over the per-entry cap is refused without inflating it', async () => {
    const e = await refusal(extract(fx.docx(['x'.repeat(10_000)]), 'docx', { maxZipEntryBytes: 1000 }));
    expect(e.code).toBe('limits');
  });

  it('a zip entry that inflates past its declared size is stopped at the declared size', async () => {
    const big = `${fx.XML}<w:document ${W}><w:body>${'<w:p/>'.repeat(200_000)}</w:body></w:document>`;
    const lying = fx.docx([], { documentXml: big, zip: { declare: { 'word/document.xml': 64 } } });
    expect((await refusal(extract(lying, 'docx'))).code).toBe('malformed');
  });

  it('the total expansion across entries is capped', async () => {
    const e = await refusal(extract(fx.xlsx([
      { name: 'A', rows: [['x'.repeat(4000)]] },
      { name: 'B', rows: [['y'.repeat(4000)]] },
    ]), 'xlsx', { maxZipTotalBytes: 6000 }));
    expect(e.code).toBe('limits');
  });

  it('too many zip entries are refused', async () => {
    const entries: Array<[string, string]> = Array.from({ length: 50 }, (_, i) => [`part${i}.xml`, '<x/>']);
    expect((await refusal(extract(fx.zip(entries), 'docx', { maxZipEntries: 20 }))).code).toBe('limits');
  });

  it('a PDF stream that inflates to 512 MiB is killed by the memory watchdog', async () => {
    const bomb = fx.pdfBomb(512);
    expect(bomb.length).toBeLessThan(2 * 1024 * 1024);
    const started = Date.now();
    const e = await refusal(extract(bomb, 'pdf', { maxMemoryMb: 200 }));
    expect(e.code).toBe('memory');
    expect(e.message).toContain('TEXT_EXTRACT_MAX_MEMORY_MB');
    expect(Date.now() - started).toBeLessThan(15_000);
  });

  it('a child that runs past the time limit is killed', async () => {
    const e = await refusal(extract(fx.pdf([['slow']]), 'pdf', { timeoutMs: 30 }));
    expect(e.code).toBe('timeout');
    expect(e.message).toContain('TEXT_EXTRACT_TIMEOUT_MS');
  });

  it('calls beyond the concurrency cap and its queue are refused as busy', async () => {
    const limits = { concurrency: 1, timeoutMs: 20_000 };
    const calls = Array.from({ length: 7 }, () => extract(fx.docx(['queued']), 'docx', limits).then(() => 'ok', (e: TextExtractionError) => e.code));
    const outcomes = await Promise.all(calls);
    // One runs, four wait, the rest are refused at once.
    expect(outcomes.filter((o) => o === 'ok')).toHaveLength(5);
    expect(outcomes.filter((o) => o === 'busy')).toHaveLength(2);
  });
});

describe('external references are never followed', () => {
  let server: Server;
  let hits: string[];
  let url: string;
  beforeAll(async () => {
    hits = [];
    server = createServer((req, res) => {
      hits.push(req.url ?? '');
      res.end('fetched');
    });
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve));
    const address = server.address();
    url = `http://127.0.0.1:${typeof address === 'object' && address ? address.port : 0}/template`;
  });
  afterAll(() => new Promise<void>((resolve) => server.close(() => resolve())));

  it('a docx attached template and PDF link and GoToR actions to a live server get no request', async () => {
    const d = await extract(fx.docx(['Body text'], { externalUrl: url }), 'docx');
    expect(d.text).toBe('Body text\n');
    const p = await extract(fx.pdf([['Linked page']], { linkUrl: url }), 'pdf');
    expect(p.text).toContain('Linked page');
    await new Promise((resolve) => setTimeout(resolve, 200));
    expect(hits).toEqual([]);
  });
});

describe('the child process is isolated', () => {
  it('has no environment, cannot read outside its code (the parent environ under /proc included), write, spawn, start a worker or eval', async () => {
    process.env.TEXT_EXTRACT_TEST_SECRET = 'must-not-reach-the-child';
    const probe = join(dirname(childScript), 'probe.js');
    writeFileSync(probe, `
      const fs = require('node:fs');
      const attempt = (fn) => { try { fn(); return 'allowed'; } catch (e) { return e.code || e.name; } };
      process.stdin.resume();
      process.stdin.on('end', () => {
        const findings = {
          envKeys: Object.keys(process.env),
          readOutside: attempt(() => fs.readFileSync('/etc/hostname')),
          parentEnviron: attempt(() => fs.readFileSync('/proc/' + process.ppid + '/environ')),
          write: attempt(() => fs.writeFileSync(require('node:os').tmpdir() + '/probe-write', 'x')),
          spawn: attempt(() => require('node:child_process').spawnSync(process.execPath, ['-v'])),
          worker: attempt(() => new (require('node:worker_threads').Worker)('1', { eval: true })),
          evalString: attempt(() => (0, eval)('1 + 1')),
        };
        process.stdout.write(JSON.stringify({ ok: true, text: JSON.stringify(findings), truncated: false, units: 0 }) + '\\n');
      });
    `);
    try {
      const r = await extractText(fx.docx(['probe']), 'docx', 'probe.docx', { childScript: probe, limits: DEFAULT_LIMITS });
      const findings = JSON.parse(r.text) as Record<string, unknown>;
      expect(findings.envKeys).toEqual([]);
      expect(findings.readOutside).toBe('ERR_ACCESS_DENIED');
      expect(findings.parentEnviron).toBe('ERR_ACCESS_DENIED');
      expect(findings.write).toBe('ERR_ACCESS_DENIED');
      expect(findings.spawn).toBe('ERR_ACCESS_DENIED');
      expect(findings.worker).toBe('ERR_ACCESS_DENIED');
      expect(findings.evalString).toBe('EvalError');
    } finally {
      delete process.env.TEXT_EXTRACT_TEST_SECRET;
    }
  });
});

describe('format detection and configuration', () => {
  it('picks the format from the extension, then the MIME type', () => {
    expect(textFormatOf('Plan.DOCX', 'application/octet-stream')).toBe('docx');
    expect(textFormatOf('deck.pptx', null)).toBe('pptx');
    expect(textFormatOf('attachment', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')).toBe('xlsx');
    expect(textFormatOf('scan', 'application/pdf; name=scan')).toBe('pdf');
    expect(textFormatOf('legacy.xls', 'application/vnd.ms-excel')).toBeNull();
    expect(textFormatOf('photo.png', 'image/png')).toBeNull();
  });

  it('reads limits from the environment and ignores bad values', () => {
    process.env.TEXT_EXTRACT_TIMEOUT_MS = '5000';
    process.env.TEXT_EXTRACT_MAX_CHARS = 'lots';
    process.env.TEXT_EXTRACT_MAX_MEMORY_MB = '0';
    const errors = jest.spyOn(console, 'error').mockImplementation(() => undefined);
    try {
      const limits = textExtractionLimits();
      expect(limits.timeoutMs).toBe(5000);
      expect(limits.maxChars).toBe(DEFAULT_LIMITS.maxChars);
      expect(limits.maxMemoryMb).toBe(DEFAULT_LIMITS.maxMemoryMb);
    } finally {
      delete process.env.TEXT_EXTRACT_TIMEOUT_MS;
      delete process.env.TEXT_EXTRACT_MAX_CHARS;
      delete process.env.TEXT_EXTRACT_MAX_MEMORY_MB;
      errors.mockRestore();
    }
  });
});

describe('XML scanner and zip reader', () => {
  it('decodes only predefined entities and character references', () => {
    expect(decodeEntities('&lt;a&gt; &amp; &quot;&apos; &#65;&#x42; &nbsp; &#xD800;')).toBe('<a> & "\' AB &nbsp; &#xD800;');
  });

  it('handles quoted > in attributes, CDATA and comments, and refuses unterminated constructs', () => {
    const events = [...xmlEvents('<a title="x > y"><!-- c --><![CDATA[<raw>]]>t</a>')];
    expect(events).toEqual([
      { type: 'open', name: 'a', tag: 'a title="x > y"', selfClosing: false },
      { type: 'text', text: '<raw>' },
      { type: 'text', text: 't' },
      { type: 'close', name: 'a' },
    ]);
    for (const bad of ['<a><b></a></b>', '<a><b>text', '<a><!-- never closed', '<a><![CDATA[ never closed', '<?pi never closed', '<a attr="never closed>', '<!ENTITY x "y">']) {
      expect(() => [...xmlEvents(bad)]).toThrow(XmlError);
    }
  });

  it('refuses duplicate names, zip64 markers and unsupported methods', () => {
    const limits = { maxEntries: 10, maxEntryBytes: 1 << 20, maxTotalBytes: 1 << 20 };
    expect(() => ZipArchive.open(fx.zip([['a.xml', '1'], ['a.xml', '2']]), limits)).toThrow(ZipError);
    const z = fx.zip([['a.xml', 'hello']]);
    const stored = Buffer.from(z);
    // Method 99 (AES) in both headers.
    stored.writeUInt16LE(99, 8);
    stored.writeUInt16LE(99, stored.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02])) + 10);
    expect(() => ZipArchive.open(stored, limits).read('a.xml')).toThrow(/method 99/);
    const zip64 = Buffer.from(z);
    zip64.writeUInt32LE(0xffffffff, zip64.indexOf(Buffer.from([0x50, 0x4b, 0x01, 0x02])) + 24);
    expect(() => ZipArchive.open(zip64, limits)).toThrow(/zip64/);
  });
});
