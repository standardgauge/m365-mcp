#!/usr/bin/env node
/**
 * text-extraction-fixtures.js: synthetic Word, PowerPoint, Excel and PDF files
 * for the text extraction behind `format: "text"`, and a smoke run of the
 * extractor over them.
 *
 * Every file is built here, in memory, from made-up text. The repository is
 * public and carries no real documents, so there are no binary fixtures to
 * vet: what a test feeds the parser is exactly what this file writes.
 *
 * One implementation, two consumers. src/__tests__/textExtraction.test.ts uses
 * the builders on every `npm test`. main() below runs the compiled extractor
 * over them; the CI container-boot job runs it inside the image as built, so
 * the child process, its permission flags and the pdf.js path are proven where
 * they will actually run:
 *
 *   node scripts/text-extraction-fixtures.js /home/site/wwwroot/dist
 */

'use strict';

const zlib = require('node:zlib');

// ── Zip ──

/**
 * A zip archive from `[name, content]` pairs. Content is a string or Buffer.
 * `opts.declare` overrides an entry's declared uncompressed size, to build
 * archives whose headers lie.
 */
function zip(entries, opts = {}) {
  const locals = [];
  const centrals = [];
  let offset = 0;
  for (const [name, content] of entries) {
    const data = Buffer.isBuffer(content) ? content : Buffer.from(content, 'utf8');
    const deflated = zlib.deflateRawSync(data);
    const nameBuf = Buffer.from(name, 'utf8');
    const crc = zlib.crc32(data);
    const declared = opts.declare && name in opts.declare ? opts.declare[name] : data.length;
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(0x0800, 6);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(crc, 14);
    local.writeUInt32LE(deflated.length, 18);
    local.writeUInt32LE(declared, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    locals.push(local, nameBuf, deflated);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(0x0800, 8);
    central.writeUInt16LE(8, 10);
    central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(deflated.length, 20);
    central.writeUInt32LE(declared, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBuf);
    offset += 30 + nameBuf.length + deflated.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(entries.length, 8);
  eocd.writeUInt16LE(entries.length, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

function esc(text) {
  return String(text).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function rootRels(main) {
  return `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="${main}"/></Relationships>`;
}

// ── Word ──

/**
 * A .docx. Each paragraph is a string; a `\t` in it becomes a <w:tab/> run.
 * Every paragraph carries a tab stop in its properties, which must not come out
 * as a tab. `opts.textBox` adds a text box written the way Word writes one, as
 * an mc:Choice with an mc:Fallback copy that must not be read twice.
 * `opts.externalUrl` adds an attached-template relationship to that URL, which
 * must not be fetched. `opts.documentXml` replaces the body outright.
 */
function docx(paragraphs, opts = {}) {
  const body = paragraphs.map((p) => {
    const runs = p.split('\t').map((part) => `<w:r><w:t xml:space="preserve">${esc(part)}</w:t></w:r>`).join('<w:r><w:tab/></w:r>');
    return `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>${runs}</w:p>`;
  }).join('');
  const textBox = opts.textBox
    ? `<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent><w:p><w:r><w:t>${esc(opts.textBox)}</w:t></w:r></w:p></w:txbxContent></wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox><w:txbxContent><w:p><w:r><w:t>${esc(opts.textBox)}</w:t></w:r></w:p></w:txbxContent></v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>`
    : '';
  const documentXml = opts.documentXml ?? `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${body}${textBox}<w:sectPr/></w:body></w:document>`;
  const docRels = opts.externalUrl
    ? `${XML}<Relationships xmlns="${PKG_REL}"><Relationship Id="rId9" Type="${REL}/attachedTemplate" Target="${esc(opts.externalUrl)}" TargetMode="External"/></Relationships>`
    : `${XML}<Relationships xmlns="${PKG_REL}"></Relationships>`;
  return zip([
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`],
    ['_rels/.rels', rootRels('word/document.xml')],
    ['word/document.xml', documentXml],
    ['word/_rels/document.xml.rels', docRels],
  ], opts.zip);
}

// ── PowerPoint ──

/**
 * A .pptx. Each slide is a list of paragraphs. The slide parts are numbered in
 * reverse of presentation order, so reading them by part name comes out wrong.
 */
function pptx(slides) {
  const n = slides.length;
  const entries = [
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`],
    ['_rels/.rels', rootRels('ppt/presentation.xml')],
  ];
  const ids = [];
  const rels = [];
  slides.forEach((paragraphs, i) => {
    const part = n - i;
    ids.push(`<p:sldId id="${256 + i}" r:id="rId${i + 1}"/>`);
    rels.push(`<Relationship Id="rId${i + 1}" Type="${REL}/slide" Target="slides/slide${part}.xml"/>`);
    const paras = paragraphs.map((p) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${esc(p)}</a:t></a:r></a:p>`).join('');
    entries.push([`ppt/slides/slide${part}.xml`, `${XML}<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:sp><p:txBody><a:bodyPr/>${paras}</p:txBody></p:sp></p:spTree></p:cSld></p:sld>`]);
  });
  entries.push(['ppt/presentation.xml', `${XML}<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="${REL}"><p:sldIdLst>${ids.join('')}</p:sldIdLst></p:presentation>`]);
  entries.push(['ppt/_rels/presentation.xml.rels', `${XML}<Relationships xmlns="${PKG_REL}">${rels.join('')}</Relationships>`]);
  return zip(entries);
}

// ── Excel ──

/**
 * A .xlsx. Each sheet is `{ name, rows }`; a row is a list of cells, each a
 * string (written as a shared string), a number, a boolean, `null` (an empty
 * cell) or `{ inline: 'text' }` (an inline string).
 */
function xlsx(sheets) {
  const strings = [];
  const stringIndex = new Map();
  const col = (i) => {
    let s = '';
    for (let n = i + 1; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
    return s;
  };
  const entries = [
    ['[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>`],
    ['_rels/.rels', rootRels('xl/workbook.xml')],
  ];
  const sheetTags = [];
  const rels = [];
  sheets.forEach((sheet, s) => {
    sheetTags.push(`<sheet name="${esc(sheet.name)}" sheetId="${s + 1}" r:id="rId${s + 1}"/>`);
    rels.push(`<Relationship Id="rId${s + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${s + 1}.xml"/>`);
    const rows = sheet.rows.map((row, r) => {
      const cells = row.map((v, c) => {
        const ref = `${col(c)}${r + 1}`;
        if (v === null || v === undefined) return '';
        if (typeof v === 'number') return `<c r="${ref}"><v>${v}</v></c>`;
        if (typeof v === 'boolean') return `<c r="${ref}" t="b"><v>${v ? 1 : 0}</v></c>`;
        if (typeof v === 'object') return `<c r="${ref}" t="inlineStr"><is><t>${esc(v.inline)}</t></is></c>`;
        if (!stringIndex.has(v)) {
          stringIndex.set(v, strings.length);
          strings.push(v);
        }
        return `<c r="${ref}" t="s"><v>${stringIndex.get(v)}</v></c>`;
      }).join('');
      return `<row r="${r + 1}">${cells}</row>`;
    }).join('');
    entries.push([`xl/worksheets/sheet${s + 1}.xml`, `${XML}<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rows}</sheetData></worksheet>`]);
  });
  rels.push(`<Relationship Id="rIdS" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`);
  entries.push(['xl/workbook.xml', `${XML}<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL}"><sheets>${sheetTags.join('')}</sheets></workbook>`]);
  entries.push(['xl/_rels/workbook.xml.rels', `${XML}<Relationships xmlns="${PKG_REL}">${rels.join('')}</Relationships>`]);
  entries.push(['xl/sharedStrings.xml', `${XML}<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${strings.length}" uniqueCount="${strings.length}">${strings.map((s) => `<si><t>${esc(s)}</t></si>`).join('')}</sst>`]);
  return zip(entries);
}

// ── PDF ──

function pdfEscape(text) {
  return text.replace(/\\/g, '\\\\').replace(/\(/g, '\\(').replace(/\)/g, '\\)');
}

/** Assemble a PDF from object bodies (Buffers), object 1 being the catalog. */
function pdfFromObjects(objects) {
  const parts = [Buffer.from('%PDF-1.4\n')];
  let length = parts[0].length;
  const offsets = [];
  objects.forEach((body, i) => {
    offsets.push(length);
    const chunk = Buffer.concat([Buffer.from(`${i + 1} 0 obj\n`), body, Buffer.from('\nendobj\n')]);
    parts.push(chunk);
    length += chunk.length;
  });
  const xref = [`xref\n0 ${objects.length + 1}\n0000000000 65535 f \n`, ...offsets.map((o) => `${String(o).padStart(10, '0')} 00000 n \n`)].join('');
  parts.push(Buffer.from(`${xref}trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${length}\n%%EOF\n`));
  return Buffer.concat(parts);
}

function streamObject(content, compress, extra = '') {
  const data = compress ? zlib.deflateSync(content) : content;
  return Buffer.concat([
    Buffer.from(`<< /Length ${data.length}${compress ? ' /Filter /FlateDecode' : ''}${extra} >>\nstream\n`),
    data,
    Buffer.from('\nendstream'),
  ]);
}

/**
 * A PDF with one page per entry of `pages`; each page is a list of lines set in
 * Helvetica. `opts.compress` flate-encodes the content streams. `opts.linkUrl`
 * adds a URI link annotation and a remote GoToR action to that URL on page 1,
 * which must not be fetched.
 */
function pdf(pages, opts = {}) {
  const n = pages.length;
  // 1 catalog, 2 pages, 3 font, then per page: page object, content stream.
  const kids = pages.map((_, i) => `${4 + i * 2} 0 R`).join(' ');
  const objects = [
    Buffer.from('<< /Type /Catalog /Pages 2 0 R >>'),
    Buffer.from(`<< /Type /Pages /Kids [${kids}] /Count ${n} >>`),
    Buffer.from('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'),
  ];
  pages.forEach((lines, i) => {
    const annots = opts.linkUrl && i === 0
      ? ` /Annots [<< /Type /Annot /Subtype /Link /Rect [0 0 100 100] /A << /S /URI /URI (${pdfEscape(opts.linkUrl)}) >> >> << /Type /Annot /Subtype /Link /Rect [0 100 100 200] /A << /S /GoToR /F (${pdfEscape(opts.linkUrl)}) /D [0 /Fit] >> >>]`
      : '';
    objects.push(Buffer.from(`<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${5 + i * 2} 0 R /Resources << /Font << /F1 3 0 R >> >>${annots} >>`));
    const ops = lines.map((line, l) => `BT /F1 12 Tf 72 ${720 - l * 16} Td (${pdfEscape(line)}) Tj ET`).join('\n');
    objects.push(streamObject(Buffer.from(ops, 'latin1'), Boolean(opts.compress)));
  });
  return pdfFromObjects(objects);
}

/**
 * A PDF whose one content stream is `mb` MiB of spaces after a line of text,
 * deflated to about a thousandth of that: a decompression bomb inside a valid
 * file. pdf.js inflates the whole stream into memory to read the page.
 *
 * The stream is built without ever holding the inflated bytes: one MiB of
 * spaces is deflated once with a full flush, which ends on a byte boundary with
 * a fresh dictionary, so `mb` copies of it in a row are valid deflate data. The
 * zlib checksum of a run of one byte value has a closed form.
 */
function pdfBomb(mb) {
  const head = Buffer.from('BT /F1 12 Tf 72 720 Td (Synthetic bomb) Tj ET ');
  const chunk = Buffer.alloc(1024 * 1024, 0x20);
  const flushed = zlib.deflateRawSync(chunk, { level: 9, finishFlush: zlib.constants.Z_FULL_FLUSH });
  const headDeflated = zlib.deflateRawSync(head, { finishFlush: zlib.constants.Z_FULL_FLUSH });
  const final = zlib.deflateRawSync(Buffer.alloc(0));
  // Adler-32 over head then mb MiB of 0x20.
  const MOD = 65521n;
  let a = 1n;
  let b = 0n;
  for (const byte of head) {
    a = (a + BigInt(byte)) % MOD;
    b = (b + a) % MOD;
  }
  const len = BigInt(mb) * 1048576n;
  b = (b + len * a + 0x20n * ((len * (len + 1n)) / 2n)) % MOD;
  a = (a + len * 0x20n) % MOD;
  const adler = Buffer.alloc(4);
  adler.writeUInt32BE(Number((b << 16n) | a));
  const parts = [Buffer.from([0x78, 0xda]), headDeflated];
  for (let i = 0; i < mb; i++) parts.push(flushed);
  parts.push(final, adler);
  const compressed = Buffer.concat(parts);
  return pdfFromObjects([
    Buffer.from('<< /Type /Catalog /Pages 2 0 R >>'),
    Buffer.from('<< /Type /Pages /Kids [4 0 R] /Count 1 >>'),
    Buffer.from('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>'),
    Buffer.from('<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 5 0 R /Resources << /Font << /F1 3 0 R >> >> >>'),
    Buffer.concat([Buffer.from(`<< /Length ${compressed.length} /Filter /FlateDecode >>\nstream\n`), compressed, Buffer.from('\nendstream')]),
  ]);
}

/** A PDF that never ends a content stream's array: pdf.js reports it malformed or yields no text. */
function pdfTruncated() {
  const whole = pdf([['Synthetic text that is cut off']]);
  return whole.subarray(0, Math.floor(whole.length / 2));
}

// ── Smoke run ──

function check(label, cond, detail) {
  if (!cond) throw new Error(`${label}: ${detail}`);
  console.log(`ok   ${label}`);
}

async function expectRefusal(extract, label, bytes, format, code) {
  try {
    await extract(bytes, format, `${label}.${format}`);
  } catch (err) {
    check(label, err && err.code === code, `expected refusal ${code}, got ${err && err.code}: ${err && err.message}`);
    return;
  }
  check(label, false, `expected refusal ${code}, got text`);
}

async function main(distDir) {
  const { extractText } = require(`${distDir}/services/textExtraction.js`);
  const run = (bytes, format, name) => extractText(bytes, format, name);

  const d = await run(docx(['Synthetic quarterly plan', 'Fabrikam\tNorthwind']), 'docx', 'plan.docx');
  check('docx', d.text.includes('Synthetic quarterly plan') && d.text.includes('Fabrikam\tNorthwind'), JSON.stringify(d));
  const p = await run(pptx([['First slide title'], ['Second slide body']]), 'pptx', 'deck.pptx');
  check('pptx', /First slide title[\s\S]*Second slide body/.test(p.text), JSON.stringify(p));
  const x = await run(xlsx([{ name: 'Budget', rows: [['Item', 'Amount'], ['Contoso widgets', 42]] }]), 'xlsx', 'budget.xlsx');
  check('xlsx', x.text.includes('Contoso widgets\t42'), JSON.stringify(x));
  const f = await run(pdf([['Synthetic PDF page one'], ['Synthetic PDF page two']], { compress: true }), 'pdf', 'report.pdf');
  check('pdf', f.text.includes('Synthetic PDF page one') && f.text.includes('Synthetic PDF page two') && f.units === 2, JSON.stringify(f));

  await expectRefusal(run, 'pdf-bomb', pdfBomb(1024), 'pdf', 'memory');
  await expectRefusal(run, 'zip-bomb', docx(['x'], { documentXml: `${XML}<w:document xmlns:w="w"><w:body>${'<w:p/>'.repeat(6_000_000)}</w:body></w:document>` }), 'docx', 'limits');
  await expectRefusal(run, 'not-a-zip', Buffer.from('not a zip at all'), 'docx', 'not-format');
  console.log('text extraction smoke: all checks passed');
}

if (require.main === module) {
  const distDir = process.argv[2];
  if (!distDir) {
    console.error('usage: node scripts/text-extraction-fixtures.js <dist directory>');
    process.exit(2);
  }
  main(distDir).catch((err) => {
    console.error(`FAIL ${err.message}`);
    process.exit(1);
  });
}

module.exports = { zip, docx, pptx, xlsx, pdf, pdfBomb, pdfTruncated, pdfFromObjects, XML };
