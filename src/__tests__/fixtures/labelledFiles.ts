/**
 * Byte fixtures for the sensitivity label tests: minimal Open XML packages,
 * legacy Office compound files, PDFs and MIME carrying (or hiding) a Purview label.
 */
import { deflateRawSync, deflateSync } from 'node:zlib';

/** A zip with the given entries, deflated. CRCs are zero; the reader under test doesn't check them. */
export function zip(entries: Record<string, string>): Buffer {
  const locals: Buffer[] = [];
  const centrals: Buffer[] = [];
  let offset = 0;
  for (const [name, text] of Object.entries(entries)) {
    const nameBuf = Buffer.from(name, 'utf8');
    const raw = Buffer.from(text, 'utf8');
    const data = deflateRawSync(raw);
    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0);
    local.writeUInt16LE(20, 4);
    local.writeUInt16LE(8, 8);
    local.writeUInt32LE(data.length, 18);
    local.writeUInt32LE(raw.length, 22);
    local.writeUInt16LE(nameBuf.length, 26);
    locals.push(local, nameBuf, data);
    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0);
    central.writeUInt16LE(20, 4);
    central.writeUInt16LE(20, 6);
    central.writeUInt16LE(8, 10);
    central.writeUInt32LE(data.length, 20);
    central.writeUInt32LE(raw.length, 24);
    central.writeUInt16LE(nameBuf.length, 28);
    central.writeUInt32LE(offset, 42);
    centrals.push(central, nameBuf);
    offset += local.length + nameBuf.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const eocd = Buffer.alloc(22);
  eocd.writeUInt32LE(0x06054b50, 0);
  eocd.writeUInt16LE(Object.keys(entries).length, 8);
  eocd.writeUInt16LE(Object.keys(entries).length, 10);
  eocd.writeUInt32LE(cd.length, 12);
  eocd.writeUInt32LE(offset, 16);
  return Buffer.concat([...locals, cd, eocd]);
}

export function customXml(labelId: string, enabled = true): string {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" ' +
    'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">' +
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="2" name="MSIP_Label_${labelId}_Enabled"><vt:lpwstr>${enabled ? 'true' : 'false'}</vt:lpwstr></property>` +
    `<property fmtid="{D5CDD505-2E9C-101B-9397-08002B2CF9AE}" pid="3" name="MSIP_Label_${labelId}_SiteId"><vt:lpwstr>00000000-0000-0000-0000-000000000000</vt:lpwstr></property>` +
    '</Properties>';
}

/** A .docx whose label is in docProps/custom.xml. */
export function labelledDocx(labelId: string): Buffer {
  return zip({ '[Content_Types].xml': '<Types/>', 'word/document.xml': '<w:document/>', 'docProps/custom.xml': customXml(labelId) });
}

/** A .docx whose label is only in docMetadata/LabelInfo.xml, as newer Office writes it. */
export function labelInfoDocx(labelId: string): Buffer {
  return zip({
    'word/document.xml': '<w:document/>',
    'docMetadata/LabelInfo.xml': `<clbl:labelList xmlns:clbl="http://schemas.microsoft.com/office/2020/mipLabelMetadata"><clbl:label id="{${labelId.toUpperCase()}}" enabled="1" method="Standard" siteId="{00000000-0000-0000-0000-000000000000}" removed="0"/></clbl:labelList>`,
  });
}

export function unlabelledDocx(): Buffer {
  return zip({ '[Content_Types].xml': '<Types/>', 'word/document.xml': '<w:document/>' });
}

/** What an encrypted (or password-protected) Office file looks like: an OLE compound file. */
export function encryptedOfficeFile(): Buffer {
  return Buffer.concat([Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]), Buffer.alloc(504)]);
}

export function labelledPdf(labelId: string): Buffer {
  return Buffer.from(
    '%PDF-1.7\n1 0 obj << /Type /Metadata /Subtype /XML >> stream\n' +
    `<x:xmpmeta><rdf:Description><pdfx:MSIP_Label_${labelId}_Enabled>true</pdfx:MSIP_Label_${labelId}_Enabled></rdf:Description></x:xmpmeta>\n` +
    'endstream endobj\ntrailer << /Root 2 0 R >>\n%%EOF',
    'latin1',
  );
}

/** A labelled PDF behind a preamble: PDF readers accept junk ahead of `%PDF` in the first kilobyte. */
export function prefixedPdf(labelId: string): Buffer {
  return Buffer.concat([Buffer.from('JUNK\r\n', 'latin1'), labelledPdf(labelId)]);
}

export function encryptedPdf(): Buffer {
  return Buffer.from('%PDF-1.7\n1 0 obj << >> endobj\ntrailer << /Root 2 0 R /Encrypt 3 0 R >>\n%%EOF', 'latin1');
}

export function msipLabelsHeader(labelId: string): string {
  return `MSIP_Label_${labelId}_Enabled=True; MSIP_Label_${labelId}_SiteId=00000000-0000-0000-0000-000000000000; MSIP_Label_${labelId}_Method=Standard`;
}

export function labelledMime(labelId: string): Buffer {
  return Buffer.from(
    'From: a@example.com\r\nTo: b@example.com\r\nSubject: Deal\r\n' +
    `msip_labels: ${msipLabelsHeader(labelId)}\r\n\r\nBody text`,
    'latin1',
  );
}

// ── Legacy Office: compound (OLE) files ──

const END = 0xfffffffe;
const FREE = 0xffffffff;
const FAT_SECTOR = 0xfffffffd;
const DIFAT_SECTOR = 0xfffffffc;

/**
 * A version 3 compound file (512-byte sectors) holding the given streams under
 * the root storage. Streams under 4096 bytes go in the mini stream, as Office
 * writes the property streams; larger ones in regular sectors. `storages` adds
 * empty storages (e.g. `\u0006DataSpaces`).
 */
export function compoundFile(streams: Record<string, Buffer>, storages: string[] = []): Buffer {
  const SECTOR = 512;
  const names = Object.keys(streams);
  const entries = 1 + names.length + storages.length;
  const dirSectors = Math.ceil(entries / 4);
  const small = names.filter((n) => streams[n].length < 4096);
  const large = names.filter((n) => streams[n].length >= 4096);
  // The mini stream: small streams packed in 64-byte mini sectors.
  const miniStarts = new Map<string, number>();
  const miniFat: number[] = [];
  const miniParts: Buffer[] = [];
  for (const n of small) {
    const count = Math.max(1, Math.ceil(streams[n].length / 64));
    miniStarts.set(n, miniFat.length);
    for (let i = 0; i < count; i++) miniFat.push(i === count - 1 ? END : miniFat.length + 1);
    const padded = Buffer.alloc(count * 64);
    streams[n].copy(padded);
    miniParts.push(padded);
  }
  const miniData = Buffer.concat(miniParts);
  const miniFatSectors = miniFat.length ? Math.ceil((miniFat.length * 4) / SECTOR) : 0;
  const miniDataSectors = Math.ceil(miniData.length / SECTOR);
  const largeSectors = large.map((n) => Math.ceil(streams[n].length / SECTOR));
  const contentSectors = dirSectors + miniFatSectors + miniDataSectors + largeSectors.reduce((a, b) => a + b, 0);
  // The FAT covers every sector, its own and the DIFAT's included; past 109 FAT
  // sectors the rest are listed in DIFAT sectors, 127 to a sector.
  let fatSectors = 1;
  let difatSectors = 0;
  for (;;) {
    const fatNeeded = Math.ceil((contentSectors + fatSectors + difatSectors) / (SECTOR / 4));
    const difatNeeded = fatNeeded > 109 ? Math.ceil((fatNeeded - 109) / (SECTOR / 4 - 1)) : 0;
    if (fatNeeded === fatSectors && difatNeeded === difatSectors) break;
    fatSectors = fatNeeded;
    difatSectors = difatNeeded;
  }
  const fat: number[] = [];
  const run = (count: number): number => {
    const start = fat.length;
    for (let i = 0; i < count; i++) fat.push(i === count - 1 ? END : fat.length + 1);
    return count ? start : END;
  };
  for (let i = 0; i < fatSectors; i++) fat.push(FAT_SECTOR);
  for (let i = 0; i < difatSectors; i++) fat.push(DIFAT_SECTOR);
  const dirStart = run(dirSectors);
  const miniFatStart = run(miniFatSectors);
  const miniDataStart = run(miniDataSectors);
  const largeStarts = largeSectors.map(run);

  const header = Buffer.alloc(SECTOR);
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(header);
  header.writeUInt16LE(0x3e, 0x18);
  header.writeUInt16LE(3, 0x1a);
  header.writeUInt16LE(0xfffe, 0x1c);
  header.writeUInt16LE(9, 0x1e);
  header.writeUInt16LE(6, 0x20);
  header.writeUInt32LE(fatSectors, 0x2c);
  header.writeUInt32LE(dirStart, 0x30);
  header.writeUInt32LE(4096, 0x38);
  header.writeUInt32LE(miniFatStart, 0x3c);
  header.writeUInt32LE(miniFatSectors, 0x40);
  header.writeUInt32LE(difatSectors ? fatSectors : END, 0x44);
  header.writeUInt32LE(difatSectors, 0x48);
  for (let i = 0; i < 109; i++) header.writeUInt32LE(i < fatSectors ? i : FREE, 0x4c + i * 4);

  const fatBuf = Buffer.alloc(fatSectors * SECTOR, 0xff);
  fat.forEach((v, i) => fatBuf.writeUInt32LE(v, i * 4));
  const difatBuf = Buffer.alloc(difatSectors * SECTOR, 0xff);
  for (let d = 0; d < difatSectors; d++) {
    for (let k = 0; k < SECTOR / 4 - 1; k++) {
      const n = 109 + d * (SECTOR / 4 - 1) + k;
      if (n < fatSectors) difatBuf.writeUInt32LE(n, d * SECTOR + k * 4);
    }
    difatBuf.writeUInt32LE(d === difatSectors - 1 ? END : fatSectors + d + 1, d * SECTOR + SECTOR - 4);
  }

  const dir = Buffer.alloc(dirSectors * SECTOR);
  const entry = (i: number, name: string, type: number, start: number, size: number) => {
    const at = i * 128;
    const nameBuf = Buffer.from(`${name}\0`, 'utf16le');
    nameBuf.copy(dir, at);
    dir.writeUInt16LE(nameBuf.length, at + 0x40);
    dir[at + 0x42] = type;
    dir.writeUInt32LE(FREE, at + 0x44);
    dir.writeUInt32LE(FREE, at + 0x48);
    dir.writeUInt32LE(FREE, at + 0x4c);
    dir.writeUInt32LE(start, at + 0x74);
    dir.writeUInt32LE(size, at + 0x78);
  };
  entry(0, 'Root Entry', 5, miniData.length ? miniDataStart : END, miniData.length);
  let i = 1;
  for (const n of small) entry(i++, n, 2, miniStarts.get(n) ?? END, streams[n].length);
  large.forEach((n, k) => entry(i++, n, 2, largeStarts[k], streams[n].length));
  for (const n of storages) entry(i++, n, 1, 0, 0);

  const miniFatBuf = Buffer.alloc(miniFatSectors * SECTOR, 0xff);
  miniFat.forEach((v, k) => miniFatBuf.writeUInt32LE(v, k * 4));
  const pad = (b: Buffer, sectors: number) => { const out = Buffer.alloc(sectors * SECTOR); b.copy(out); return out; };
  return Buffer.concat([
    header, fatBuf, difatBuf, dir, miniFatBuf, pad(miniData, miniDataSectors),
    ...large.map((n, k) => pad(streams[n], largeSectors[k])),
  ]);
}

/**
 * A `\x05DocumentSummaryInformation` stream whose user-defined section names a
 * label, as Office writes it: the property names in a dictionary, UTF-16 when
 * `unicode`. Only the bytes the reader looks at are realistic.
 */
export function summaryInformationStream(labelId: string, unicode = true, padTo = 0): Buffer {
  const enc = unicode ? 'utf16le' : 'latin1';
  const names = [`MSIP_Label_${labelId}_Enabled`, `MSIP_Label_${labelId}_SiteId`].map((n) => Buffer.from(`${n}\0`, enc));
  const body = Buffer.concat([Buffer.from([0xfe, 0xff, 0, 0, 6, 1, 2, 0]), Buffer.alloc(16), Buffer.from([2, 0, 0, 0]), ...names, Buffer.from('true', enc)]);
  return padTo > body.length ? Buffer.concat([body, Buffer.alloc(padTo - body.length)]) : body;
}

export const DSI_STREAM = '\u0005DocumentSummaryInformation';

/** A legacy .doc whose label is in its custom properties. */
export function labelledLegacyDoc(labelId: string, opts: { unicode?: boolean; large?: boolean } = {}): Buffer {
  return compoundFile({
    WordDocument: Buffer.alloc(600, 1),
    [DSI_STREAM]: summaryInformationStream(labelId, opts.unicode ?? true, opts.large ? 5000 : 0),
  });
}

/**
 * A labelled .doc padded to `size` bytes whose DIFAT is crafted. With
 * `repeat`, every padding sector is a DIFAT sector listing FAT sector 0 127 times,
 * chained one to the next with no loop, so a reader that builds the FAT from the
 * list copies one sector about 127 times per sector of file. With `distinct`, a
 * DIFAT chain lists more distinct in-range sectors than a FAT for a file this
 * size could need.
 */
export function craftedDifatDoc(labelId: string, size: number, mode: 'repeat' | 'distinct'): Buffer {
  const base = labelledLegacyDoc(labelId);
  const out = Buffer.alloc(size);
  base.copy(out);
  const sectors = Math.floor(size / 512) - 1;
  const per = 512 / 4 - 1;
  const at = (n: number) => (n + 1) * 512;
  if (mode === 'repeat') {
    const first = Math.ceil(base.length / 512);
    for (let p = first; p < sectors; p++) {
      for (let k = 0; k < per; k++) out.writeUInt32LE(0, at(p) + k * 4);
      out.writeUInt32LE(p === sectors - 1 ? END : p + 1, at(p) + per * 4);
    }
    out.writeUInt32LE(first, 0x44);
  } else {
    const chainLen = Math.ceil(sectors / 128 / per) + 1;
    const first = sectors - chainLen;
    let listed = 1000;
    for (let d = 0; d < chainLen; d++) {
      for (let k = 0; k < per; k++) out.writeUInt32LE(listed++, at(first + d) + k * 4);
      out.writeUInt32LE(d === chainLen - 1 ? END : first + d + 1, at(first + d) + per * 4);
    }
    out.writeUInt32LE(first, 0x44);
  }
  return out;
}

export function unlabelledLegacyDoc(): Buffer {
  return compoundFile({ WordDocument: Buffer.alloc(600, 1), [DSI_STREAM]: Buffer.alloc(200) });
}

// ── PDFs with compressed metadata ──

/** A PDF whose XMP metadata stream is Flate-compressed, so the label is not in the raw bytes. */
export function compressedMetadataPdf(labelId: string | null, filter = '/FlateDecode'): Buffer {
  const xmp = labelId
    ? `<x:xmpmeta><rdf:Description><pdfx:MSIP_Label_${labelId}_Enabled>true</pdfx:MSIP_Label_${labelId}_Enabled></rdf:Description></x:xmpmeta>`
    : '<x:xmpmeta><rdf:Description/></x:xmpmeta>';
  const data = filter === '/FlateDecode' ? deflateSync(Buffer.from(xmp, 'latin1')) : Buffer.from('not decodable here', 'latin1');
  return Buffer.concat([
    Buffer.from(`%PDF-1.7\n1 0 obj\n<< /Type /Metadata /Subtype /XML /Length ${data.length} /Filter ${filter} >>\nstream\n`, 'latin1'),
    data,
    Buffer.from('\nendstream\nendobj\ntrailer << /Root 2 0 R >>\n%%EOF', 'latin1'),
  ]);
}

/** A PDF whose information dictionary sits in a compressed object stream. */
export function objectStreamInfoPdf(labelId: string): Buffer {
  const objects = `3 0 << /Title (Deal) /MSIP_Label_${labelId}_Enabled (true) >>`;
  const data = deflateSync(Buffer.from(objects, 'latin1'));
  return Buffer.concat([
    Buffer.from(`%PDF-1.7\n5 0 obj\n<< /Type /ObjStm /N 1 /First 4 /Length ${data.length} /Filter /FlateDecode /DecodeParms << /Columns 4 >> >>\nstream\r\n`, 'latin1'),
    data,
    Buffer.from('\r\nendstream\nendobj\ntrailer << /Root 2 0 R /Info 3 0 R >>\n%%EOF', 'latin1'),
  ]);
}

/**
 * A one-stream PDF with the stream dictionary written as given (no `<< >>`),
 * plus any extra objects, so a test can spell the dictionary any way PDF allows.
 */
export function pdfWithStream(dictBody: string, data: Buffer, extraObjects = ''): Buffer {
  return Buffer.concat([
    Buffer.from(`%PDF-1.7\n${extraObjects}1 0 obj\n<< ${dictBody} /Length ${data.length} >>\nstream\n`, 'latin1'),
    data,
    Buffer.from('\nendstream\nendobj\ntrailer << /Root 2 0 R >>\n%%EOF', 'latin1'),
  ]);
}

export function labelledXmp(labelId: string): Buffer {
  return Buffer.from(`<x:xmpmeta><rdf:Description><pdfx:MSIP_Label_${labelId}_Enabled>true</pdfx:MSIP_Label_${labelId}_Enabled></rdf:Description></x:xmpmeta>`, 'latin1');
}
