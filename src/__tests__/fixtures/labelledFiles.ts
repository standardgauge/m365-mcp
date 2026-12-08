/**
 * Byte fixtures for the sensitivity label tests: minimal Open XML packages,
 * PDFs and MIME carrying (or hiding) a Purview label.
 */
import { deflateRawSync } from 'node:zlib';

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
