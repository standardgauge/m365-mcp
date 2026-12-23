/**
 * Purview sensitivity label blocking: the label parsers and the LabelGate.
 *
 * Covered:
 *   - labels read from Open XML (custom.xml and LabelInfo.xml), legacy binary
 *     Office (compound file property streams), PDF (raw, and inside compressed
 *     metadata and object streams), the msip_labels header and MIME; encrypted
 *     files and undecodable PDF metadata report unreadable;
 *   - legacy Office files are label-capable, so Graph is asked for their label;
 *   - a name is only a name: a file of any other type, or none, is asked about
 *     through Graph and judged by what its bytes are, so a labelled file renamed
 *     to `.zip`, or an attachment with no extension, is still refused;
 *   - label ids are canonicalised and a non-GUID label entry is refused;
 *   - with no blocked labels the gate makes no Graph call;
 *   - a blocked label refuses a drive file before download, from the label Graph
 *     reports or the label inside the bytes, and audits the label id;
 *   - fail closed: a label-capable file whose label Graph can't read, an
 *     encrypted file with no reported label, an encrypted message with no label,
 *     a failed label read and an unreadable policy all refuse;
 *   - list filters (search hits, folder listings, messages, attachment lists)
 *     drop and audit blocked items and keep the rest, folders included;
 *   - a listed file Graph can't label is judged by its content, read within the
 *     inspection bound;
 *   - a search hit Graph answers with an empty label list for is judged by the
 *     label inside it, within the same bound; a folder listing takes the empty
 *     answer; the index's check trusts it only with a matching token; an unaddressable file is dropped whatever its name; an
 *     attachment list reads raw `$value` bytes within the bound, refusing one
 *     listed over it before any GET;
 *   - no audit row carries content.
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import { deflateSync } from 'node:zlib';
import { GraphError } from '@microsoft/microsoft-graph-client';
import {
  labelledDocx, labelInfoDocx, unlabelledDocx, encryptedOfficeFile, labelledPdf, prefixedPdf, encryptedPdf,
  msipLabelsHeader, labelledMime, zip, compoundFile, labelledLegacyDoc, unlabelledLegacyDoc, DSI_STREAM, craftedDifatDoc, summaryInformationStream,
  compressedMetadataPdf, objectStreamInfoPdf, pdfWithStream, labelledXmp,
} from './fixtures/labelledFiles.js';

const BLOCKED = '5feba255-812e-446a-ac59-a7044ef827b5';
const ALLOWED = 'fa781fdf-68c8-43ec-ae08-c4813deb2144';

const mockLoad = jest.fn<() => Promise<ReadonlySet<string>>>();
jest.mock('../services/labelPolicy.js', () => ({ loadBlockedLabelIds: () => mockLoad() }));
const mockLogAccess = jest.fn();
jest.mock('../services/auditLog.js', () => ({
  logAccess: (e: unknown) => mockLogAccess(e),
  auditActor: (s: { tenantId?: string; userId: string; email: string; deviceLabel?: string }) => ({
    tenantId: s.tenantId, userId: s.userId, userEmail: s.email, deviceLabel: s.deviceLabel,
  }),
}));

import {
  readEmbeddedFileLabels, labelsFromMsipText, isLabelCapableFile, GRAPH_LABEL_EXTENSIONS,
} from '../services/embeddedLabels.js';
import { normalizeLabelId, validateDenyEntryValue } from '../services/denyList.js';
import { DEFAULT_MAX_READ_FILE_BYTES } from '../services/driveFileRead.js';
import { MAX_ATTACHMENT_BYTES } from '../services/mailAttachments.js';
import { LabelGate, SensitivityLabelBlockedError, LABEL_REFUSAL_PREFIX, MSIP_LABELS_PROPERTY_ID } from '../services/sensitivityLabels.js';

// ── A scripted Graph client ──

interface Script {
  extract?: (path: string) => unknown;
  content?: Buffer;
  /** Per-path stream bodies (or an Error to throw); falls back to `content`. */
  stream?: (path: string) => Buffer | Buffer[] | Error | undefined;
  outlook?: (path: string) => unknown;
}

function graphFor(script: Script) {
  const calls: string[] = [];
  const api = (path: string) => {
    const chain = {
      select: () => chain,
      expand: () => chain,
      post: async () => {
        calls.push(`POST ${path}`);
        const r = script.extract?.(path);
        if (r instanceof Error) throw r;
        return r;
      },
      get: async () => {
        calls.push(`GET ${path}`);
        const r = script.outlook?.(path);
        if (r instanceof Error) throw r;
        return r;
      },
      getStream: async () => {
        calls.push(`STREAM ${path}`);
        const body = script.stream?.(path);
        if (body instanceof Error) throw body;
        if (Array.isArray(body)) return Readable.from(body);
        return Readable.from([body ?? script.content ?? Buffer.alloc(0)]);
      },
    };
    return chain;
  };
  return { graph: { api } as never, calls };
}

function graphError(status: number, code: string): GraphError {
  const e = new GraphError(status, `${code} message`);
  e.code = code;
  return e;
}

const extracted = (...ids: string[]) => () => ({ value: { labels: ids.map((sensitivityLabelId) => ({ sensitivityLabelId, assignmentMethod: 'standard' })) } });

function gate(): LabelGate {
  return new LabelGate({
    tenantId: 't1',
    session: { userId: 'u1', email: 'u1@example.com' },
    subject: 'u1',
    operation: 'read_onedrive_file',
    source: 'mcp',
  });
}

const ITEM = '/me/drive/items/item-1';

async function refusal(p: Promise<unknown>): Promise<SensitivityLabelBlockedError> {
  try {
    await p;
  } catch (err) {
    if (err instanceof SensitivityLabelBlockedError) return err;
    throw err;
  }
  throw new Error('expected a sensitivity label refusal');
}

function auditRows(): Array<Record<string, unknown>> {
  return mockLogAccess.mock.calls.map((c) => c[0] as Record<string, unknown>);
}

beforeEach(() => {
  mockLoad.mockReset();
  mockLoad.mockResolvedValue(new Set([BLOCKED]));
  mockLogAccess.mockReset();
});

describe('embedded labels', () => {
  it('reads the label from docProps/custom.xml', () => {
    expect(readEmbeddedFileLabels('a.docx', labelledDocx(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
  });

  it('reads the label from docMetadata/LabelInfo.xml, braces and case normalised', () => {
    expect(readEmbeddedFileLabels('a.xlsx', labelInfoDocx(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
  });

  it('ignores a label marked not enabled', () => {
    const disabled = zip({ 'docProps/custom.xml': `<p name="MSIP_Label_${BLOCKED}_Enabled"><vt:lpwstr>false</vt:lpwstr></p>` });
    expect(readEmbeddedFileLabels('a.docx', disabled)).toEqual({ kind: 'labels', labels: [] });
  });

  it('reports no label for an unlabelled package', () => {
    expect(readEmbeddedFileLabels('a.pptx', unlabelledDocx())).toEqual({ kind: 'labels', labels: [] });
  });

  it('reports an encrypted Office file as unreadable', () => {
    expect(readEmbeddedFileLabels('a.docx', encryptedOfficeFile())).toMatchObject({ kind: 'unreadable' });
  });

  it('reports a truncated package as unreadable', () => {
    expect(readEmbeddedFileLabels('a.docx', labelledDocx(BLOCKED).subarray(0, 40))).toMatchObject({ kind: 'unreadable' });
  });

  it('reads a PDF label from XMP metadata, and an encrypted PDF without one is unreadable', () => {
    expect(readEmbeddedFileLabels('a.pdf', labelledPdf(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', encryptedPdf())).toMatchObject({ kind: 'unreadable' });
  });

  it('reads a legacy Office label from the compound file property stream, codepage or UTF-16, mini or regular sectors', () => {
    expect(readEmbeddedFileLabels('a.doc', labelledLegacyDoc(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.xls', labelledLegacyDoc(BLOCKED, { unicode: false }))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.ppt', labelledLegacyDoc(BLOCKED, { large: true }))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.doc', unlabelledLegacyDoc())).toEqual({ kind: 'labels', labels: [] });
  });

  it('fails closed on a legacy Office file it cannot read, or one protected with no label', () => {
    expect(readEmbeddedFileLabels('a.doc', labelledLegacyDoc(BLOCKED).subarray(0, 700))).toMatchObject({ kind: 'unreadable' });
    expect(readEmbeddedFileLabels('a.doc', compoundFile({ EncryptedPackage: Buffer.alloc(100) }))).toMatchObject({ kind: 'unreadable' });
    expect(readEmbeddedFileLabels('a.doc', compoundFile({ WordDocument: Buffer.alloc(100), [DSI_STREAM]: Buffer.alloc(100) }, ['\u0006DataSpaces'])))
      .toEqual({ kind: 'unreadable', reason: 'protected Office file with no readable label' });
    // An Open XML package saved as .doc is read as one.
    expect(readEmbeddedFileLabels('a.doc', labelledDocx(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
  });

  describe('legacy Office working memory', () => {
    // External memory (Buffers) allocated by one read, garbage included: a parser
    // that copies the same sectors over and over shows here before any GC.
    const grownBy = (read: () => unknown): number => {
      const before = process.memoryUsage().arrayBuffers;
      read();
      return process.memoryUsage().arrayBuffers - before;
    };

    it.each(['repeat', 'distinct'] as const)('refuses a crafted DIFAT (%s) before copying the FAT, and stays blocked', (mode) => {
      const file = craftedDifatDoc(BLOCKED, 10 * 1024 * 1024, mode);
      let result: unknown;
      const grown = grownBy(() => { result = readEmbeddedFileLabels('a.doc', file); });
      expect(grown).toBeLessThan(8 * 1024 * 1024);
      expect(result).toMatchObject({ kind: 'unreadable', reason: expect.stringMatching(/FAT sector/) });
    });

    it('refuses a sector chain that loops back on itself', () => {
      const file = Buffer.from(labelledLegacyDoc(BLOCKED));
      const dirStart = file.readUInt32LE(0x30);
      file.writeUInt32LE(dirStart, 512 + dirStart * 4);
      expect(readEmbeddedFileLabels('a.doc', file)).toMatchObject({ kind: 'unreadable', reason: expect.stringMatching(/broken sector chain/) });
    });

    it('reads the label of a legacy file at the largest size a read permits, in a fraction of its size', () => {
      const cap = Math.max(DEFAULT_MAX_READ_FILE_BYTES, MAX_ATTACHMENT_BYTES);
      // The FAT and DIFAT add 1/128 or so, plus the directory and mini stream.
      const body = Math.floor(((cap - 64 * 1024) * 128) / 129 / 512) * 512;
      const file = compoundFile({ WordDocument: Buffer.alloc(body, 1), [DSI_STREAM]: summaryInformationStream(BLOCKED) });
      expect(file.length).toBeLessThanOrEqual(cap);
      expect(file.length).toBeGreaterThan(cap - 1024 * 1024);
      let result: unknown;
      const grown = grownBy(() => { result = readEmbeddedFileLabels('a.doc', file); });
      expect(result).toEqual({ kind: 'labels', labels: [BLOCKED] });
      expect(grown).toBeLessThan(16 * 1024 * 1024);
    });
  });

  it('reads a PDF label inside a compressed metadata stream or object stream', () => {
    const compressed = compressedMetadataPdf(BLOCKED);
    expect(compressed.toString('latin1')).not.toContain('MSIP_Label_');
    expect(readEmbeddedFileLabels('a.pdf', compressed)).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', objectStreamInfoPdf(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', compressedMetadataPdf(null))).toEqual({ kind: 'labels', labels: [] });
  });

  it('fails closed on a PDF metadata stream it cannot decode', () => {
    expect(readEmbeddedFileLabels('a.pdf', compressedMetadataPdf(BLOCKED, '/LZWDecode'))).toMatchObject({ kind: 'unreadable' });
    const corrupt = Buffer.from(compressedMetadataPdf(BLOCKED).toString('latin1').replace('/FlateDecode >>\nstream\n', '/FlateDecode >>\nstream\nXX'), 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', corrupt)).toMatchObject({ kind: 'unreadable' });
  });

  it('fails closed on an unreadable PDF stream even when another label is visible', () => {
    // codex's round-four reproduction: a visible allowed label plus an /LZWDecode
    // metadata stream that could hide the blocked one.
    const visible = (id: string) => `3 0 obj\n<< /MSIP_Label_${id}_Enabled (true) >>\nendobj\n`;
    const lzw = Buffer.from('compressed bytes');
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Type /Metadata /Subtype /XML /Filter /LZWDecode', lzw, visible(ALLOWED))))
      .toEqual({ kind: 'unreadable', reason: 'PDF stream could not be decoded', labels: [ALLOWED] });
    // The labels found survive every unreadable path, so a blocked one is still named.
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Filter /LZWDecode', lzw, visible(BLOCKED)))).toMatchObject({ kind: 'unreadable', labels: [BLOCKED] });
    const encrypted = Buffer.from(`%PDF-1.7\n${visible(ALLOWED)}trailer << /Root 2 0 R /Encrypt 4 0 R >>\n%%EOF`, 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', encrypted)).toEqual({ kind: 'unreadable', reason: 'encrypted PDF', labels: [ALLOWED] });
    const untokenizable = Buffer.from(`%PDF-1.7\n${visible(ALLOWED)}5 0 obj\n<< /T (unterminated >>\nendobj\n%%EOF`, 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', untokenizable)).toMatchObject({ kind: 'unreadable', labels: [ALLOWED] });
  });

  it('resolves a PDF stream filter given by reference, and fails closed when it cannot', () => {
    const deflated = deflateSync(labelledXmp(BLOCKED));
    const filterObj = '2 0 obj\n/FlateDecode\nendobj\n';
    // codex's round-two reproduction: /Filter as an indirect reference to /FlateDecode.
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Type /Metadata /Subtype /XML /Filter 2 0 R', deflated, filterObj))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Type /Metadata /Filter [2 0 R]', deflated, filterObj))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    for (const dict of [
      '/Type /Metadata /Filter [/FlateDecode /ASCIIHexDecode]',
      '/Type /Metadata /Filter [9 0 R]',
      '/Type /Metadata /Filter /FlateDecode /DecodeParms 3 0 R',
      '/Type /Metadata /Filter /FlateDecode /DecodeParms << /Predictor 2 0 R >>',
      '/Type /Metadata /Filter /FlateDecode /DecodeParms << /Predictor 12 >>',
      '/Type /Metadata /Filter /FlateDecode /DecodeParms << /Predictor 2 >>',
      '/Type /Metadata /F (meta.xml) /Filter /FlateDecode',
      '/Type 4 0 R /Filter /FlateDecode /Foo 2 0 R',
      '/Type /Metadata /Filter /FlateDecode /DecodeParms << /Columns 4 >> /Filter /LZWDecode',
      // Every stream is decoded, not only those whose dictionary says metadata.
      '/Type /XObject /Subtype /Form /Filter /LZWDecode',
      '/Filter /ASCII85Decode',
    ]) expect({ dict, result: readEmbeddedFileLabels('a.pdf', pdfWithStream(dict, Buffer.from('compressed bytes'))) }).toMatchObject({ dict, result: { kind: 'unreadable' } });
  });

  it('finds a compressed PDF label however the stream dictionary is spelled', () => {
    const deflated = deflateSync(labelledXmp(BLOCKED));
    for (const dict of [
      // codex's reproduction: comments between the dictionary's tokens.
      '/Type % comment\n /Metadata /Subtype % comment\n /XML /Filter /FlateDecode',
      '/Type%c\r/Metadata/Subtype%c\n/XML/Filter%c\n/FlateDecode',
      '/Filter % c\n [ % c\n /FlateDecode % c\n ]',
      // A stream that doesn't say what it is, or claims to be something else.
      '/Filter /FlateDecode',
      '/Type /XObject /Subtype /Form /Filter /FlateDecode',
      '/Subtype /Image /Filter /FlateDecode',
    ]) expect({ dict, result: readEmbeddedFileLabels('a.pdf', pdfWithStream(dict, deflated)) }).toEqual({ dict, result: { kind: 'labels', labels: [BLOCKED] } });
  });

  it('undoes a PNG predictor on a Flate stream', () => {
    const xmp = labelledXmp(BLOCKED);
    const columns = 8;
    const padded = Buffer.concat([xmp, Buffer.alloc((columns - (xmp.length % columns)) % columns, 0x20)]);
    const rows: Buffer[] = [];
    for (let r = 0; r * columns < padded.length; r++) {
      const row = padded.subarray(r * columns, (r + 1) * columns);
      const prev = r > 0 ? padded.subarray((r - 1) * columns, r * columns) : Buffer.alloc(columns);
      // PNG "Up" filter, as xref and object streams are often written.
      rows.push(Buffer.concat([Buffer.from([2]), Buffer.from(row.map((b, i) => (b - prev[i]) & 0xff))]));
    }
    const data = deflateSync(Buffer.concat(rows));
    expect(data.toString('latin1')).not.toContain('MSIP_Label_');
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream(`/Type /Metadata /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns ${columns} >>`, data)))
      .toEqual({ kind: 'labels', labels: [BLOCKED] });
  });

  it('passes an unlabelled PDF with images, and fails closed on a PDF it cannot tokenize', () => {
    const jpeg = Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0x28, 0x3e, 0x00, 0xff, 0xd9]);
    const content = deflateSync(Buffer.from('BT /F1 12 Tf (Hello) Tj ET', 'latin1'));
    const pdf = Buffer.concat([
      Buffer.from(`%PDF-1.7\n%\xe2\xe3\xcf\xd3\n2 0 obj\n<< /Type /XObject /Subtype /Image /Filter /DCTDecode /Length ${jpeg.length} >>\nstream\n`, 'latin1'),
      jpeg,
      Buffer.from(`\nendstream\nendobj\n3 0 obj\n<< /Length 4 0 R /Filter /FlateDecode >>\nstream\n`, 'latin1'),
      content,
      Buffer.from(`\nendstream\nendobj\n4 0 obj\n${content.length}\nendobj\ntrailer << /Root 1 0 R /ID [<ab12> <cd34>] >>\n%%EOF`, 'latin1'),
    ]);
    expect(readEmbeddedFileLabels('a.pdf', pdf)).toEqual({ kind: 'labels', labels: [] });
    // An unterminated string, a duplicated key, and a stream the tokenizer never reached.
    expect(readEmbeddedFileLabels('a.pdf', Buffer.from('%PDF-1.7\n1 0 obj\n<< /Title (open >>\nendobj\n%%EOF', 'latin1'))).toMatchObject({ kind: 'unreadable' });
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Filter /FlateDecode /Filter /FlateDecode', content))).toMatchObject({ kind: 'unreadable' });
    const hidden = Buffer.concat([Buffer.from('%PDF-1.7\n1 0 obj\n(a\nstream\n', 'latin1'), content, Buffer.from('\nendstream)\nendobj\n%%EOF', 'latin1')]);
    expect(readEmbeddedFileLabels('a.pdf', hidden)).toMatchObject({ kind: 'unreadable' });
  });

  it('reads PDF names written with # escapes, and counts a label whose value it cannot read', () => {
    const deflated = deflateSync(labelledXmp(BLOCKED));
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Type /M#65tadata /Filter /Fl#61teDecode', deflated))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', pdfWithStream('/Type /Metadata /Filter [ /FlateDecode ] /DecodeParms << /Columns 4 >>', deflated))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    // An escaped key in the information dictionary, with a hex-string value.
    const info = Buffer.from(`%PDF-1.7\n3 0 obj\n<< /MSIP#5fLabel_${BLOCKED}_Enabled <74727565> >>\nendobj\n%%EOF`, 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', info)).toEqual({ kind: 'labels', labels: [BLOCKED] });
    const off = Buffer.from(`%PDF-1.7\n3 0 obj\n<< /MSIP_Label_${BLOCKED}_Enabled (false) >>\nendobj\n%%EOF`, 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', off)).toEqual({ kind: 'labels', labels: [] });
    // An escaped /Encrypt still marks the file encrypted.
    expect(readEmbeddedFileLabels('a.pdf', Buffer.from('%PDF-1.7\ntrailer << /Encr#79pt 9 0 R >>\n%%EOF', 'latin1'))).toMatchObject({ kind: 'unreadable' });
  });

  it('checks every file type Microsoft documents SharePoint extracting a label from', () => {
    // The "uploading a labeled Office document, and then extracting and displaying
    // that sensitivity label" list from
    // https://learn.microsoft.com/purview/sensitivity-labels-sharepoint-onedrive-files#supported-file-types
    const documented = [
      'doc', 'docx', 'docm', 'dot', 'dotx', 'dotm',
      'xls', 'xlt', 'xla', 'xlc', 'xlm', 'xlw', 'xlsx', 'xltx', 'xlsm', 'xltm', 'xlam', 'xlsb',
      'ppt', 'pot', 'pps', 'ppa', 'pptx', 'ppsx', 'ppsxm', 'potx', 'ppam', 'pptm', 'potm', 'ppsm',
    ];
    for (const ext of [...documented, 'pdf', 'mp4']) {
      expect({ ext, capable: isLabelCapableFile(`file.${ext}`) }).toEqual({ ext, capable: true });
      expect({ ext, capable: isLabelCapableFile(`FILE.${ext.toUpperCase()}`) }).toEqual({ ext, capable: true });
      expect(GRAPH_LABEL_EXTENSIONS.has(ext)).toBe(true);
    }
    // A type with no parser here is still judged by its bytes when they are an Office container.
    expect(readEmbeddedFileLabels('a.ppsxm', labelledDocx(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.xlw', labelledLegacyDoc(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.xlm', Buffer.from('BIFF sheet'))).toEqual({ kind: 'not-applicable' });
    expect(readEmbeddedFileLabels('clip.mp4', Buffer.from('....ftypmp42'))).toEqual({ kind: 'not-applicable' });
  });

  it('judges a file with no label-capable name by what its bytes are', () => {
    for (const name of ['report.zip', 'report.bin', 'report', undefined]) {
      expect({ name, r: readEmbeddedFileLabels(name, labelledDocx(BLOCKED)) }).toEqual({ name, r: { kind: 'labels', labels: [BLOCKED] } });
      expect({ name, r: readEmbeddedFileLabels(name, labelledPdf(BLOCKED)) }).toEqual({ name, r: { kind: 'labels', labels: [BLOCKED] } });
      // A preamble ahead of %PDF, which PDF readers accept, doesn't hide the label either.
      expect({ name, r: readEmbeddedFileLabels(name, prefixedPdf(BLOCKED)) }).toEqual({ name, r: { kind: 'labels', labels: [BLOCKED] } });
      expect({ name, r: readEmbeddedFileLabels(name, labelledLegacyDoc(BLOCKED)) }).toEqual({ name, r: { kind: 'labels', labels: [BLOCKED] } });
      expect({ name, r: readEmbeddedFileLabels(name, compoundFile({ EncryptedPackage: Buffer.alloc(100) })) }).toMatchObject({ name, r: { kind: 'unreadable' } });
      expect({ name, r: readEmbeddedFileLabels(name, encryptedPdf()) }).toMatchObject({ name, r: { kind: 'unreadable' } });
    }
    // A video name doesn't hide a document either.
    expect(readEmbeddedFileLabels('clip.mp4', labelledDocx(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    // An ordinary zip archive is not an Office package, and text that mentions %PDF past the first kilobyte is not a PDF.
    expect(readEmbeddedFileLabels('photos.zip', zip({ 'a.jpg': 'jpeg' }))).toEqual({ kind: 'not-applicable' });
    expect(readEmbeddedFileLabels('notes.txt', Buffer.from(`${'x'.repeat(1024)}how to read a %PDF-1.7 header`))).toEqual({ kind: 'not-applicable' });
    // Within the first kilobyte a PDF reader would open it, so it is judged as one: same rule as a .pdf name.
    expect(readEmbeddedFileLabels('report.bin', prefixedPdf(BLOCKED))).toEqual(readEmbeddedFileLabels('report.pdf', prefixedPdf(BLOCKED)));
  });

  it('does not judge file types that carry no label', () => {
    expect(readEmbeddedFileLabels('notes.txt', Buffer.from('MSIP_Label_x'))).toEqual({ kind: 'not-applicable' });
    expect(isLabelCapableFile('notes.txt')).toBe(false);
    expect(isLabelCapableFile('Deal.DOCX')).toBe(true);
    expect(isLabelCapableFile('scan.pdf')).toBe(true);
    for (const legacy of ['old.doc', 'old.XLS', 'old.ppt', 'tpl.dot', 'tpl.xlt', 'show.pps', 'chart.vsd', 'chart.vsdx']) expect(isLabelCapableFile(legacy)).toBe(true);
    // Word saves RTF and HTML as .doc too; neither carries a label.
    expect(readEmbeddedFileLabels('a.doc', Buffer.from('{\\rtf1 hello}'))).toEqual({ kind: 'not-applicable' });
  });

  it('parses the msip_labels header', () => {
    expect(labelsFromMsipText(msipLabelsHeader(BLOCKED.toUpperCase()))).toEqual([BLOCKED]);
    expect(labelsFromMsipText(`MSIP_Label_${BLOCKED}_Enabled=False`)).toEqual([]);
  });
});

describe('label deny entries', () => {
  it('canonicalises label ids', () => {
    expect(normalizeLabelId(`{${BLOCKED.toUpperCase()}}`)).toBe(BLOCKED);
    expect(normalizeLabelId('Confidential')).toBeNull();
  });

  it('refuses a label entry that is not a GUID, and leaves other types alone', () => {
    expect(validateDenyEntryValue('label', 'Highly Confidential')).toHaveProperty('error');
    expect(validateDenyEntryValue('label', ` {${BLOCKED.toUpperCase()}} `)).toEqual({ value: BLOCKED });
    expect(validateDenyEntryValue('mail', 'HR')).toEqual({ value: 'HR' });
  });
});

describe('LabelGate — inactive', () => {
  it('makes no Graph call when no label is blocked', async () => {
    mockLoad.mockResolvedValue(new Set());
    const { graph, calls } = graphFor({ content: Buffer.from('hello'), extract: extracted(BLOCKED) });
    const bytes = await gate().readDriveFile(graph, ITEM, { name: 'a.docx', size: 5 });
    expect(bytes.toString()).toBe('hello');
    expect(calls).toEqual([`STREAM ${ITEM}/content`]);
    await gate().assertOutlookItem(graph, '/me/messages/m1');
    expect(calls).toHaveLength(1);
    expect(mockLogAccess).not.toHaveBeenCalled();
  });
});

describe('LabelGate — drive files', () => {
  it('refuses a file Graph reports with a blocked label, before any byte is pulled', async () => {
    const { graph, calls } = graphFor({ extract: extracted(ALLOWED, BLOCKED.toUpperCase()), content: Buffer.from('secret') });
    const err = await refusal(gate().readDriveFile(graph, ITEM, { name: 'deal.docx' }));
    expect(err.labelId).toBe(BLOCKED);
    expect(err.message.startsWith(LABEL_REFUSAL_PREFIX)).toBe(true);
    expect(calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`]);
    const [row] = auditRows();
    expect(row).toMatchObject({ operation: 'read_onedrive_file', resource: ITEM, result: 'denied', source: 'mcp', reason: `sensitivity label ${BLOCKED} blocked` });
    expect(JSON.stringify(row)).not.toContain('secret');
  });

  it('returns a file whose label is not blocked', async () => {
    const { graph } = graphFor({ extract: extracted(ALLOWED), content: labelledDocx(ALLOWED) });
    const bytes = await gate().readDriveFile(graph, ITEM, { name: 'deal.docx' });
    expect(bytes.length).toBeGreaterThan(0);
    expect(mockLogAccess).not.toHaveBeenCalled();
  });

  it('refuses a file whose own bytes carry a blocked label Graph did not report', async () => {
    const { graph } = graphFor({ extract: extracted(), content: labelledDocx(BLOCKED) });
    expect((await refusal(gate().readDriveFile(graph, ITEM, { name: 'deal.docx' }))).labelId).toBe(BLOCKED);
  });

  it('fails closed when Graph cannot read the label of a label-capable file', async () => {
    const { graph, calls } = graphFor({ extract: () => graphError(423, 'fileDoubleKeyEncrypted'), content: unlabelledDocx() });
    const err = await refusal(gate().readDriveFile(graph, ITEM, { name: 'deal.docx' }));
    expect(err.labelId).toBeNull();
    expect(err.message).toContain('fileDoubleKeyEncrypted');
    expect(calls).toContain(`STREAM ${ITEM}/content`);
    expect(auditRows()[0].reason).toMatch(/^sensitivity label unreadable: .*fileDoubleKeyEncrypted/);
  });

  it('fails closed on an encrypted file Graph reports no label for', async () => {
    const { graph } = graphFor({ extract: extracted(), content: encryptedOfficeFile() });
    expect((await refusal(gate().readDriveFile(graph, ITEM, { name: 'deal.docx' }))).labelId).toBeNull();
  });

  it('returns an encrypted file whose reported label is allowed', async () => {
    const { graph } = graphFor({ extract: extracted(ALLOWED), content: encryptedOfficeFile() });
    await expect(gate().readDriveFile(graph, ITEM, { name: 'deal.docx' })).resolves.toBeInstanceOf(Buffer);
  });

  it('reads a type that carries no label when Graph has no label for it', async () => {
    const { graph, calls } = graphFor({ extract: () => graphError(400, 'notSupported'), content: Buffer.from('plain') });
    await expect(gate().readDriveFile(graph, ITEM, { name: 'notes.txt' })).resolves.toEqual(Buffer.from('plain'));
    expect(calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`, `STREAM ${ITEM}/content`]);
    expect(mockLogAccess).not.toHaveBeenCalled();
  });

  it('refuses a blocked file renamed to an extension that carries no label', async () => {
    // SharePoint keeps the label on the renamed item: refused before a byte is pulled.
    const reported = graphFor({ extract: extracted(BLOCKED), content: labelledDocx(BLOCKED) });
    expect((await refusal(gate().readDriveFile(reported.graph, ITEM, { name: 'report.zip' }))).labelId).toBe(BLOCKED);
    expect(reported.calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`]);
    // Graph has no label for the new name, but the bytes still carry it.
    for (const [name, content] of [['report.zip', labelledDocx(BLOCKED)], ['report.bin', labelledPdf(BLOCKED)], ['report', labelledLegacyDoc(BLOCKED)]] as const) {
      const { graph } = graphFor({ extract: () => graphError(400, 'notSupported'), content });
      expect({ name, labelId: (await refusal(gate().readDriveFile(graph, ITEM, { name }))).labelId }).toEqual({ name, labelId: BLOCKED });
    }
    // A renamed encrypted Office file: its label can't be read, so it is refused.
    const encrypted = graphFor({ extract: extracted(), content: encryptedOfficeFile() });
    expect((await refusal(gate().readDriveFile(encrypted.graph, ITEM, { name: 'report.zip' }))).labelId).toBeNull();
    // An unlabelled document under another name, and a real archive, are returned.
    const clean = graphFor({ extract: () => graphError(400, 'notSupported'), content: unlabelledDocx() });
    await expect(gate().readDriveFile(clean.graph, ITEM, { name: 'report.zip' })).resolves.toBeInstanceOf(Buffer);
    const archive = graphFor({ extract: extracted(), content: zip({ 'a.jpg': 'jpeg' }) });
    await expect(gate().readDriveFile(archive.graph, ITEM, { name: 'photos.zip' })).resolves.toBeInstanceOf(Buffer);
  });

  it('refuses everything while the blocked-label policy cannot be read', async () => {
    mockLoad.mockRejectedValue(new Error('storage down'));
    const { graph, calls } = graphFor({ content: Buffer.from('plain') });
    const err = await refusal(gate().readDriveFile(graph, ITEM, { name: 'notes.txt' }));
    expect(err.message).toContain('policy could not be read');
    expect(calls).toEqual([]);
  });

  it('filters search hits: drops and audits blocked hits and every unaddressable file, whatever its name', async () => {
    const { graph } = graphFor({ extract: (p) => (p.includes('/items/b/') ? extracted(BLOCKED)() : extracted()()) });
    const hits = [{ id: 'a', name: 'ok.docx' }, { id: 'b', name: 'deal.docx' }, { id: 'c', name: 'lost.pdf' }, { id: 'd', name: 'readme.txt' }];
    const kept = await gate().filterDriveItems(graph, hits, (h) => (h.id === 'c' || h.id === 'd' ? null : `/drives/d1/items/${h.id}`), 'search');
    expect(kept.map((h) => h.id)).toEqual(['a']);
    expect(auditRows().map((r) => r.resource)).toEqual(['/drives/d1/items/b', 'item:c', 'item:d']);
  });

  it('judges a renamed listed file by its bounded content when Graph cannot read its label', async () => {
    const notSupported = () => graphError(400, 'notSupported');
    const bodies = new Map<string, Buffer | Buffer[] | Error>([
      ['z', labelledDocx(BLOCKED)],
      ['p', labelledPdf(BLOCKED)],
      ['e', encryptedOfficeFile()],
      ['u', unlabelledDocx()],
      ['k', zip({ 'a.jpg': 'jpeg' })],
      ['t', [Buffer.from('plain text head'), Buffer.from('never read')]],
      ['x', graphError(503, 'serviceNotAvailable')],
    ]);
    const { graph, calls } = graphFor({ extract: notSupported, stream: (p) => bodies.get(p.split('/')[4]) });
    const listing = ['z', 'p', 'e', 'u', 'k', 't', 'x'].map((id) => ({ id, name: id === 't' ? 'notes.txt' : `${id}.zip`, type: 'file' }));
    const kept = await gate().filterDriveItems(graph, listing, (it) => `/drives/d1/items/${it.id}`, 'listing');
    // A blocked label in the bytes, a label that can't be read, or content that can't be read: dropped.
    expect(kept.map((it) => it.id)).toEqual(['u', 'k', 't']);
    expect(auditRows().map((r) => [r.resource, r.reason])).toEqual([
      ['/drives/d1/items/z', `sensitivity label ${BLOCKED} blocked`],
      ['/drives/d1/items/p', `sensitivity label ${BLOCKED} blocked`],
      ['/drives/d1/items/e', expect.stringMatching(/^sensitivity label unreadable: /)],
      ['/drives/d1/items/x', expect.stringMatching(/content could not be read/)],
    ]);
    expect(calls.filter((c) => c.startsWith('STREAM'))).toHaveLength(7);
  });

  it('bounds the content read for a listed file by declared and streamed size', async () => {
    process.env.MAX_READ_FILE_BYTES = '64';
    try {
      const big = Buffer.concat([labelledDocx(BLOCKED), Buffer.alloc(64)]);
      const plainBig = Buffer.alloc(1024, 0x41);
      const bodies = new Map<string, Buffer>([['s', big], ['d', zip({ 'a.jpg': 'j' })], ['q', plainBig]]);
      const { graph } = graphFor({ extract: () => graphError(400, 'notSupported'), stream: (p) => bodies.get(p.split('/')[4]) });
      const listing = [
        { id: 's', name: 's.zip', type: 'file' },            // streamed past the bound
        { id: 'd', name: 'd.zip', type: 'file', size: 4096 }, // declared over the bound
        { id: 'q', name: 'q.bin', type: 'file', size: 1024 }, // over the bound, but its first bytes are no label-capable format
      ];
      const kept = await gate().filterDriveItems(graph, listing, (it) => `/drives/d1/items/${it.id}`, 'listing');
      expect(kept.map((it) => it.id)).toEqual(['q']);
      expect(auditRows().map((r) => r.reason)).toEqual([
        expect.stringMatching(/over the 64-byte limit/),
        expect.stringMatching(/over the 64-byte limit/),
      ]);
    } finally {
      delete process.env.MAX_READ_FILE_BYTES;
    }
  });

  it('asks Graph for the label of a legacy Office file, and refuses on what Graph or the bytes report', async () => {
    const reported = graphFor({ extract: extracted(BLOCKED), content: unlabelledLegacyDoc() });
    expect((await refusal(gate().readDriveFile(reported.graph, ITEM, { name: 'old.xls' }))).labelId).toBe(BLOCKED);
    expect(reported.calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`]);
    const inBytes = graphFor({ extract: extracted(), content: labelledLegacyDoc(BLOCKED) });
    expect((await refusal(gate().readDriveFile(inBytes.graph, ITEM, { name: 'old.doc' }))).labelId).toBe(BLOCKED);
    const clean = graphFor({ extract: extracted(), content: unlabelledLegacyDoc() });
    await expect(gate().readDriveFile(clean.graph, ITEM, { name: 'old.doc' })).resolves.toBeInstanceOf(Buffer);
  });

  it('filters a folder listing: drops blocked files whatever their name, keeps folders without asking Graph', async () => {
    const { graph, calls } = graphFor({
      extract: (p) => (p.includes('/items/b/') || p.includes('/items/z/') ? extracted(BLOCKED)() : p.includes('/items/c/') ? graphError(400, 'notSupported') : extracted()()),
    });
    const listing = [
      { id: 'f', name: 'Board.docx', type: 'folder' },
      { id: 'a', name: 'ok.docx', type: 'file' },
      { id: 'b', name: 'old.doc', type: 'file' },
      { id: 'c', name: 'photo.png', type: 'file' },
      { id: 'z', name: 'renamed.zip', type: 'file' },
    ];
    const kept = await gate().filterDriveItems(graph, listing, (it) => `/me/drive/items/${it.id}`, 'listing');
    expect(kept.map((it) => it.id)).toEqual(['f', 'a', 'c']);
    // photo.png: Graph can't label it, so its first bytes are read to confirm it is no label-capable format.
    expect(calls).toEqual([
      ...['a', 'b', 'c', 'z'].map((id) => `POST /me/drive/items/${id}/extractSensitivityLabels`),
      'STREAM /me/drive/items/c/content',
    ]);
    expect(auditRows().map((r) => r.resource)).toEqual(['/me/drive/items/b', '/me/drive/items/z']);
  });

  it('judges a search hit Graph reports no label for by the label inside it', async () => {
    // Graph answers 200 with an empty list for every file but `a`, whose allowed label it reports.
    const bodies = new Map<string, Buffer | Buffer[] | Error>([
      ['a', labelledDocx(BLOCKED)],
      ['b', labelledDocx(BLOCKED)],
      ['p', labelledPdf(BLOCKED)],
      ['e', encryptedOfficeFile()],
      ['u', unlabelledDocx()],
      ['t', [Buffer.from('plain text head'), Buffer.from('never read')]],
      ['x', graphError(503, 'serviceNotAvailable')],
    ]);
    const { graph, calls } = graphFor({ extract: (p) => (p.includes('/items/a/') ? extracted(ALLOWED)() : extracted()()), stream: (p) => bodies.get(p.split('/')[4]) });
    const names: Record<string, string> = { a: 'a.docx', b: 'b.docx', p: 'p.pdf', e: 'e.docx', u: 'u.docx', t: 'notes.txt', x: 'x.docx' };
    const hits = Object.entries(names).map(([id, name]) => ({ id, name, summary: `text of ${id}` }));
    const kept = await gate().filterDriveItems(graph, hits, (h) => `/drives/d1/items/${h.id}`, 'search');
    // A label Graph reports settles it; an empty answer is checked against the file's own label.
    expect(kept.map((h) => h.id)).toEqual(['a', 'u', 't']);
    expect(calls.filter((c) => c.startsWith('STREAM'))).toEqual(['b', 'p', 'e', 'u', 't', 'x'].map((id) => `STREAM /drives/d1/items/${id}/content`));
    expect(auditRows().map((r) => [r.resource, r.reason])).toEqual([
      ['/drives/d1/items/b', `sensitivity label ${BLOCKED} blocked`],
      ['/drives/d1/items/p', `sensitivity label ${BLOCKED} blocked`],
      ['/drives/d1/items/e', expect.stringMatching(/^sensitivity label unreadable: /)],
      ['/drives/d1/items/x', expect.stringMatching(/reported no label for the file, and its content could not be read/)],
    ]);
    expect(JSON.stringify(auditRows())).not.toContain('text of');
  });

  it('drops a search hit Graph reports no label for that is over the inspection bound', async () => {
    process.env.MAX_READ_FILE_BYTES = '64';
    try {
      const bodies = new Map<string, Buffer>([['s', Buffer.concat([unlabelledDocx(), Buffer.alloc(64)])], ['d', unlabelledDocx()]]);
      const { graph, calls } = graphFor({ extract: extracted(), stream: (p) => bodies.get(p.split('/')[4]) });
      const hits = [
        { id: 's', name: 's.docx' },             // streamed past the bound
        { id: 'd', name: 'd.docx', size: 4096 }, // declared over the bound
      ];
      expect(await gate().filterDriveItems(graph, hits, (h) => `/drives/d1/items/${h.id}`, 'search')).toEqual([]);
      expect(auditRows().map((r) => r.reason)).toEqual([
        expect.stringMatching(/reported no label for the file, and its content is over the 64-byte limit/),
        expect.stringMatching(/reported no label for the file, and its content is over the 64-byte limit/),
      ]);
      expect(calls.filter((c) => c.startsWith('STREAM'))).toHaveLength(2);
    } finally {
      delete process.env.MAX_READ_FILE_BYTES;
    }
  });

  it('takes Graph\'s empty answer for a folder listing, which returns names only', async () => {
    // The documented gap: a file Microsoft hasn't registered a label for is listed by name.
    const { graph, calls } = graphFor({ extract: extracted(), content: labelledDocx(BLOCKED) });
    const listing = [{ id: 'b', name: 'b.docx', type: 'file' }];
    expect((await gate().filterDriveItems(graph, listing, (it) => `/me/drive/items/${it.id}`, 'listing')).map((it) => it.id)).toEqual(['b']);
    expect(calls).toEqual(['POST /me/drive/items/b/extractSensitivityLabels']);
  });

  it('makes no call for a search hit or a listed file when no label is blocked', async () => {
    mockLoad.mockResolvedValue(new Set());
    const { graph, calls } = graphFor({ extract: extracted(), content: labelledDocx(BLOCKED) });
    const items = [{ id: 'b', name: 'b.docx' }];
    for (const kind of ['search', 'listing'] as const) {
      expect(await gate().filterDriveItems(graph, items, (it) => `/drives/d1/items/${it.id}`, kind)).toEqual(items);
    }
    expect(await gate().driveItemVerdict(graph, ITEM, 'b.docx')).toEqual({ kind: 'allowed' });
    expect(calls).toEqual([]);
  });

  it('gives a verdict on a file Graph reports no label for by its own bytes, unless told to trust the answer', async () => {
    const blocked = graphFor({ extract: extracted(), content: labelledDocx(BLOCKED) });
    expect(await gate().driveItemVerdict(blocked.graph, ITEM, 'deal.docx')).toEqual({ kind: 'blocked', labelId: BLOCKED });
    expect(blocked.calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`, `STREAM ${ITEM}/content`]);
    // The caller holds a verdict on these bytes under this policy: Graph's answer stands, nothing is downloaded.
    const trusted = graphFor({ extract: extracted(), content: labelledDocx(BLOCKED) });
    expect(await gate().driveItemVerdict(trusted.graph, ITEM, 'deal.docx', undefined, undefined, true)).toEqual({ kind: 'allowed', contentChecked: false });
    expect(trusted.calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`]);
    // A clean file is allowed with its bytes checked; one Graph labels is allowed on Graph's word.
    const clean = graphFor({ extract: extracted(), content: unlabelledDocx() });
    expect(await gate().driveItemVerdict(clean.graph, ITEM, 'deal.docx')).toEqual({ kind: 'allowed', contentChecked: true });
    const reported = graphFor({ extract: extracted(ALLOWED), content: labelledDocx(BLOCKED) });
    expect(await gate().driveItemVerdict(reported.graph, ITEM, 'deal.docx')).toEqual({ kind: 'allowed', contentChecked: false });
    expect(reported.calls).toEqual([`POST ${ITEM}/extractSensitivityLabels`]);
  });

  it('names one version of one file under one policy with its label-check token', async () => {
    const saved = process.env.MCP_SESSION_HMAC_KEY;
    process.env.MCP_SESSION_HMAC_KEY = 'ab'.repeat(32);
    try {
      const t = await gate().labelCheckToken(ITEM, '2026-12-01T00:00:00Z');
      expect(t).toMatch(/^[0-9a-f]{64}$/);
      expect(await gate().labelCheckToken(ITEM, '2026-12-01T00:00:00Z')).toBe(t);
      expect(await gate().labelCheckToken('/me/drive/items/item-2', '2026-12-01T00:00:00Z')).not.toBe(t);
      expect(await gate().labelCheckToken(ITEM, '2026-12-02T00:00:00Z')).not.toBe(t);
      mockLoad.mockResolvedValue(new Set([BLOCKED, ALLOWED]));
      expect(await gate().labelCheckToken(ITEM, '2026-12-01T00:00:00Z')).not.toBe(t);
      mockLoad.mockRejectedValue(new Error('storage down'));
      expect(await gate().labelCheckToken(ITEM, '2026-12-01T00:00:00Z')).toBeNull();
      mockLoad.mockResolvedValue(new Set([BLOCKED]));
      delete process.env.MCP_SESSION_HMAC_KEY;
      expect(await gate().labelCheckToken(ITEM, '2026-12-01T00:00:00Z')).toBeNull();
    } finally {
      if (saved === undefined) delete process.env.MCP_SESSION_HMAC_KEY;
      else process.env.MCP_SESSION_HMAC_KEY = saved;
    }
  });

  it('checks bytes already in hand for a mail attachment built from a drive file', async () => {
    const { graph } = graphFor({ extract: extracted() });
    await expect(gate().assertDriveBytes(graph, ITEM, 'deal.pdf', labelledPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertDriveBytes(graph, ITEM, 'deal.bin', labelledPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertDriveBytes(graph, ITEM, 'notes.txt', Buffer.from('plain'))).resolves.toBeUndefined();
  });
});

describe('LabelGate — mail and calendar', () => {
  const props = (header?: string, cls?: string) => ({
    id: 'm1',
    singleValueExtendedProperties: [
      ...(header ? [{ id: MSIP_LABELS_PROPERTY_ID.replace('C000', 'c000'), value: header }] : []),
      ...(cls ? [{ id: 'String 0x1a', value: cls }, { id: 'String 0x001A', value: cls }] : []),
    ],
  });

  it('refuses a message whose msip_labels names a blocked label', async () => {
    const { graph } = graphFor({ outlook: () => props(msipLabelsHeader(BLOCKED), 'IPM.Note') });
    const err = await refusal(gate().assertOutlookItem(graph, '/me/messages/m1'));
    expect(err.labelId).toBe(BLOCKED);
    expect(auditRows()[0]).toMatchObject({ resource: '/me/messages/m1', reason: `sensitivity label ${BLOCKED} blocked` });
  });

  it('passes an unlabelled or allowed-label message', async () => {
    const { graph } = graphFor({ outlook: () => props(undefined, 'IPM.Note') });
    await expect(gate().assertOutlookItem(graph, '/me/messages/m1')).resolves.toBeUndefined();
    const allowed = graphFor({ outlook: () => props(msipLabelsHeader(ALLOWED), 'IPM.Note.SMIME') });
    await expect(gate().assertOutlookItem(allowed.graph, '/me/messages/m1')).resolves.toBeUndefined();
  });

  it('fails closed on an encrypted message with no readable label, but not a signed one', async () => {
    const enc = graphFor({ outlook: () => props(undefined, 'IPM.Note.SMIME') });
    expect((await refusal(gate().assertOutlookItem(enc.graph, '/me/messages/m1'))).labelId).toBeNull();
    const rms = graphFor({ outlook: () => props(undefined, 'IPM.Note.rpmsg.Microsoft.Voicemail') });
    await expect(gate().assertOutlookItem(rms.graph, '/me/messages/m1')).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    const signed = graphFor({ outlook: () => props(undefined, 'IPM.Note.SMIME.MultipartSigned') });
    await expect(gate().assertOutlookItem(signed.graph, '/me/messages/m1')).resolves.toBeUndefined();
  });

  it('fails closed when the label read fails, but lets a missing item report itself', async () => {
    const broken = graphFor({ outlook: () => graphError(500, 'ErrorInternalServerError') });
    await expect(gate().assertOutlookItem(broken.graph, '/me/messages/m1')).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    const missing = graphFor({ outlook: () => graphError(404, 'ErrorItemNotFound') });
    await expect(gate().assertOutlookItem(missing.graph, '/me/messages/m1')).rejects.toBeInstanceOf(GraphError);
  });

  it('filters a page of messages and audits each drop', async () => {
    const { graph } = graphFor({
      outlook: (p) => (p.endsWith('/m2') ? props(msipLabelsHeader(BLOCKED)) : p.endsWith('/m3') ? graphError(503, 'x') : props()),
    });
    const kept = await gate().filterOutlookItems(graph, '/users/boss/messages', [{ id: 'm1', preview: 'a' }, { id: 'm2', preview: 'secret' }, { id: 'm3', preview: 'b' }]);
    expect(kept.map((m) => m.id)).toEqual(['m1']);
    expect(auditRows().map((r) => r.resource)).toEqual(['/users/boss/messages/m2', '/users/boss/messages/m3']);
    expect(JSON.stringify(auditRows())).not.toContain('secret');
  });

  it('refuses an attachment by the label inside it', async () => {
    const res = '/me/messages/m1/attachments/a1';
    await expect(gate().assertAttachment(res, { name: 'deal.docx', attachmentType: 'file' }, labelledDocx(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'fwd', attachmentType: 'item' }, labelledMime(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'deal.docx', attachmentType: 'file' }, encryptedOfficeFile())).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'ok.docx', attachmentType: 'file' }, labelledDocx(ALLOWED))).resolves.toBeUndefined();
    await expect(gate().assertAttachment(res, { name: 'photo.png', attachmentType: 'file' }, Buffer.from('png'))).resolves.toBeUndefined();
    // A labelled document attached as .bin or with no extension still carries its label.
    await expect(gate().assertAttachment(res, { name: 'deal.bin', attachmentType: 'file' }, labelledDocx(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'scan', attachmentType: 'file' }, labelledPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'scan', attachmentType: 'file' }, prefixedPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { attachmentType: 'file' }, encryptedOfficeFile())).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'old.doc', attachmentType: 'file' }, labelledLegacyDoc(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'scan.pdf', attachmentType: 'file' }, compressedMetadataPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'scan.pdf', attachmentType: 'file' }, compressedMetadataPdf(BLOCKED, '/LZWDecode'))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
  });

  it('refuses a PDF attachment with a visible allowed label and a stream it cannot decode', async () => {
    const lzw = Buffer.from('compressed bytes');
    const visible = (id: string) => `3 0 obj\n<< /MSIP_Label_${id}_Enabled (true) >>\nendobj\n`;
    await expect(gate().assertAttachment('/me/messages/m1/attachments/a1', { name: 'decoy.pdf', attachmentType: 'file' },
      pdfWithStream('/Type /Metadata /Subtype /XML /Filter /LZWDecode', lzw, visible(ALLOWED)))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment('/me/messages/m1/attachments/a2', { name: 'known.pdf', attachmentType: 'file' },
      pdfWithStream('/Filter /LZWDecode', lzw, visible(BLOCKED)))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    expect(auditRows().map((r) => [r.resource, r.reason])).toEqual([
      ['/me/messages/m1/attachments/a1', 'sensitivity label unreadable: the item\'s sensitivity label could not be read: PDF stream could not be decoded'],
      ['/me/messages/m1/attachments/a2', `sensitivity label ${BLOCKED} blocked`],
    ]);
  });

  it('filters an attachment list by each attachment\'s own label, fetching every file whatever its name', async () => {
    const bodies = new Map<string, Buffer | Error>([
      ['a1', labelledDocx(BLOCKED)],
      ['a2', labelledPdf(ALLOWED)],
      ['a3', Buffer.from('png')],
      ['a5', labelledMime(BLOCKED)],
      ['a6', graphError(500, 'ErrorInternalServerError')],
      ['a7', labelledPdf(BLOCKED)],
    ]);
    const { graph, calls } = graphFor({ stream: (p) => bodies.get(p.split('/')[5]) });
    const listed = [
      { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a1', name: 'deal.docx' },
      { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a2', name: 'ok.pdf' },
      { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a3', name: 'photo.png' },
      { '@odata.type': '#microsoft.graph.referenceAttachment', id: 'a4', name: 'link.docx' },
      { '@odata.type': '#microsoft.graph.itemAttachment', id: 'a5', name: 'Fwd' },
      { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a6', name: 'broken.xlsx' },
      { '@odata.type': '#microsoft.graph.fileAttachment', id: 'a7', name: 'scan' },
    ];
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', listed);
    expect(kept.map((a) => a.id)).toEqual(['a2', 'a3', 'a4']);
    // Raw bytes from $value only: no attachment GET (which would carry base64 contentBytes), nothing for the link.
    expect(calls).toEqual(['a1', 'a2', 'a3', 'a5', 'a6', 'a7'].map((id) => `STREAM /me/messages/m1/attachments/${id}/$value`));
    expect(auditRows().map((r) => [r.resource, r.reason])).toEqual([
      ['/me/messages/m1/attachments/a1', `sensitivity label ${BLOCKED} blocked`],
      ['/me/messages/m1/attachments/a5', `sensitivity label ${BLOCKED} blocked`],
      ['/me/messages/m1/attachments/a6', expect.stringMatching(/^sensitivity label unreadable: .*could not be read/)],
      ['/me/messages/m1/attachments/a7', `sensitivity label ${BLOCKED} blocked`],
    ]);
  });

  it('judges a listed attachment whose PDF header sits behind a preamble, even when it streams in small chunks', async () => {
    const pdf = prefixedPdf(BLOCKED);
    const chunked = Array.from({ length: Math.ceil(pdf.length / 3) }, (_, i) => pdf.subarray(i * 3, i * 3 + 3));
    const { graph } = graphFor({ stream: (p) => (p.split('/')[5] === 'pre' ? chunked : Buffer.from('hello')) });
    const file = '#microsoft.graph.fileAttachment';
    const kept = await gate().filterAttachments(graph, '/me/messages/m1', [
      { '@odata.type': file, id: 'pre', name: 'scan', size: pdf.length },
      { '@odata.type': file, id: 'txt', name: 'hi.txt', size: 5 },
    ]);
    expect(kept.map((a) => a.id)).toEqual(['txt']);
    expect(auditRows().map((r) => [r.resource, r.reason])).toEqual([['/me/messages/m1/attachments/pre', `sensitivity label ${BLOCKED} blocked`]]);
  });

  it('bounds an attachment list\'s inspection by listed size before any GET, and by streamed size', async () => {
    process.env.MAX_READ_FILE_BYTES = '64';
    try {
      const bodies = new Map<string, Buffer | Buffer[]>([
        ['big', [Buffer.from('%PDF-1.7 '), Buffer.alloc(100)]],
        ['bigplain', [Buffer.alloc(16, 0x41), Buffer.alloc(100)]],
        ['renamed', labelledDocx(BLOCKED)],
        ['small', Buffer.from('hello')],
      ]);
      const { graph, calls } = graphFor({ stream: (p) => bodies.get(p.split('/')[5]) });
      const file = '#microsoft.graph.fileAttachment';
      const listed = [
        { '@odata.type': file, id: 'declared', name: 'deal.docx', size: 10_000 },             // listed over: refused, never fetched
        { '@odata.type': '#microsoft.graph.itemAttachment', id: 'item', name: 'Fwd', size: 10_000 }, // likewise
        { '@odata.type': file, id: 'big', name: 'scan', size: 10 },                           // listed small, streams past the bound
        { '@odata.type': file, id: 'renamed', name: 'report.bin', size: 10_000 },             // label-capable bytes, listed over
        { '@odata.type': file, id: 'bigplain', name: 'video.bin', size: 10_000 },             // first bytes are no label-capable format
        { '@odata.type': file, id: 'small', name: 'hi.txt', size: 5 },
      ];
      const kept = await gate().filterAttachments(graph, '/me/messages/m1', listed);
      expect(kept.map((a) => a.id)).toEqual(['bigplain', 'small']);
      expect(calls.some((c) => c.includes('/declared/') || c.includes('/item/'))).toBe(false);
      expect(auditRows().map((r) => [r.resource, r.reason])).toEqual(['declared', 'item', 'big', 'renamed'].map((id) => [
        `/me/messages/m1/attachments/${id}`, expect.stringMatching(/over the 64-byte limit/),
      ]));
    } finally {
      delete process.env.MAX_READ_FILE_BYTES;
    }
  });
});
