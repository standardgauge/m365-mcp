/**
 * Purview sensitivity label blocking: the label parsers and the LabelGate.
 *
 * Covered:
 *   - labels read from Open XML (custom.xml and LabelInfo.xml), PDF, the
 *     msip_labels header and MIME; encrypted files report unreadable;
 *   - a PDF label inside a compressed metadata stream or object stream is read,
 *     and a PDF with a stream that can't be decoded or located is unreadable;
 *   - label ids are canonicalised and a non-GUID label entry is refused;
 *   - with no blocked labels the gate makes no Graph call;
 *   - a blocked label refuses a drive file before download, from the label Graph
 *     reports or the label inside the bytes, and audits the label id;
 *   - fail closed: a label-capable file whose label Graph can't read, an
 *     encrypted file with no reported label, an encrypted message with no label,
 *     a failed label read and an unreadable policy all refuse;
 *   - list filters drop and audit blocked items and keep the rest;
 *   - no audit row carries content.
 */

import { jest } from '@jest/globals';
import { Readable } from 'node:stream';
import { deflateSync } from 'node:zlib';
import { GraphError } from '@microsoft/microsoft-graph-client';
import {
  labelledDocx, labelInfoDocx, unlabelledDocx, encryptedOfficeFile, labelledPdf, encryptedPdf,
  compressedXmpPdf, objectStreamPdf, compressedUnlabelledPdf, pdfWithStreams,
  msipLabelsHeader, labelledMime, zip,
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
  readEmbeddedFileLabels, labelsFromMsipText, isLabelCapableFile,
} from '../services/embeddedLabels.js';
import { normalizeLabelId, validateDenyEntryValue } from '../services/denyList.js';
import { LabelGate, SensitivityLabelBlockedError, LABEL_REFUSAL_PREFIX, MSIP_LABELS_PROPERTY_ID } from '../services/sensitivityLabels.js';

// ── A scripted Graph client ──

interface Script {
  extract?: (path: string) => unknown;
  content?: Buffer;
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
        return Readable.from([script.content ?? Buffer.alloc(0)]);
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

  it('reads a PDF label from a compressed XMP stream and from a compressed object stream', () => {
    expect(readEmbeddedFileLabels('a.pdf', compressedXmpPdf(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(readEmbeddedFileLabels('a.pdf', objectStreamPdf(BLOCKED))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    // The label is not in the raw bytes, so a raw scan alone would miss it.
    expect(objectStreamPdf(BLOCKED).toString('latin1')).not.toContain('MSIP_Label');
    expect(readEmbeddedFileLabels('a.pdf', compressedUnlabelledPdf())).toEqual({ kind: 'labels', labels: [] });
  });

  it('reads a PDF label through ASCII85, ASCIIHex and RunLength filters, a chain, a wrong /Length, and UTF-16', () => {
    const info = Buffer.from(`<< /MSIP_Label_${BLOCKED}_Enabled (true) >>`, 'latin1');
    const a85 = (b: Buffer): Buffer => {
      let out = '';
      for (let i = 0; i < b.length; i += 4) {
        const chunk = Buffer.alloc(4); b.copy(chunk, 0, i, i + 4);
        let v = chunk.readUInt32BE(0); const d: string[] = [];
        for (let k = 0; k < 5; k++) { d.unshift(String.fromCharCode((v % 85) + 33)); v = Math.floor(v / 85); }
        out += d.join('').slice(0, Math.min(4, b.length - i) + 1);
      }
      return Buffer.from(`${out}~>`, 'latin1');
    };
    const rl = (b: Buffer): Buffer => Buffer.concat([Buffer.from([b.length - 1]), b, Buffer.from([128])]);
    const read = (dict: string, data: Buffer, opts?: { lengthless?: boolean }): unknown =>
      readEmbeddedFileLabels('a.pdf', pdfWithStreams([{ dict, data }], opts));
    expect(read('/Type /ObjStm /Filter /ASCII85Decode', a85(info))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(read('/Type /ObjStm /Filter /ASCIIHexDecode', Buffer.from(`${info.toString('hex')}>`))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(read('/Type /ObjStm /Filter /RunLengthDecode', rl(info))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(read('/Type /ObjStm /Filter [/ASCIIHexDecode /FlateDecode]', Buffer.from(`${deflateSync(info).toString('hex')}>`))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    expect(read('/Type /ObjStm /Filter /FlateDecode /Length 3 0 R', deflateSync(info), { lengthless: true })).toEqual({ kind: 'labels', labels: [BLOCKED] });
    const utf16 = Buffer.from(`\ufeff<x:xmpmeta><pdfx:MSIP_Label_${BLOCKED}_Enabled>true</pdfx:MSIP_Label_${BLOCKED}_Enabled></x:xmpmeta>`, 'utf16le');
    expect(read('/Type /Metadata /Subtype /XML /Filter /FlateDecode', deflateSync(utf16))).toEqual({ kind: 'labels', labels: [BLOCKED] });
    const hexTrue = Buffer.from(`<< /MSIP_Label_${BLOCKED}_Enabled <74727565> >>`, 'latin1');
    expect(read('/Type /ObjStm /Filter /FlateDecode', deflateSync(hexTrue))).toEqual({ kind: 'labels', labels: [BLOCKED] });
  });

  it('skips image data and cross-reference streams', () => {
    const pdf = pdfWithStreams([
      { dict: '/Type /XObject /Subtype /Image /Filter /DCTDecode', data: Buffer.from([0xff, 0xd8, 0xff, 0xe0, 0x00]) },
      { dict: '/Filter /JBIG2Decode', data: Buffer.from([0x97, 0x4a]) },
      { dict: '/Type /XRef /Filter /FlateDecode /DecodeParms << /Columns 4 /Predictor 12 >>', data: Buffer.from([1, 2, 3]) },
    ]);
    expect(readEmbeddedFileLabels('a.pdf', pdf)).toEqual({ kind: 'labels', labels: [] });
  });

  it('reports a PDF as unreadable when any stream that could hold a label cannot be read', () => {
    const read = (dict: string, data: Buffer): unknown => readEmbeddedFileLabels('a.pdf', pdfWithStreams([{ dict, data }]));
    // An encoding this reader doesn't implement.
    expect(read('/Type /ObjStm /Filter /LZWDecode', Buffer.from([0x80, 0x0b, 0x60]))).toMatchObject({ kind: 'unreadable' });
    expect(read('/Type /ObjStm /Filter /Crypt', Buffer.from('x'))).toMatchObject({ kind: 'unreadable' });
    expect(read('/Type /ObjStm /Filter 4 0 R', deflateSync(Buffer.from('x')))).toMatchObject({ kind: 'unreadable' });
    // A predictor on a stream that isn't a cross-reference stream.
    expect(read('/Type /ObjStm /Filter /FlateDecode /DecodeParms << /Predictor 12 /Columns 5 >>', deflateSync(Buffer.from('x')))).toMatchObject({ kind: 'unreadable' });
    // Corrupt compressed data.
    expect(read('/Type /ObjStm /Filter /FlateDecode', Buffer.from('not deflate at all'))).toMatchObject({ kind: 'unreadable' });
    // A stream with no end, and a stream the reader can't locate.
    const open = Buffer.from('%PDF-1.7\n1 0 obj << /Filter /FlateDecode >> stream\nxx', 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', open)).toMatchObject({ kind: 'unreadable' });
    const orphan = Buffer.from('%PDF-1.7\n1 0 obj\n[ << /Filter /FlateDecode >> ] stream\nxx\nendstream\nendobj\n%%EOF', 'latin1');
    expect(readEmbeddedFileLabels('a.pdf', orphan)).toMatchObject({ kind: 'unreadable' });
  });

  it('reports an encrypted PDF as unreadable even with a label in clear text', () => {
    const pdf = pdfWithStreams([{ dict: '/Type /Metadata /Subtype /XML', data: Buffer.from(`<pdfx:MSIP_Label_${ALLOWED}_Enabled>true</pdfx:MSIP_Label_${ALLOWED}_Enabled>`) }], { trailer: '/Encrypt 9 0 R ' });
    expect(readEmbeddedFileLabels('a.pdf', pdf)).toMatchObject({ kind: 'unreadable', reason: 'encrypted PDF' });
  });

  it('does not judge file types that carry no label', () => {
    expect(readEmbeddedFileLabels('notes.txt', Buffer.from('MSIP_Label_x'))).toEqual({ kind: 'not-applicable' });
    expect(isLabelCapableFile('notes.txt')).toBe(false);
    expect(isLabelCapableFile('Deal.DOCX')).toBe(true);
    expect(isLabelCapableFile('scan.pdf')).toBe(true);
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

  it('reads a type that carries no label without asking Graph', async () => {
    const { graph, calls } = graphFor({ extract: () => graphError(400, 'notSupported'), content: Buffer.from('plain') });
    await expect(gate().readDriveFile(graph, ITEM, { name: 'notes.txt' })).resolves.toEqual(Buffer.from('plain'));
    expect(calls).toEqual([`STREAM ${ITEM}/content`]);
  });

  it('refuses everything while the blocked-label policy cannot be read', async () => {
    mockLoad.mockRejectedValue(new Error('storage down'));
    const { graph, calls } = graphFor({ content: Buffer.from('plain') });
    const err = await refusal(gate().readDriveFile(graph, ITEM, { name: 'notes.txt' }));
    expect(err.message).toContain('policy could not be read');
    expect(calls).toEqual([]);
  });

  it('filters search hits: drops and audits blocked or unaddressable label-capable hits, keeps the rest', async () => {
    const { graph } = graphFor({ extract: (p) => (p.includes('/items/b/') ? extracted(BLOCKED)() : extracted()()) });
    const hits = [{ id: 'a', name: 'ok.docx' }, { id: 'b', name: 'deal.docx' }, { id: 'c', name: 'lost.pdf' }, { id: 'd', name: 'readme.txt' }];
    const kept = await gate().filterDriveItems(graph, hits, (h) => (h.id === 'c' || h.id === 'd' ? null : `/drives/d1/items/${h.id}`));
    expect(kept.map((h) => h.id)).toEqual(['a', 'd']);
    expect(auditRows().map((r) => r.resource)).toEqual(['/drives/d1/items/b', 'item:c']);
  });

  it('checks bytes already in hand for a mail attachment built from a drive file', async () => {
    const { graph } = graphFor({ extract: extracted() });
    await expect(gate().assertDriveBytes(graph, ITEM, 'deal.pdf', labelledPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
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
  });

  it('refuses a PDF attachment whose blocked label is in a compressed stream, or whose streams cannot be read', async () => {
    // Graph reports no label for an attachment, so the bytes are the only check.
    const res = '/me/messages/m1/attachments/a1';
    await expect(gate().assertAttachment(res, { name: 'deal.pdf', attachmentType: 'file' }, objectStreamPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'deal.pdf', attachmentType: 'file' }, compressedXmpPdf(BLOCKED))).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    const lzw = pdfWithStreams([{ dict: '/Type /ObjStm /Filter /LZWDecode', data: Buffer.from([0x80, 0x0b, 0x60]) }]);
    await expect(gate().assertAttachment(res, { name: 'deal.pdf', attachmentType: 'file' }, lzw)).rejects.toBeInstanceOf(SensitivityLabelBlockedError);
    await expect(gate().assertAttachment(res, { name: 'ok.pdf', attachmentType: 'file' }, objectStreamPdf(ALLOWED))).resolves.toBeUndefined();
    await expect(gate().assertAttachment(res, { name: 'plain.pdf', attachmentType: 'file' }, compressedUnlabelledPdf())).resolves.toBeUndefined();
    expect(auditRows().map((r) => r.reason)).toEqual([
      `sensitivity label ${BLOCKED} blocked`,
      `sensitivity label ${BLOCKED} blocked`,
      expect.stringContaining('sensitivity label unreadable: '),
    ]);
  });
});
