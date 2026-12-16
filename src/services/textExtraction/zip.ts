/**
 * A bounded zip reader for Open XML packages (docx, pptx, xlsx).
 *
 * Runs inside the extraction child process. It reads the central directory and
 * inflates only the parts the caller asks for, and it never trusts the archive
 * to say how much it will expand:
 *
 *   - An entry's declared uncompressed size must be within the per-entry cap,
 *     and the running total of everything read must stay within the total cap,
 *     before a byte is inflated.
 *   - Inflation is capped at the declared size (`maxOutputLength`), so an entry
 *     that claims 1 KB and expands to 1 GB fails at 1 KB rather than at the cap.
 *     A size mismatch either way is malformed.
 *   - Zip64, encryption, duplicate names, more entries than the cap, and any
 *     compression method other than stored or deflate are refused.
 *
 * Together these bound a decompression bomb by the caps, whatever ratio it uses.
 */

import { inflateRawSync } from 'node:zlib';

export class ZipError extends Error {
  constructor(message: string, readonly code: 'malformed' | 'limits' | 'encrypted' | 'unsupported') {
    super(message);
    this.name = 'ZipError';
  }
}

export interface ZipLimits {
  maxEntries: number;
  maxEntryBytes: number;
  maxTotalBytes: number;
}

interface Entry {
  flags: number;
  method: number;
  compressedSize: number;
  size: number;
  localOffset: number;
}

const EOCD = 0x06054b50;
const CENTRAL = 0x02014b50;
const LOCAL = 0x04034b50;

export class ZipArchive {
  private totalRead = 0;

  private constructor(
    private readonly buf: Buffer,
    private readonly entries: ReadonlyMap<string, Entry>,
    private readonly limits: ZipLimits,
  ) {}

  static open(buf: Buffer, limits: ZipLimits): ZipArchive {
    if (buf.length < 22) throw new ZipError('too short to be a zip archive', 'malformed');
    // The end-of-central-directory record is the last 22 bytes plus a comment of up to 64 KiB.
    let eocd = -1;
    for (let p = buf.length - 22; p >= Math.max(0, buf.length - 22 - 0xffff); p--) {
      if (buf.readUInt32LE(p) === EOCD) {
        eocd = p;
        break;
      }
    }
    if (eocd === -1) throw new ZipError('no end of central directory', 'malformed');
    const count = buf.readUInt16LE(eocd + 10);
    const cdSize = buf.readUInt32LE(eocd + 12);
    const cdOffset = buf.readUInt32LE(eocd + 16);
    if (count === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) throw new ZipError('zip64 archives are not supported', 'unsupported');
    if (count > limits.maxEntries) throw new ZipError(`more than ${limits.maxEntries} entries`, 'limits');
    if (cdOffset + cdSize > eocd) throw new ZipError('central directory out of bounds', 'malformed');

    const entries = new Map<string, Entry>();
    let p = cdOffset;
    for (let i = 0; i < count; i++) {
      if (p + 46 > eocd || buf.readUInt32LE(p) !== CENTRAL) throw new ZipError('bad central directory entry', 'malformed');
      const nameLen = buf.readUInt16LE(p + 28);
      const extraLen = buf.readUInt16LE(p + 30);
      const commentLen = buf.readUInt16LE(p + 32);
      if (p + 46 + nameLen > eocd) throw new ZipError('central directory entry out of bounds', 'malformed');
      const name = buf.toString('utf8', p + 46, p + 46 + nameLen);
      const entry: Entry = {
        flags: buf.readUInt16LE(p + 8),
        method: buf.readUInt16LE(p + 10),
        compressedSize: buf.readUInt32LE(p + 20),
        size: buf.readUInt32LE(p + 24),
        localOffset: buf.readUInt32LE(p + 42),
      };
      if (entry.compressedSize === 0xffffffff || entry.size === 0xffffffff || entry.localOffset === 0xffffffff) {
        throw new ZipError('zip64 entries are not supported', 'unsupported');
      }
      // Two entries with one name would let what a reader sees depend on which it picks.
      if (entries.has(name)) throw new ZipError('duplicate entry name', 'malformed');
      entries.set(name, entry);
      p += 46 + nameLen + extraLen + commentLen;
    }
    return new ZipArchive(buf, entries, limits);
  }

  has(name: string): boolean {
    return this.entries.has(name);
  }

  names(): string[] {
    return [...this.entries.keys()];
  }

  /** The entry's bytes, or undefined when there is no such entry. */
  read(name: string): Buffer | undefined {
    const e = this.entries.get(name);
    if (!e) return undefined;
    if (e.flags & 0x1) throw new ZipError('encrypted entry', 'encrypted');
    if (e.size > this.limits.maxEntryBytes) throw new ZipError(`an entry expands past ${this.limits.maxEntryBytes} bytes`, 'limits');
    if (this.totalRead + e.size > this.limits.maxTotalBytes) throw new ZipError(`entries expand past ${this.limits.maxTotalBytes} bytes in total`, 'limits');

    const p = e.localOffset;
    if (p + 30 > this.buf.length || this.buf.readUInt32LE(p) !== LOCAL) throw new ZipError('bad local header', 'malformed');
    const start = p + 30 + this.buf.readUInt16LE(p + 26) + this.buf.readUInt16LE(p + 28);
    const end = start + e.compressedSize;
    if (end > this.buf.length) throw new ZipError('entry data out of bounds', 'malformed');
    const data = this.buf.subarray(start, end);

    let out: Buffer;
    if (e.method === 0) {
      if (e.compressedSize !== e.size) throw new ZipError('stored entry size mismatch', 'malformed');
      out = Buffer.from(data);
    } else if (e.method === 8) {
      if (e.size === 0) {
        out = Buffer.alloc(0);
      } else {
        try {
          out = inflateRawSync(data, { maxOutputLength: e.size });
        } catch {
          // Corrupt data, or more output than the entry declared.
          throw new ZipError('entry does not inflate to its declared size', 'malformed');
        }
        if (out.length !== e.size) throw new ZipError('entry does not inflate to its declared size', 'malformed');
      }
    } else {
      throw new ZipError(`compression method ${e.method} is not supported`, 'unsupported');
    }
    this.totalRead += out.length;
    return out;
  }
}
