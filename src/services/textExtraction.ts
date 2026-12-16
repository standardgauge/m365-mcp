/**
 * Text extraction for `format: "text"` on read_file, read_onedrive_file and
 * get_attachments: readable text out of Word, PowerPoint, Excel and PDF files
 * instead of their bytes as base64.
 *
 * The callers run it on bytes the sensitivity label gate has already released,
 * never before. Files are untrusted input, and this server holds every signed-in
 * user's refresh token, so the parsers never run in the request process. Each
 * extraction is a short-lived child process (textExtraction/child.ts):
 *
 *   - Started with an empty environment, so it holds no secret, key, token or
 *     connection string; under the Node permission model with read access to its
 *     own code and pdf.js's package directory only, and no write access, child
 *     processes, worker threads or native addons; and with code generation from
 *     strings disallowed.
 *   - Given the file on stdin and nothing else. Its only output is one JSON line.
 *   - Killed with SIGKILL when it runs past TEXT_EXTRACT_TIMEOUT_MS, when its
 *     resident memory passes TEXT_EXTRACT_MAX_MEMORY_MB (sampled from /proc,
 *     because a decompression bomb inside a PDF grows buffers outside the V8
 *     heap where a heap limit can't see them), or when it writes more output than
 *     the character cap allows. Its OOM score is raised so that under memory
 *     pressure the kernel takes it before the server.
 *
 * Inside the child, Open XML zips are read with per-entry and total expansion
 * caps (zip.ts), XML with DTDs refused (xml.ts), and PDF with pdf.js (pdf.ts).
 * The threat model, docs/threat-model.md section 12, carries the full reasoning.
 */

import { spawn } from 'node:child_process';
import { existsSync, readFileSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { ToolCallError } from './toolCallError.js';

export type TextFormat = 'docx' | 'pptx' | 'xlsx' | 'pdf';

const EXTENSIONS: ReadonlyMap<string, TextFormat> = new Map([
  ['docx', 'docx'], ['pptx', 'pptx'], ['xlsx', 'xlsx'], ['pdf', 'pdf'],
]);

const MIME_TYPES: ReadonlyMap<string, TextFormat> = new Map([
  ['application/vnd.openxmlformats-officedocument.wordprocessingml.document', 'docx'],
  ['application/vnd.openxmlformats-officedocument.presentationml.presentation', 'pptx'],
  ['application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'xlsx'],
  ['application/pdf', 'pdf'],
]);

/** The format to extract, from the file name's extension, else its MIME type; null when neither is one of the four. */
export function textFormatOf(name: string | undefined | null, mimeType: string | undefined | null): TextFormat | null {
  const dot = name ? name.lastIndexOf('.') : -1;
  const ext = name && dot !== -1 ? name.slice(dot + 1).toLowerCase() : '';
  const byExt = EXTENSIONS.get(ext);
  if (byExt) return byExt;
  const mime = (mimeType ?? '').split(';')[0].trim().toLowerCase();
  return MIME_TYPES.get(mime) ?? null;
}

const SUPPORTED_SUMMARY = 'Word (.docx), PowerPoint (.pptx), Excel (.xlsx) and PDF';
const RAW_HINT = 'Call again without format to get the raw bytes.';

export type TextExtractionFailure = 'too-large' | 'not-format' | 'malformed' | 'encrypted' | 'limits' | 'unsupported' | 'timeout' | 'memory' | 'busy' | 'unavailable' | 'internal';

/** A clean refusal: the message is written for the agent and names no file content. */
export class TextExtractionError extends ToolCallError {
  constructor(readonly code: TextExtractionFailure, message: string) {
    super(`${message} ${RAW_HINT}`);
    this.name = 'TextExtractionError';
  }
}

/** Raised by callers for a `format: "text"` request on a file of another type. */
export function unsupportedFormatError(name: string | undefined, mimeType: string): TextExtractionError {
  return new TextExtractionError('unsupported', `Text extraction supports ${SUPPORTED_SUMMARY}; "${name ?? 'this file'}" is ${mimeType}.`);
}

// ── Limits ──

export interface TextExtractionLimits {
  maxInputBytes: number;
  maxChars: number;
  timeoutMs: number;
  maxMemoryMb: number;
  concurrency: number;
  maxZipEntries: number;
  maxZipEntryBytes: number;
  maxZipTotalBytes: number;
}

export const DEFAULT_LIMITS: Readonly<TextExtractionLimits> = {
  maxInputBytes: 20 * 1024 * 1024,
  maxChars: 1_000_000,
  timeoutMs: 20_000,
  maxMemoryMb: 320,
  concurrency: 1,
  maxZipEntries: 10_000,
  maxZipEntryBytes: 32 * 1024 * 1024,
  maxZipTotalBytes: 128 * 1024 * 1024,
};

/** A positive integer from the environment, or the default; a typo never removes a limit. */
function envInt(name: string, fallback: number): number {
  // eslint-disable-next-line security/detect-object-injection -- name is one of the constant TEXT_EXTRACT_* keys below
  const raw = (process.env[name] ?? '').trim();
  if (raw === '') return fallback;
  const n = Number(raw);
  if (!/^\d+$/.test(raw) || !Number.isSafeInteger(n) || n === 0) {
    console.error(`[textExtraction] Ignoring invalid ${name}=${JSON.stringify(raw)}; using ${fallback}`);
    return fallback;
  }
  return n;
}

export function textExtractionLimits(): TextExtractionLimits {
  return {
    ...DEFAULT_LIMITS,
    maxInputBytes: envInt('TEXT_EXTRACT_MAX_INPUT_BYTES', DEFAULT_LIMITS.maxInputBytes),
    maxChars: envInt('TEXT_EXTRACT_MAX_CHARS', DEFAULT_LIMITS.maxChars),
    timeoutMs: envInt('TEXT_EXTRACT_TIMEOUT_MS', DEFAULT_LIMITS.timeoutMs),
    maxMemoryMb: envInt('TEXT_EXTRACT_MAX_MEMORY_MB', DEFAULT_LIMITS.maxMemoryMb),
    concurrency: envInt('TEXT_EXTRACT_CONCURRENCY', DEFAULT_LIMITS.concurrency),
  };
}

// ── Concurrency ──

/** Waiters beyond this many are refused at once rather than queued. */
const MAX_WAITERS_PER_SLOT = 4;
let running = 0;
const waiters: Array<() => void> = [];

async function acquire(limits: TextExtractionLimits): Promise<() => void> {
  const release = (): void => {
    const next = waiters.shift();
    if (next) next();
    else running--;
  };
  if (running < limits.concurrency) {
    running++;
    return release;
  }
  if (waiters.length >= limits.concurrency * MAX_WAITERS_PER_SLOT) {
    throw new TextExtractionError('busy', 'Text extraction is busy on this server; try again shortly.');
  }
  return new Promise((resolve, reject) => {
    const grant = (): void => {
      clearTimeout(timer);
      resolve(release);
    };
    const timer = setTimeout(() => {
      const i = waiters.indexOf(grant);
      if (i !== -1) waiters.splice(i, 1);
      reject(new TextExtractionError('busy', 'Text extraction is busy on this server; try again shortly.'));
    }, limits.timeoutMs);
    waiters.push(grant);
  });
}

// ── The child ──

/** pdf.js's package root, resolved once from this server's own dependencies. */
let pdfjsDirCache: string | undefined;
function pdfjsDir(): string {
  pdfjsDirCache ??= dirname(require.resolve('pdfjs-dist/package.json'));
  return pdfjsDirCache;
}

function looksLike(format: TextFormat, bytes: Buffer): boolean {
  if (format === 'pdf') return bytes.subarray(0, 1024).includes('%PDF-');
  // An Open XML package is a zip. An encrypted Office file is an OLE compound file and fails here.
  return bytes.length >= 4 && bytes.readUInt32LE(0) === 0x04034b50;
}

/** Resident set size of a process in bytes, from /proc; null when it can't be read. */
function residentBytes(pid: number): number | null {
  try {
    // eslint-disable-next-line security/detect-non-literal-fs-filename -- pid is the child's numeric pid from spawn
    const status = readFileSync(`/proc/${pid}/status`, 'utf8');
    const m = /^VmRSS:\s+(\d+)\s+kB/m.exec(status);
    return m ? Number(m[1]) * 1024 : null;
  } catch {
    return null;
  }
}

const WATCH_INTERVAL_MS = 25;

export interface ExtractedText {
  text: string;
  truncated: boolean;
  format: TextFormat;
  /** Pages for a PDF, slides for a presentation, worksheets for a workbook, 1 for a document. */
  units: number;
}

interface ChildOutcome {
  stdout: string;
  exitCode: number | null;
  killedFor: 'timeout' | 'memory' | 'output' | null;
}

function runChild(script: string, config: object, input: Buffer, limits: TextExtractionLimits): Promise<ChildOutcome> {
  const pdfjs = pdfjsDir();
  const args = [
    '--permission',
    `--allow-fs-read=${dirname(script)}`,
    `--allow-fs-read=${join(pdfjs, 'legacy', 'build')}`,
    `--allow-fs-read=${join(pdfjs, 'cmaps')}`,
    `--allow-fs-read=${join(pdfjs, 'standard_fonts')}`,
    '--disallow-code-generation-from-strings',
    `--max-old-space-size=${Math.max(32, Math.floor(limits.maxMemoryMb * 0.75))}`,
    script,
    JSON.stringify(config),
  ];
  return new Promise((resolve) => {
    const child = spawn(process.execPath, args, { env: {}, stdio: ['pipe', 'pipe', 'ignore'], windowsHide: true });
    let killedFor: ChildOutcome['killedFor'] = null;
    const kill = (reason: NonNullable<ChildOutcome['killedFor']>): void => {
      if (killedFor) return;
      killedFor = reason;
      child.kill('SIGKILL');
    };

    if (child.pid !== undefined) {
      try {
        // Raising a child's OOM score needs no privilege. Best effort: the watchdog below is the bound.
        // eslint-disable-next-line security/detect-non-literal-fs-filename -- pid is the child's numeric pid from spawn
        writeFileSync(`/proc/${child.pid}/oom_score_adj`, '1000');
      } catch {
        // not Linux, or /proc not writable; the watchdog still applies
      }
    }
    const memoryCap = limits.maxMemoryMb * 1024 * 1024;
    const watch = setInterval(() => {
      if (child.pid === undefined || child.exitCode !== null) return;
      // No reading means the process is already exiting (a zombie has no VmRSS);
      // extractText checked up front that /proc exists on this platform.
      const rss = residentBytes(child.pid);
      if (rss !== null && rss > memoryCap) kill('memory');
    }, WATCH_INTERVAL_MS);
    const timer = setTimeout(() => kill('timeout'), limits.timeoutMs);

    const maxStdout = limits.maxChars * 6 + 4096;
    const chunks: Buffer[] = [];
    let stdoutBytes = 0;
    child.stdout.on('data', (chunk: Buffer) => {
      stdoutBytes += chunk.length;
      if (stdoutBytes > maxStdout) kill('output');
      else chunks.push(chunk);
    });
    // The child may die before it has read all of stdin; that shows in its exit, not here.
    child.stdin.on('error', () => undefined);
    child.stdin.end(input);

    let settled = false;
    const finish = (exitCode: number | null): void => {
      if (settled) return;
      settled = true;
      clearInterval(watch);
      clearTimeout(timer);
      resolve({ stdout: Buffer.concat(chunks).toString('utf8'), exitCode, killedFor });
    };
    child.on('error', () => finish(null));
    child.on('close', (code) => finish(code));
  });
}

const FAILURE_MESSAGES: ReadonlyMap<string, (format: TextFormat, limits: TextExtractionLimits) => string> = new Map([
  ['malformed', (f: TextFormat) => `Text extraction failed: the file is not a readable ${f} file.`],
  ['encrypted', () => 'Text extraction failed: the file is encrypted or password protected.'],
  ['limits', () => 'Text extraction failed: the file expands past the extraction limits (a decompression bomb, or too large to extract).'],
  ['unsupported', (f: TextFormat) => `Text extraction failed: the file uses a ${f} feature the extractor does not support.`],
  ['timeout', (_f: TextFormat, l: TextExtractionLimits) => `Text extraction stopped after ${l.timeoutMs} ms (TEXT_EXTRACT_TIMEOUT_MS).`],
  ['memory', (_f: TextFormat, l: TextExtractionLimits) => `Text extraction stopped: the parser passed ${l.maxMemoryMb} MiB of memory (TEXT_EXTRACT_MAX_MEMORY_MB).`],
  ['internal', () => 'Text extraction failed unexpectedly.'],
]);

function failure(code: TextExtractionFailure, format: TextFormat, limits: TextExtractionLimits, startedAt: number, detail?: string): TextExtractionError {
  // One line per failure for operators: the class and the error type, never the file's name or content.
  console.warn(`[textExtraction] ${format} failed: ${code}${detail ? ` (${detail})` : ''} after ${Date.now() - startedAt} ms`);
  const message = FAILURE_MESSAGES.get(code)?.(format, limits) ?? 'Text extraction failed.';
  return new TextExtractionError(code, message);
}

export interface ExtractOptions {
  /** The compiled child entry point. Tests point this at a transpiled copy. */
  childScript?: string;
  limits?: TextExtractionLimits;
}

/**
 * Extract readable text from `bytes`. Call only with bytes the label gate has
 * released. Throws TextExtractionError, a ToolCallError, for every failure.
 */
export async function extractText(bytes: Buffer, format: TextFormat, name: string | undefined, opts: ExtractOptions = {}): Promise<ExtractedText> {
  const limits = opts.limits ?? textExtractionLimits();
  if (bytes.length > limits.maxInputBytes) {
    throw new TextExtractionError('too-large', `"${name ?? 'the file'}" is ${bytes.length} bytes, over the ${limits.maxInputBytes}-byte limit for text extraction (TEXT_EXTRACT_MAX_INPUT_BYTES).`);
  }
  if (!looksLike(format, bytes)) {
    throw new TextExtractionError('not-format', `Text extraction failed: "${name ?? 'the file'}" is named or typed as ${format}, but its bytes are not a ${format} file${format === 'pdf' ? '' : ' (an encrypted Office file is not a zip)'}.`);
  }
  // The memory bound is the watchdog; without /proc there is none, so refuse rather than run unbounded.
  if (!existsSync('/proc/self/status')) {
    throw new TextExtractionError('unavailable', 'Text extraction is not available on this server (it needs Linux /proc to bound the parser\'s memory).');
  }
  const script = opts.childScript ?? join(__dirname, 'textExtraction', 'child.js');

  const release = await acquire(limits);
  const startedAt = Date.now();
  try {
    const outcome = await runChild(script, {
      format,
      maxChars: limits.maxChars,
      maxEntries: limits.maxZipEntries,
      maxEntryBytes: limits.maxZipEntryBytes,
      maxTotalBytes: limits.maxZipTotalBytes,
      pdfjsDir: pdfjsDir(),
    }, bytes, limits);
    if (outcome.killedFor === 'timeout' || outcome.killedFor === 'memory') throw failure(outcome.killedFor, format, limits, startedAt);
    if (outcome.killedFor) throw failure('internal', format, limits, startedAt, outcome.killedFor);
    if (outcome.exitCode !== 0) throw failure('internal', format, limits, startedAt, `exit ${outcome.exitCode}`);
    let result: { ok: boolean; text?: unknown; truncated?: unknown; units?: unknown; code?: unknown; name?: unknown };
    try {
      result = JSON.parse(outcome.stdout) as typeof result;
    } catch {
      throw failure('internal', format, limits, startedAt, 'unparseable result');
    }
    if (!result.ok) {
      const code = typeof result.code === 'string' && FAILURE_MESSAGES.has(result.code) ? (result.code as TextExtractionFailure) : 'internal';
      throw failure(code, format, limits, startedAt, typeof result.name === 'string' ? result.name.slice(0, 64) : undefined);
    }
    return {
      text: typeof result.text === 'string' ? result.text : '',
      truncated: result.truncated === true,
      format,
      units: typeof result.units === 'number' ? result.units : 0,
    };
  } finally {
    release();
  }
}
