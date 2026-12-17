/**
 * Clean text cut into numbered chunks, the same way every time.
 *
 * An outside index stores vectors for chunks of an item and, when it answers a
 * question, names the item and the chunk number. The server then reads the
 * item live and cuts it again to find that chunk. That only works if the two
 * cuts agree, so the cut here is a pure function of the text: no clock, no
 * randomness, no locale, no dependence on how Graph happened to encode line
 * ends or accents. The same text gives the same chunks on any replica, in any
 * order, on any day.
 *
 * The rules are versioned. CHUNKER_VERSION goes into every content version, so
 * a change to the rules changes every item's version and the index re-embeds
 * rather than mixing chunks cut two ways. Change the rules only together with
 * the version.
 */

import { createHash } from 'node:crypto';

/** Bump whenever a rule below changes the chunks any text produces. */
export const CHUNKER_VERSION = 'c1';

/** A chunk closes once adding the next paragraph would take it past this many characters (about 400 tokens). */
export const CHUNK_TARGET_CHARS = 1600;

/** No chunk is longer than this. A paragraph or sentence past it is cut. */
export const CHUNK_MAX_CHARS = 2000;

export interface TextChunk {
  /** 0, 1, 2 and so on, in reading order. */
  number: number;
  text: string;
}

// Characters that render as nothing and differ between two copies of the same text.
const INVISIBLE = /[\u00ad\u200b\u200c\u200d\u2060\ufeff]/g;
// Every horizontal space, including no-break and the typographic spaces, becomes one ASCII space.
const HORIZONTAL_SPACE = /[\t\v\f \u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]+/g;

/**
 * The canonical form of a text: NFC, `\n` line ends, invisible characters
 * removed, runs of spaces as one, lines trimmed, at most one blank line in a
 * row, and nothing at either end. Two texts that differ only in those ways
 * cut to the same chunks.
 */
export function normalizeText(text: string): string {
  return text
    .normalize('NFC')
    .replace(/\r\n?|[\u2028\u2029\u0085]/g, '\n')
    .replace(INVISIBLE, '')
    .replace(HORIZONTAL_SPACE, ' ')
    .split('\n')
    .map((line) => line.trim())
    .join('\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

/** True when cutting at `at` would split a surrogate pair. */
function splitsPair(text: string, at: number): boolean {
  const code = text.charCodeAt(at - 1);
  return code >= 0xd800 && code <= 0xdbff;
}

/**
 * Cut a run of text with no paragraph break into pieces of at most
 * CHUNK_MAX_CHARS, at the last space before the limit where there is one in
 * the second half of the piece, else at the limit itself.
 */
function hardCut(text: string): string[] {
  const out: string[] = [];
  let rest = text;
  while (rest.length > CHUNK_MAX_CHARS) {
    let at = rest.lastIndexOf(' ', CHUNK_MAX_CHARS);
    if (at < CHUNK_MAX_CHARS / 2) {
      at = CHUNK_MAX_CHARS;
      if (splitsPair(rest, at)) at--;
    }
    out.push(rest.slice(0, at).trim());
    rest = rest.slice(at).trim();
  }
  if (rest) out.push(rest);
  return out.filter(Boolean);
}

/** Sentences, each keeping its closing punctuation. A text with none is one sentence. */
function sentences(paragraph: string): string[] {
  return paragraph.split(/(?<=[.!?\u3002\uff01\uff1f])\s+/).filter(Boolean);
}

/** Pack pieces into chunks of up to CHUNK_TARGET_CHARS, joined by `sep`. */
function pack(pieces: string[], sep: string): string[] {
  const out: string[] = [];
  let current = '';
  for (const piece of pieces) {
    if (current && current.length + sep.length + piece.length > CHUNK_TARGET_CHARS) {
      out.push(current);
      current = piece;
    } else {
      current = current ? `${current}${sep}${piece}` : piece;
    }
  }
  if (current) out.push(current);
  return out;
}

/** A paragraph too long for one chunk, as pieces no longer than CHUNK_MAX_CHARS. */
function cutParagraph(paragraph: string): string[] {
  const parts = sentences(paragraph).flatMap((s) => (s.length > CHUNK_MAX_CHARS ? hardCut(s) : [s]));
  return pack(parts, ' ').flatMap((p) => (p.length > CHUNK_MAX_CHARS ? hardCut(p) : [p]));
}

/**
 * Cut `text` into numbered chunks. The text is normalised first
 * (normalizeText). Paragraphs, split at blank lines, are kept whole and packed
 * together up to CHUNK_TARGET_CHARS. A paragraph longer than CHUNK_MAX_CHARS
 * is cut at sentence ends, and a sentence longer than that at a space. Chunks
 * don't overlap. Empty or blank text has no chunks.
 */
export function cutChunks(text: string): TextChunk[] {
  const clean = normalizeText(text);
  if (!clean) return [];
  const pieces: string[] = [];
  for (const paragraph of clean.split('\n\n')) {
    if (paragraph.length > CHUNK_MAX_CHARS) pieces.push(...cutParagraph(paragraph));
    else pieces.push(paragraph);
  }
  // Long paragraphs were already cut to size; packing never joins past the target.
  return pack(pieces, '\n\n').map((t, number) => ({ number, text: t }));
}

/**
 * Most characters of an item's source text looked at: a mail body as Graph
 * returns it, HTML included, or a text file as decoded. Anything past this is
 * not read, so cleaning and normalising never work on more than this.
 */
export const INDEX_ITEM_MAX_SOURCE_CHARS = 2_000_000;

/** Most characters of normalised text indexed for one item: about 50 chunks. */
export const INDEX_ITEM_MAX_CHARS = 100_000;

/** The first `max` characters of `text`, one fewer where the cut would split a surrogate pair. */
export function headOf(text: string, max: number): string {
  if (text.length <= max) return text;
  return text.slice(0, splitsPair(text, max) ? max - 1 : max);
}

/**
 * An item's chunks under the index's per-item budget. Only the first
 * INDEX_ITEM_MAX_CHARS characters of the normalised text are cut, so an
 * oversized item is indexed by its opening and `truncated` says so. The cap is
 * a pure function of the text, like the cut, so the live read gets the same
 * chunks by calling this too. Text under the cap cuts exactly as cutChunks
 * cuts it. The caller caps the source first (INDEX_ITEM_MAX_SOURCE_CHARS),
 * before any cleaning, and passes on whether it did.
 */
export function cutIndexChunks(text: string, sourceTruncated = false): { chunks: TextChunk[]; truncated: boolean } {
  const clean = normalizeText(text);
  if (clean.length <= INDEX_ITEM_MAX_CHARS) return { chunks: cutChunks(clean), truncated: sourceTruncated };
  return { chunks: cutChunks(headOf(clean, INDEX_ITEM_MAX_CHARS)), truncated: true };
}

/**
 * The version of an item's content: CHUNKER_VERSION and a SHA-256 of its
 * chunks. The same chunks always give the same version, and any change to the
 * text or to the rules gives a new one.
 */
export function contentVersionOf(chunks: readonly TextChunk[]): string {
  const hash = createHash('sha256');
  for (const c of chunks) {
    hash.update(`${c.number}\u0000${c.text}\u0000`);
  }
  return `${CHUNKER_VERSION}:${hash.digest('hex')}`;
}
