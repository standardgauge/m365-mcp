/**
 * The chunker an outside index and the live read share (indexChunks.ts).
 *
 * Covered:
 *   - cutting the same text twice gives the same chunks and the same content
 *     version, and so does text that differs only in line ends, Unicode form,
 *     invisible characters or spacing;
 *   - paragraphs are kept whole and packed up to the target; a long paragraph
 *     is cut at sentence ends and a long sentence at a space; no chunk passes
 *     the maximum and no surrogate pair is split;
 *   - no word is lost or reordered, and chunks are numbered 0, 1, 2 in order;
 *   - any change to the text changes the content version; blank text has no
 *     chunks;
 *   - two different lists of chunks never share a content version, even when
 *     chunk text carries what looks like the framing between chunks, or lone
 *     surrogates that UTF-8 would encode alike.
 */

import { CHUNK_MAX_CHARS, CHUNK_TARGET_CHARS, CHUNKER_VERSION, contentVersionOf, cutChunks, normalizeText } from '../services/indexChunks.js';

/** A deterministic paragraph of `words` words, distinct per seed. */
function paragraph(seed: number, words: number): string {
  const out: string[] = [];
  for (let i = 0; i < words; i++) out.push(`w${seed}x${i}`);
  // A sentence end every 12 words.
  return out.map((w, i) => ((i + 1) % 12 === 0 ? `${w}.` : w)).join(' ');
}

const DOCUMENT = [paragraph(1, 40), paragraph(2, 300), paragraph(3, 10), paragraph(4, 700), paragraph(5, 25)].join('\n\n');

function words(text: string): string[] {
  return text.split(/\s+/).filter(Boolean);
}

describe('cutChunks', () => {
  it('cuts the same text the same way every time', () => {
    const first = cutChunks(DOCUMENT);
    const second = cutChunks(DOCUMENT);
    expect(second).toEqual(first);
    expect(contentVersionOf(second)).toBe(contentVersionOf(first));
    expect(first.length).toBeGreaterThan(3);
  });

  it('gives the same chunks for text that differs only in encoding or spacing', () => {
    const base = 'Café résumé.\n\nSecond   paragraph\there.\n\n\n\nThird.';
    const variants = [
      base.replace(/\n/g, '\r\n'),
      base.normalize('NFD'),
      base.replace('Second', 'Sec​ond').replace('Third', '﻿Third'),
      base.replace(/ /g, ' '),
      `  \n${base}\n\n  `,
    ];
    const expected = cutChunks(base);
    for (const v of variants) expect(cutChunks(v)).toEqual(expected);
    expect(expected.map((c) => c.text)).toEqual(['Café résumé.\n\nSecond paragraph here.\n\nThird.']);
  });

  it('numbers chunks 0, 1, 2 in reading order and loses no word', () => {
    const chunks = cutChunks(DOCUMENT);
    expect(chunks.map((c) => c.number)).toEqual(chunks.map((_c, i) => i));
    expect(chunks.flatMap((c) => words(c.text))).toEqual(words(normalizeText(DOCUMENT)));
  });

  it('keeps every chunk within the maximum, and short paragraphs whole', () => {
    const chunks = cutChunks(DOCUMENT);
    for (const c of chunks) expect(c.text.length).toBeLessThanOrEqual(CHUNK_MAX_CHARS);
    // Paragraph 3 is short: it sits whole inside one chunk.
    expect(chunks.some((c) => c.text.includes(paragraph(3, 10)))).toBe(true);
  });

  it('packs short paragraphs together up to the target', () => {
    const short = Array.from({ length: 30 }, (_v, i) => paragraph(100 + i, 8)).join('\n\n');
    const chunks = cutChunks(short);
    expect(chunks.length).toBeGreaterThan(1);
    for (const c of chunks.slice(0, -1)) {
      expect(c.text.length).toBeLessThanOrEqual(CHUNK_TARGET_CHARS);
      expect(c.text.split('\n\n').length).toBeGreaterThan(1);
    }
  });

  it('cuts a long paragraph at sentence ends', () => {
    const chunks = cutChunks(paragraph(9, 700));
    expect(chunks.length).toBeGreaterThan(1);
    for (const c of chunks.slice(0, -1)) expect(c.text.endsWith('.')).toBe(true);
  });

  it('cuts a sentence with no end at a space, and never inside a surrogate pair', () => {
    const run = Array.from({ length: 900 }, (_v, i) => `t${i}`).join(' ');
    for (const c of cutChunks(run)) expect(c.text.length).toBeLessThanOrEqual(CHUNK_MAX_CHARS);
    expect(cutChunks(run).flatMap((c) => words(c.text))).toEqual(words(run));

    const emoji = '😀'.repeat(CHUNK_MAX_CHARS); // no spaces: a cut at the limit would land mid-pair
    const chunks = cutChunks(emoji);
    expect(chunks.map((c) => c.text).join('')).toBe(emoji);
    for (const c of chunks) {
      expect(c.text.length).toBeLessThanOrEqual(CHUNK_MAX_CHARS);
      expect(c.text).toBe(c.text.normalize('NFC'));
      expect(/^[\udc00-\udfff]|[\ud800-\udbff]$/.test(c.text)).toBe(false);
    }
  });

  it('has no chunks for blank text', () => {
    expect(cutChunks('')).toEqual([]);
    expect(cutChunks(' \n\n\t​ ')).toEqual([]);
  });
});

describe('contentVersionOf', () => {
  it('names the rules and changes with any change to the text', () => {
    const v = contentVersionOf(cutChunks(DOCUMENT));
    expect(v.startsWith(`${CHUNKER_VERSION}:`)).toBe(true);
    expect(v.length).toBeLessThanOrEqual(256);
    expect(contentVersionOf(cutChunks(DOCUMENT.replace('w3x0', 'w3x0!')))).not.toBe(v);
    expect(contentVersionOf([])).toBe(contentVersionOf([]));
  });

  it('does not let one chunk carrying NULs hash the same as two chunks', () => {
    // The collision the old NUL-delimited framing allowed: one chunk
    // whose text holds the delimiter, a number and the delimiter again.
    const x = 'x'.repeat(1000);
    const y = 'y'.repeat(700);
    const two = cutChunks(`${x}\n\n${y}`);
    expect(two).toEqual([{ number: 0, text: x }, { number: 1, text: y }]);
    const one = cutChunks(`${x}\u00001\u0000${y}`);
    expect(one).toHaveLength(1);
    expect(one[0].text).toBe(`${x}\u00001\u0000${y}`);
    expect(contentVersionOf(one)).not.toBe(contentVersionOf(two));
    // Moving text across a boundary changes the version too.
    expect(contentVersionOf([{ number: 0, text: 'ab' }, { number: 1, text: 'c' }]))
      .not.toBe(contentVersionOf([{ number: 0, text: 'a' }, { number: 1, text: 'bc' }]));
  });

  it("does not let one chunk's text pass for another chunk's number or length", () => {
    const pairs: Array<[{ number: number; text: string }[], { number: number; text: string }[]]> = [
      [[{ number: 0, text: 'a:1:b' }], [{ number: 0, text: 'a' }, { number: 1, text: 'b' }]],
      [[{ number: 0, text: 'ab' }], [{ number: 0, text: 'a' }, { number: 0, text: 'b' }]],
      [[{ number: 1, text: '2:x' }], [{ number: 12, text: 'x' }]],
      [[{ number: 0, text: '' }], []],
    ];
    for (const [a, b] of pairs) expect(contentVersionOf(a)).not.toBe(contentVersionOf(b));
  });

  it('tells lone surrogates apart', () => {
    expect(contentVersionOf([{ number: 0, text: 'a\ud800' }])).not.toBe(contentVersionOf([{ number: 0, text: 'a\ud801' }]));
    expect(contentVersionOf([{ number: 0, text: 'a\ud800' }])).not.toBe(contentVersionOf([{ number: 0, text: 'a\ufffd' }]));
  });
});
