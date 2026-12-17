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
 *   - the index's per-item budget: text under INDEX_ITEM_MAX_CHARS cuts exactly
 *     as cutChunks cuts it; text over it cuts only its opening, the same way
 *     every time, never past the budget and never splitting a surrogate pair.
 */

import { CHUNK_MAX_CHARS, CHUNK_TARGET_CHARS, CHUNKER_VERSION, contentVersionOf, cutChunks, cutIndexChunks, INDEX_ITEM_MAX_CHARS, normalizeText } from '../services/indexChunks.js';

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
});

describe('cutIndexChunks, the per-item budget', () => {
  it('cuts text under the budget exactly as cutChunks does', () => {
    expect(cutIndexChunks(DOCUMENT)).toEqual({ chunks: cutChunks(DOCUMENT), truncated: false });
    expect(cutIndexChunks(DOCUMENT, true)).toEqual({ chunks: cutChunks(DOCUMENT), truncated: true });
  });

  it('cuts only the opening of text over the budget, the same way every time', () => {
    const paragraphs: string[] = [];
    for (let i = 0; paragraphs.join('\n\n').length < INDEX_ITEM_MAX_CHARS * 3; i++) paragraphs.push(paragraph(i, 90));
    const big = paragraphs.join('\n\n');
    const first = cutIndexChunks(big);
    expect(first).toEqual(cutIndexChunks(big));
    expect(first.truncated).toBe(true);
    const total = first.chunks.reduce((n, c) => n + c.text.length, 0);
    expect(total).toBeLessThanOrEqual(INDEX_ITEM_MAX_CHARS);
    // Every chunk but the last is a chunk of the whole text.
    const whole = cutChunks(big);
    expect(first.chunks.slice(0, -1)).toEqual(whole.slice(0, first.chunks.length - 1));
  });

  it('never splits a surrogate pair at the budget', () => {
    const text = `${'a'.repeat(INDEX_ITEM_MAX_CHARS - 1)}\u{1F600}tail`;
    const { chunks, truncated } = cutIndexChunks(text);
    expect(truncated).toBe(true);
    const last = chunks[chunks.length - 1].text;
    expect(last.endsWith('a')).toBe(true);
    expect(chunks.every((c) => !/[\ud800-\udbff]$/.test(c.text))).toBe(true);
  });
});
