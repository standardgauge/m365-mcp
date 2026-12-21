/**
 * The tag list reader, name matching and version digests (tagList.ts).
 *
 * Covered:
 *
 *   - settings: off unless SEARCH_BY_MEANING_TAGS_ENABLED is `true`; on with
 *     no location is on, and every read is then unavailable;
 *   - reading: pages followed only on Graph's own host and only so far, an
 *     unnumbered entry left out, a malformed or shared-number entry left out
 *     for a question and making the whole list unreadable for the sync copy,
 *     a failed or over-long read never partial;
 *   - matching: a name or other name as whole words in a question, ignoring
 *     case and punctuation; names given resolved ignoring case and extra
 *     spaces, and a name on no entry passed in reported as given;
 *   - digests: keyed, so a different key gives a different digest; the names
 *     digest blind to case, spacing and order; the list digest changing with
 *     any field; the list update in the shape the index takes.
 */

import { jest } from '@jest/globals';
import {
  describeListUpdate, listDigest, MAX_TAG_ENTRIES, namesDigest, normalizeName, readTagList, resolveTagNames, tagDigestKey,
  tagSettings, tagsInQuestion, TAG_COLUMNS, type TagEntry,
} from '../services/tagList.js';

const LOCATION = { siteId: 'fabrikam.sharepoint.com,5a1e0004,0004', listId: 'b3f0c6de-2a41-4c55-9d1e-7a0d4c1e0001' };
const KEY = Buffer.alloc(32, 7);

function fields(number: unknown, name = `Entry ${String(number)}`, extra: Record<string, unknown> = {}): { fields: Record<string, unknown> } {
  return { fields: { [TAG_COLUMNS.number]: number, [TAG_COLUMNS.name]: name, [TAG_COLUMNS.type]: 'deal', [TAG_COLUMNS.description]: '', ...extra } };
}

type FakeGraph = { api: jest.Mock<(path: string) => Record<string, unknown>>; paths: string[] };

/** A Graph client whose list answers the pages given, in order, and records each path asked for. */
function graphOf(pages: Array<Record<string, unknown> | Error>): FakeGraph {
  const paths: string[] = [];
  let i = 0;
  const api = jest.fn((path: string) => {
    paths.push(path);
    const chain: Record<string, unknown> = {};
    for (const m of ['expand', 'top', 'select']) chain[m] = () => chain;
    chain.option = () => chain;
    chain.get = async () => {
      const page = pages[i++];
      if (page instanceof Error) throw page;
      return page;
    };
    return chain;
  });
  return { api, paths };
}

const read = (g: FakeGraph, mode: 'caller' | 'whole') => readTagList(g as never, LOCATION, mode);

describe('settings', () => {
  it.each([undefined, '', 'false', '1', 'yes'])('SEARCH_BY_MEANING_TAGS_ENABLED=%p is off', (value) => {
    expect(tagSettings({ SEARCH_BY_MEANING_TAGS_ENABLED: value, SEARCH_BY_MEANING_TAG_LIST_SITE_ID: 's', SEARCH_BY_MEANING_TAG_LIST_ID: 'l' })).toEqual({ enabled: false, location: null });
  });

  it('is on with its location', () => {
    expect(tagSettings({ SEARCH_BY_MEANING_TAGS_ENABLED: 'TRUE', SEARCH_BY_MEANING_TAG_LIST_SITE_ID: ' s ', SEARCH_BY_MEANING_TAG_LIST_ID: 'l' })).toEqual({ enabled: true, location: { siteId: 's', listId: 'l' } });
  });

  it('is on with no location, and a read is then unavailable without asking Graph', async () => {
    expect(tagSettings({ SEARCH_BY_MEANING_TAGS_ENABLED: 'true' })).toEqual({ enabled: true, location: null });
    const g = graphOf([]);
    expect(await readTagList(g as never, null, 'caller')).toEqual({ ok: false, reason: 'not_configured' });
    expect(g.api).not.toHaveBeenCalled();
  });
});

describe('reading', () => {
  it('reads every page and returns entries by number', async () => {
    const g = graphOf([
      { value: [fields(30, 'Project Larkspur', { [TAG_COLUMNS.otherNames]: 'Larkspur\nLRK; Lark ' })], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/sites/x/lists/y/items?$skiptoken=2' },
      { value: [fields(4, 'Tailwind Traders', { [TAG_COLUMNS.type]: 'client', [TAG_COLUMNS.description]: 'A client.' })] },
    ]);
    expect(await read(g, 'whole')).toEqual({
      ok: true,
      entries: [
        { number: 4, name: 'Tailwind Traders', otherNames: [], type: 'client', description: 'A client.' },
        { number: 30, name: 'Project Larkspur', otherNames: ['Larkspur', 'LRK', 'Lark'], type: 'deal', description: '' },
      ],
    });
    expect(g.paths[0]).toBe(`/sites/${encodeURIComponent(LOCATION.siteId)}/lists/${LOCATION.listId}/items`);
    expect(g.paths[1]).toBe('https://graph.microsoft.com/v1.0/sites/x/lists/y/items?$skiptoken=2');
  });

  it('follows a continuation only on Graph\'s own host', async () => {
    const g = graphOf([{ value: [fields(1)], '@odata.nextLink': 'https://attacker.example.com/items' }]);
    expect(await read(g, 'caller')).toEqual({ ok: false, reason: 'read_failed' });
    expect(g.paths).toHaveLength(1);
  });

  it('stops a continuation that never ends', async () => {
    const loop = { value: [], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/again' };
    const g = graphOf(Array.from({ length: 50 }, () => loop));
    expect(await read(g, 'caller')).toEqual({ ok: false, reason: 'too_long' });
    expect(g.paths.length).toBeLessThan(20);
  });

  it('is unreadable past the most entries, never cut short', async () => {
    const g = graphOf([{ value: Array.from({ length: MAX_TAG_ENTRIES + 1 }, (_, i) => fields(i + 1)) }]);
    expect(await read(g, 'caller')).toEqual({ ok: false, reason: 'too_long' });
  });

  it('is unreadable, never partial, when a later page fails', async () => {
    const g = graphOf([{ value: [fields(1)], '@odata.nextLink': 'https://graph.microsoft.com/v1.0/next' }, new Error('throttled')]);
    expect(await read(g, 'whole')).toEqual({ ok: false, reason: 'read_failed' });
    expect(await read(graphOf([{ nothing: true }]), 'whole')).toEqual({ ok: false, reason: 'read_failed' });
  });

  it('leaves out an entry with no number yet, in either mode', async () => {
    for (const mode of ['caller', 'whole'] as const) {
      const g = graphOf([{ value: [fields(null), fields(''), fields(undefined), fields(2)] }]);
      const r = await read(g, mode);
      expect(r.ok && r.entries.map((e) => e.number)).toEqual([2]);
    }
  });

  it.each([
    ['a number that isn\'t whole', fields(1.5)],
    ['a number below one', fields(0)],
    ['a number past the safe range', fields(2 ** 53)],
    ['a number as words', fields('twelve')],
    ['no name', fields(5, '')],
    ['a name too long', fields(5, 'x'.repeat(257))],
    ['no type', fields(5, 'Five', { [TAG_COLUMNS.type]: '' })],
    ['a type that isn\'t text', fields(5, 'Five', { [TAG_COLUMNS.type]: { label: 'deal' } })],
    ['a description too long', fields(5, 'Five', { [TAG_COLUMNS.description]: 'x'.repeat(1025) })],
    ['an other name too long', fields(5, 'Five', { [TAG_COLUMNS.otherNames]: 'x'.repeat(257) })],
    ['no fields', { id: '9' }],
  ])('%s: left out for a question, the whole list unreadable for the sync copy', async (_label, bad) => {
    const caller = await read(graphOf([{ value: [bad, fields(2)] }]), 'caller');
    expect(caller.ok && caller.entries.map((e) => e.number)).toEqual([2]);
    expect(await read(graphOf([{ value: [bad, fields(2)] }]), 'whole')).toEqual({ ok: false, reason: 'malformed' });
  });

  it('takes a number that arrives as text', async () => {
    const r = await read(graphOf([{ value: [fields('42')] }]), 'whole');
    expect(r.ok && r.entries[0].number).toBe(42);
  });

  it('two entries sharing a number: both left out for a question, the list unreadable for the sync copy', async () => {
    const page = { value: [fields(7, 'One'), fields(7, 'Two'), fields(8, 'Three')] };
    const caller = await read(graphOf([page]), 'caller');
    expect(caller.ok && caller.entries.map((e) => e.name)).toEqual(['Three']);
    expect(await read(graphOf([page]), 'whole')).toEqual({ ok: false, reason: 'malformed' });
  });
});

const entry = (number: number, name: string, otherNames: string[] = []): TagEntry => ({ number, name, otherNames, type: 'deal', description: '' });

describe('matching', () => {
  const LARK = entry(1, 'Project Larkspur', ['Larkspur', 'LRK']);
  const TAIL = entry(2, 'Tailwind Traders', ['Tailwind']);
  const ALL = [LARK, TAIL];

  it('normalizes case, width and spacing', () => {
    expect(normalizeName('  Project  LARKSPUR ')).toBe('project larkspur');
    expect(normalizeName('ＴＡＩＬＷＩＮＤ')).toBe('tailwind');
  });

  it('finds a name or other name as whole words in a question', () => {
    expect(tagsInQuestion('Where are we on project-larkspur pricing?', ALL)).toEqual([LARK]);
    expect(tagsInQuestion('anything from TAILWIND or lrk', ALL)).toEqual([LARK, TAIL]);
    expect(tagsInQuestion('the tailwinds were strong', ALL)).toEqual([]);
    expect(tagsInQuestion('larkspurs', ALL)).toEqual([]);
  });

  it('looks only at the entries passed in', () => {
    expect(tagsInQuestion('Project Larkspur', [TAIL])).toEqual([]);
  });

  it('resolves names given, ignoring case and extra spaces', () => {
    expect(resolveTagNames(['  project   LARKSPUR', 'tailwind'], ALL)).toEqual({ entries: [LARK, TAIL], notRecognised: [] });
    expect(resolveTagNames(['Lark'], ALL)).toEqual({ entries: [], notRecognised: ['Lark'] });
  });

  it('reports a name on an entry not passed in exactly like a name on none', () => {
    const hidden = resolveTagNames(['Project Larkspur'], [TAIL]);
    const missing = resolveTagNames(['Project Marrowby'], [TAIL]);
    expect(hidden).toEqual({ entries: [], notRecognised: ['Project Larkspur'] });
    expect(missing).toEqual({ entries: [], notRecognised: ['Project Marrowby'] });
  });
});

describe('digests', () => {
  const LARK = entry(30, 'Project Larkspur', ['Larkspur']);
  const TAIL = entry(4, 'Tailwind Traders', ['Tailwind']);

  it('reads the key as base64 of at least 32 bytes', () => {
    expect(tagDigestKey({})).toBeNull();
    expect(tagDigestKey({ SEARCH_BY_MEANING_TAG_DIGEST_KEY: Buffer.alloc(31).toString('base64') })).toBeNull();
    expect(tagDigestKey({ SEARCH_BY_MEANING_TAG_DIGEST_KEY: 'not base64!' })).toBeNull();
    expect(tagDigestKey({ SEARCH_BY_MEANING_TAG_DIGEST_KEY: KEY.toString('base64') })).toEqual(KEY);
  });

  it('is keyed: the same names under another key give another digest', () => {
    expect(namesDigest(LARK, KEY)).not.toBe(namesDigest(LARK, Buffer.alloc(32, 8)));
    expect(listDigest([LARK], KEY)).not.toBe(listDigest([LARK], Buffer.alloc(32, 8)));
  });

  it('gives the names digest no clue to the names', () => {
    const d = namesDigest(LARK, KEY);
    expect(d).toMatch(/^[A-Za-z0-9_-]{16,128}$/);
    expect(d.toLowerCase()).not.toContain('larkspur');
  });

  it('keeps the names digest blind to case, spacing and order, and not to a new name', () => {
    const same = entry(30, 'project  LARKSPUR', ['larkspur']);
    expect(namesDigest(same, KEY)).toBe(namesDigest(LARK, KEY));
    expect(namesDigest(entry(30, 'Larkspur', ['Project Larkspur']), KEY)).toBe(namesDigest(LARK, KEY));
    expect(namesDigest(entry(30, 'Project Larkspur', ['Larkspur', 'LRK']), KEY)).not.toBe(namesDigest(LARK, KEY));
  });

  it('changes the list digest with any field, and not with the order entries were read in', () => {
    const base = listDigest([LARK, TAIL], KEY);
    expect(listDigest([TAIL, LARK], KEY)).toBe(base);
    expect(listDigest([{ ...LARK, description: 'Now with a description.' }, TAIL], KEY)).not.toBe(base);
    expect(listDigest([{ ...LARK, type: 'subject' }, TAIL], KEY)).not.toBe(base);
    expect(listDigest([LARK], KEY)).not.toBe(base);
  });

  it('describes a version the way the index takes it, naming no entry', () => {
    const replaces = { number: 6, digest: 'A'.repeat(43) };
    const update = describeListUpdate([LARK, TAIL], KEY, replaces);
    expect(update).toEqual({
      digest: listDigest([LARK, TAIL], KEY),
      replaces,
      entries: [
        { number: 4, type: 'deal', namesDigest: namesDigest(TAIL, KEY) },
        { number: 30, type: 'deal', namesDigest: namesDigest(LARK, KEY) },
      ],
    });
    expect(JSON.stringify(update).toLowerCase()).not.toMatch(/larkspur|tailwind/);
    expect(describeListUpdate([], KEY, null)).toEqual({ digest: listDigest([], KEY), replaces: null, entries: [] });
  });

  it('refuses entries that share a number', () => {
    expect(() => describeListUpdate([LARK, { ...TAIL, number: 30 }], KEY, null)).toThrow('share a number');
  });
});
