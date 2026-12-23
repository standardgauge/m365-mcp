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
 *     a failed or over-long read never partial; the size limits (raw other
 *     names, other-name count, characters kept across a read) at their
 *     maximum and one past it, in both modes, naming the limit passed;
 *   - matching: a name or other name as whole words in a question, ignoring
 *     case and punctuation; names given resolved ignoring case and extra
 *     spaces, and a name on no entry passed in reported as given;
 *   - digests: keyed, so a different key gives a different digest; the names
 *     digest blind to case, spacing and order; the list digest changing with
 *     any field; the list update in the shape the index takes.
 */

import { jest } from '@jest/globals';
import {
  describeListUpdate, listDigest, MAX_OTHER_NAMES, MAX_OTHER_NAMES_CHARS, MAX_TAG_DESCRIPTION_CHARS, MAX_TAG_ENTRIES,
  MAX_TAG_LIST_CHARS, MAX_TAG_NAME_CHARS, MAX_TAG_TYPE_CHARS, namesDigest, normalizeName, readTagList, resolveTagNames, tagDigestKey,
  tagSettings, tagsInQuestion, TAG_COLUMNS, TAG_PAGE_SIZE, type TagEntry,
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
    expect(await read(g, 'caller')).toEqual({ ok: false, reason: 'too_long', limit: 'pages' });
    expect(g.paths.length).toBeLessThan(30);
  });

  it('is unreadable past the most entries, never cut short', async () => {
    const g = graphOf([{ value: Array.from({ length: MAX_TAG_ENTRIES + 1 }, (_, i) => fields(i + 1)) }]);
    expect(await read(g, 'caller')).toEqual({ ok: false, reason: 'too_long', limit: 'entries' });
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
    ['a number that isn\'t whole', fields(1.5), null],
    ['a number below one', fields(0), null],
    ['a number past the safe range', fields(2 ** 53), null],
    ['a number as words', fields('twelve'), null],
    ['no name', fields(5, ''), null],
    ['a name too long', fields(5, 'x'.repeat(257)), 'name_chars'],
    ['no type', fields(5, 'Five', { [TAG_COLUMNS.type]: '' }), null],
    ['a type that isn\'t text', fields(5, 'Five', { [TAG_COLUMNS.type]: { label: 'deal' } }), null],
    ['a type too long', fields(5, 'Five', { [TAG_COLUMNS.type]: 'x'.repeat(65) }), 'type_chars'],
    ['a description too long', fields(5, 'Five', { [TAG_COLUMNS.description]: 'x'.repeat(1025) }), 'description_chars'],
    ['an other name too long', fields(5, 'Five', { [TAG_COLUMNS.otherNames]: 'x'.repeat(257) }), 'other_name_chars'],
    ['other names past the raw limit', fields(5, 'Five', { [TAG_COLUMNS.otherNames]: ';'.repeat(MAX_OTHER_NAMES_CHARS + 1) }), 'other_names_chars'],
    ['too many other names', fields(5, 'Five', { [TAG_COLUMNS.otherNames]: Array.from({ length: MAX_OTHER_NAMES + 1 }, (_, i) => `n${i}`).join(';') }), 'other_names_count'],
    ['no fields', { id: '9' }, null],
  ])('%s: left out for a question, the whole list unreadable for the sync copy', async (_label, bad, limit: string | null) => {
    const caller = await read(graphOf([{ value: [bad, fields(2)] }]), 'caller');
    expect(caller.ok && caller.entries.map((e) => e.number)).toEqual([2]);
    expect(await read(graphOf([{ value: [bad, fields(2)] }]), 'whole')).toEqual({ ok: false, reason: 'malformed', ...(limit ? { limit } : {}) });
  });

  it('asks Graph for small pages', async () => {
    const tops: unknown[] = [];
    const g = graphOf([{ value: [fields(1)] }]);
    const api = g.api.getMockImplementation() as (path: string) => Record<string, unknown>;
    g.api.mockImplementation((path: string) => {
      const chain = api(path);
      chain.top = (n: unknown) => (tops.push(n), chain);
      return chain;
    });
    await read(g, 'whole');
    expect(tops).toEqual([TAG_PAGE_SIZE]);
    expect(TAG_PAGE_SIZE).toBeLessThanOrEqual(200);
  });

  describe('size limits', () => {
    /** Distinct other names whose raw field is exactly `chars` long, `count` of them. */
    function otherNames(count: number, chars: number): string {
      const sep = count - 1;
      const each = Math.floor((chars - sep) / count);
      const names = Array.from({ length: count }, (_, i) => `${i}`.padStart(each, 'a'));
      names[count - 1] = names[count - 1].padStart(chars - sep - each * (count - 1), 'b');
      const raw = names.join(';');
      expect(raw).toHaveLength(chars);
      return raw;
    }

    it.each(['caller', 'whole'] as const)('%s: an entry at every field limit at once is read whole', async (mode) => {
      // Fifty names of up to 256 characters fit in the raw limit only with separators to spare.
      const raw = otherNames(MAX_OTHER_NAMES, Math.min(MAX_OTHER_NAMES_CHARS, MAX_OTHER_NAMES * (MAX_TAG_NAME_CHARS + 1) - 1));
      const big = fields(7, 'n'.repeat(MAX_TAG_NAME_CHARS), {
        [TAG_COLUMNS.otherNames]: raw,
        [TAG_COLUMNS.type]: 't'.repeat(MAX_TAG_TYPE_CHARS),
        [TAG_COLUMNS.description]: 'd'.repeat(MAX_TAG_DESCRIPTION_CHARS),
      });
      const r = await read(graphOf([{ value: [big] }]), mode);
      expect(r.ok && r.entries[0].otherNames).toHaveLength(MAX_OTHER_NAMES);
    });

    it.each(['caller', 'whole'] as const)('%s: a raw other-names field of exactly the limit is read', async (mode) => {
      const raw = `${'x'.repeat(MAX_TAG_NAME_CHARS)}${';'.repeat(MAX_OTHER_NAMES_CHARS - MAX_TAG_NAME_CHARS)}`;
      expect(raw).toHaveLength(MAX_OTHER_NAMES_CHARS);
      const r = await read(graphOf([{ value: [fields(7, 'Seven', { [TAG_COLUMNS.otherNames]: raw })] }]), mode);
      expect(r.ok && r.entries[0].otherNames).toEqual(['x'.repeat(MAX_TAG_NAME_CHARS)]);
    });

    it.each([
      ['caller', 'leading'],
      ['caller', 'trailing'],
      ['whole', 'leading'],
      ['whole', 'trailing'],
    ] as const)('%s: a raw other-names field one past the limit with %s whitespace is malformed', async (mode, side) => {
      const pad = ' '.repeat(MAX_OTHER_NAMES_CHARS);
      const raw = side === 'leading' ? `${pad}x` : `x${pad}`;
      expect(raw).toHaveLength(MAX_OTHER_NAMES_CHARS + 1);
      const r = await read(graphOf([{ value: [fields(7, 'Seven', { [TAG_COLUMNS.otherNames]: raw }), fields(2)] }]), mode);
      if (mode === 'caller') expect(r.ok && r.entries.map((e) => e.number)).toEqual([2]);
      else expect(r).toEqual({ ok: false, reason: 'malformed', limit: 'other_names_chars' });
    });

    it('counts a repeated other name once', async () => {
      const raw = Array.from({ length: MAX_OTHER_NAMES * 3 }, (_, i) => `n${i % MAX_OTHER_NAMES}`).join('\n');
      const r = await read(graphOf([{ value: [fields(7, 'Seven', { [TAG_COLUMNS.otherNames]: raw })] }]), 'whole');
      expect(r.ok && r.entries[0].otherNames).toHaveLength(MAX_OTHER_NAMES);
    });

    const PER_ENTRY = 1000;

    /**
     * Pages of entries keeping `total` characters between them, numbered from 1, chained on
     * Graph's host. Each keeps PER_ENTRY (a 200-character name, the type `deal`, the rest
     * description); the remainder is spread a character each over the first entries.
     */
    function pagesKeeping(total: number): Array<Record<string, unknown>> {
      const count = Math.floor(total / PER_ENTRY);
      const extra = total - count * PER_ENTRY;
      const entries = Array.from({ length: count }, (_, i) => {
        const name = `E${i + 1}`.padEnd(200, 'n');
        const chars = PER_ENTRY + (i < extra ? 1 : 0);
        return fields(i + 1, name, { [TAG_COLUMNS.description]: 'd'.repeat(chars - name.length - 'deal'.length) });
      });
      const pages: Array<Record<string, unknown>> = [];
      for (let i = 0; i < entries.length; i += TAG_PAGE_SIZE) {
        const last = i + TAG_PAGE_SIZE >= entries.length;
        pages.push({ value: entries.slice(i, i + TAG_PAGE_SIZE), ...(last ? {} : { '@odata.nextLink': `https://graph.microsoft.com/v1.0/next?page=${i}` }) });
      }
      return pages;
    }

    it.each(['caller', 'whole'] as const)('%s: a list keeping exactly the most characters is read whole', async (mode) => {
      const r = await read(graphOf(pagesKeeping(MAX_TAG_LIST_CHARS)), mode);
      expect(r.ok).toBe(true);
      if (!r.ok) return;
      expect(r.entries.reduce((n, e) => n + e.name.length + e.type.length + e.description.length, 0)).toBe(MAX_TAG_LIST_CHARS);
    });

    it.each(['caller', 'whole'] as const)('%s: one character more is too long, and no page past it is fetched', async (mode) => {
      const pages = pagesKeeping(MAX_TAG_LIST_CHARS + 1);
      const g = graphOf([...pages, ...pages]);
      expect(await read(g, mode)).toEqual({ ok: false, reason: 'too_long', limit: 'list_chars' });
      expect(g.paths).toHaveLength(pages.length);
    });

    it('stops at the most characters before the last page is fetched', async () => {
      const pages = pagesKeeping(MAX_TAG_LIST_CHARS + PER_ENTRY * TAG_PAGE_SIZE * 2);
      const g = graphOf(pages);
      expect(await read(g, 'whole')).toEqual({ ok: false, reason: 'too_long', limit: 'list_chars' });
      expect(g.paths.length).toBeLessThan(pages.length);
    });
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
