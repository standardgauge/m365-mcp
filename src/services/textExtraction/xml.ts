/**
 * A linear XML scanner for the Open XML parts text extraction reads.
 *
 * Runs inside the extraction child process (textExtraction.ts), never in the
 * request process. It is not a validating parser and does not build a tree: it
 * yields start tags, end tags and text in document order, which is all reading
 * text out of `word/document.xml`, a slide or a worksheet needs.
 *
 * What it refuses, by design:
 *   - Any `<!DOCTYPE` or other `<!` declaration. Office never writes a DTD into
 *     a package part, so refusing one costs nothing, and it removes entity
 *     expansion (billion laughs) and external entities (XXE) outright: there is
 *     no entity table to expand and nothing to fetch.
 *   - An unterminated comment, CDATA section, processing instruction or tag. The
 *     scan stops at the first one, so a crafted part can't make it rescan the
 *     rest of the input once per opening marker.
 *   - Elements that don't nest: an end tag that doesn't match the open element,
 *     or an element still open at the end of the part. A truncated part fails
 *     rather than yielding the text it had so far.
 *
 * Only the five predefined entities and numeric character references are
 * decoded. Every step moves forward through the string, so the work is linear
 * in the part's length, and the part's length is bounded by the zip reader.
 */

export class XmlError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'XmlError';
  }
}

export type XmlEvent =
  | { type: 'open'; name: string; tag: string; selfClosing: boolean }
  | { type: 'close'; name: string }
  | { type: 'text'; text: string };

const PREDEFINED: ReadonlyMap<string, string> = new Map([
  ['lt', '<'], ['gt', '>'], ['amp', '&'], ['quot', '"'], ['apos', "'"],
]);

/** Decode the predefined entities and character references; anything else is left as written. */
export function decodeEntities(text: string): string {
  if (!text.includes('&')) return text;
  return text.replace(/&(#x[0-9a-fA-F]{1,6}|#[0-9]{1,7}|[a-z]{2,4});/g, (whole, ref: string) => {
    if (ref.startsWith('#')) {
      const code = ref[1] === 'x' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
      return code > 0 && code <= 0x10ffff && (code < 0xd800 || code > 0xdfff) ? String.fromCodePoint(code) : whole;
    }
    return PREDEFINED.get(ref) ?? whole;
  });
}

/** The local part of a qualified name: `w:t` -> `t`. */
export function localName(qname: string): string {
  const colon = qname.indexOf(':');
  return colon === -1 ? qname : qname.slice(colon + 1);
}

/** Index of the `>` that ends the tag starting after `from`, skipping quoted attribute values. */
function tagEnd(xml: string, from: number): number {
  let quote = '';
  for (let i = from; i < xml.length; i++) {
    const ch = xml.charAt(i);
    if (quote) {
      if (ch === quote) quote = '';
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === '>') {
      return i;
    }
  }
  return -1;
}

function nameEnd(tag: string, from: number): number {
  let i = from;
  while (i < tag.length && !/[\s/]/.test(tag.charAt(i))) i++;
  return i;
}

export function* xmlEvents(xml: string): Generator<XmlEvent> {
  let i = 0;
  const n = xml.length;
  const open: string[] = [];
  while (i < n) {
    const lt = xml.indexOf('<', i);
    if (lt === -1) {
      if (open.length) throw new XmlError('element not closed');
      yield { type: 'text', text: decodeEntities(xml.slice(i)) };
      return;
    }
    if (lt > i) yield { type: 'text', text: decodeEntities(xml.slice(i, lt)) };

    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      if (end === -1) throw new XmlError('unterminated comment');
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      if (end === -1) throw new XmlError('unterminated CDATA section');
      yield { type: 'text', text: xml.slice(lt + 9, end) };
      i = end + 3;
      continue;
    }
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      if (end === -1) throw new XmlError('unterminated processing instruction');
      i = end + 2;
      continue;
    }
    if (xml.startsWith('<!', lt)) throw new XmlError('document type declarations are refused');

    const gt = tagEnd(xml, lt + 1);
    if (gt === -1) throw new XmlError('unterminated tag');
    const tag = xml.slice(lt + 1, gt);
    i = gt + 1;
    if (tag.startsWith('/')) {
      const name = tag.slice(1, nameEnd(tag, 1));
      if (open.pop() !== name) throw new XmlError('end tag does not match its element');
      yield { type: 'close', name };
      continue;
    }
    const name = tag.slice(0, nameEnd(tag, 0));
    if (!name) throw new XmlError('tag without a name');
    const selfClosing = tag.endsWith('/');
    if (!selfClosing) open.push(name);
    yield { type: 'open', name, tag, selfClosing };
  }
  if (open.length) throw new XmlError('element not closed');
}

/** Read one attribute's value from a start tag's text (as yielded in `tag`), or undefined. */
export function attr(tag: string, qname: string): string | undefined {
  // Walk the attributes rather than build a pattern from `qname`.
  const re = /\s([^\s=/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (const m of tag.matchAll(re)) {
    if (m[1] === qname) return decodeEntities(m[2] ?? m[3] ?? '');
  }
  return undefined;
}

/**
 * A prefixed attribute by its local name, so the relationship id `r:id` is found
 * whatever prefix a writer bound it to, and an unprefixed `id` beside it (a
 * slide's numeric id) is not mistaken for it.
 */
export function prefixedAttr(tag: string, local: string): string | undefined {
  const re = /\s([^\s=/]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  for (const m of tag.matchAll(re)) {
    if (m[1].includes(':') && localName(m[1]) === local) return decodeEntities(m[2] ?? m[3] ?? '');
  }
  return undefined;
}
