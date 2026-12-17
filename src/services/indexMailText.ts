/**
 * A message's own words, without what it quotes, its signature or its footer.
 *
 * Indexed mail is cut into chunks (indexChunks.ts). Most of a reply is the
 * thread it quotes, which is already indexed as the earlier messages, and a
 * signature or a disclaimer repeated on every message would make every
 * message look alike. So the text is cleaned before it is cut, and the same
 * cleaning runs on the live read, so a chunk number names the same words both
 * times.
 *
 * The cleaning is a pure function of the body Graph returns. It works on the
 * markers mail clients leave, not on guesses about meaning:
 *
 *   - HTML: a `<blockquote>`, and the containers Outlook, Gmail, Yahoo and
 *     Thunderbird put round a quoted message or a signature, are dropped. Where
 *     Outlook marks the start of the quoted message (`divRplyFwdMsg`,
 *     `appendonsend`) everything from there on is dropped, because the quote
 *     follows the marker rather than sitting inside it.
 *   - Text, whichever form the body came in: everything from a reply or forward
 *     header ("On ... wrote:", "-----Original Message-----", a "From:" line
 *     followed by "Sent:" or "Date:") on; lines quoted with `>`; everything
 *     from the signature delimiter `-- ` on, and mobile sign-offs such as "Sent
 *     from my iPhone"; and short paragraphs that are a confidentiality notice,
 *     an external-sender banner or an unsubscribe footer.
 *
 * A signature written as ordinary text with no delimiter is kept. Telling it
 * from the last paragraph of a message takes a guess, and a guess here would
 * sometimes cut what the sender actually wrote.
 */

import { normalizeText } from './indexChunks.js';

const BLOCK_TAGS = new Set([
  'p', 'div', 'br', 'li', 'tr', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'table', 'ul', 'ol', 'hr', 'pre', 'section', 'article', 'header', 'footer',
]);
const SKIP_TAGS = new Set(['script', 'style', 'head', 'title', 'template', 'noscript']);
const VOID_TAGS = new Set(['br', 'hr', 'img', 'meta', 'link', 'input', 'col', 'area', 'base', 'wbr', 'source', 'embed', 'param', 'track']);

/** An element with one of these ids or classes is dropped with everything inside it. */
const QUOTE_OR_SIGNATURE = new Set([
  'gmail_quote', 'gmail_quote_container', 'gmail_signature', 'gmail_extra',
  'yahoo_quoted', 'moz-cite-prefix', 'moz-signature',
  'signature', 'ms-outlook-mobile-signature', 'applemailsignature',
]);
/** An element with one of these ids or classes starts the quoted message: it and everything after it are dropped. */
const QUOTE_STARTS = new Set(['divrplyfwdmsg', 'appendonsend', 'outlookmessageheader']);

const NAMED_ENTITIES = new Map<string, string>([
  ['amp', '&'], ['lt', '<'], ['gt', '>'], ['quot', '"'], ['apos', "'"], ['nbsp', ' '],
  ['ndash', '–'], ['mdash', '—'], ['hellip', '…'], ['rsquo', '’'], ['lsquo', '‘'],
  ['rdquo', '”'], ['ldquo', '“'], ['bull', '•'], ['copy', '©'], ['reg', '®'], ['trade', '™'],
]);

function decodeEntities(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z]+);/g, (whole, ref: string) => {
    if (ref[0] === '#') {
      const cp = ref[1] === 'x' || ref[1] === 'X' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
      return Number.isFinite(cp) && cp > 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : whole;
    }
    return NAMED_ENTITIES.get(ref.toLowerCase()) ?? whole;
  });
}

/** The lower-case ids and classes on a tag, with Outlook's `x_` reply prefix taken off. */
function markersOf(rawTag: string): string[] {
  const out: string[] = [];
  const attr = /\b(id|class)\s*=\s*("([^"]*)"|'([^']*)'|([^\s>]+))/gi;
  for (let m = attr.exec(rawTag); m; m = attr.exec(rawTag)) {
    const value = (m[3] ?? m[4] ?? m[5] ?? '').toLowerCase();
    for (const v of value.split(/\s+/)) {
      if (v) out.push(v.replace(/^(x_)+/, ''));
    }
  }
  return out;
}

/** `out` ending at the start of a line. */
function lineStart(out: string): string {
  const trimmed = out.replace(/ +$/, '');
  return trimmed === '' || trimmed.endsWith('\n') ? trimmed : `${trimmed}\n`;
}

/**
 * Text from a message's HTML: tags dropped, block elements on their own lines,
 * entities decoded, quoted messages and marked signatures left out. A scanner,
 * not tag-stripping regexes, so a malformed tag can't leave half of itself.
 */
export function mailHtmlToText(html: string): string {
  let out = '';
  // Open elements being dropped: the tag name and how deep we are inside elements of that name.
  let dropping: { name: string; depth: number } | null = null;
  let skipDepth = 0;
  let i = 0;
  while (i < html.length) {
    const ch = html.charAt(i);
    if (ch !== '<') {
      const next = html.indexOf('<', i);
      const end = next === -1 ? html.length : next;
      if (!dropping && skipDepth === 0) out += html.slice(i, end).replace(/\s+/g, ' ');
      i = end;
      continue;
    }
    if (html.startsWith('<!--', i)) {
      const close = html.indexOf('-->', i + 4);
      i = close === -1 ? html.length : close + 3;
      continue;
    }
    const close = html.indexOf('>', i + 1);
    if (close === -1) break; // unterminated tag: drop the remainder
    const raw = html.slice(i + 1, close).trim();
    i = close + 1;
    if (raw.startsWith('!') || raw.startsWith('?')) continue;
    const isEnd = raw.startsWith('/');
    const name = (isEnd ? raw.slice(1) : raw).split(/[\s/>]/, 1)[0].toLowerCase();
    const selfClosing = VOID_TAGS.has(name) || raw.endsWith('/');

    if (dropping) {
      if (name === dropping.name && !selfClosing) {
        dropping.depth += isEnd ? -1 : 1;
        if (dropping.depth === 0) dropping = null;
      }
      continue;
    }
    if (SKIP_TAGS.has(name)) {
      if (isEnd) skipDepth = Math.max(0, skipDepth - 1);
      else if (!selfClosing) skipDepth++;
      continue;
    }
    if (skipDepth > 0) continue;
    if (!isEnd) {
      const markers = markersOf(raw);
      if (markers.some((m) => QUOTE_STARTS.has(m))) break;
      if (name === 'blockquote' || markers.some((m) => QUOTE_OR_SIGNATURE.has(m))) {
        if (!selfClosing) dropping = { name, depth: 1 };
        continue;
      }
    }
    // A block boundary starts a line once, however many blocks meet there. Outlook
    // writes every line as its own <div>, and a blank line as <div><br></div>.
    if (name === 'br') out += '\n';
    else if (name === 'li' && !isEnd) out = `${lineStart(out)}- `;
    else if ((name === 'td' || name === 'th') && isEnd) out += ' ';
    else if (name === 'p' && isEnd) out = `${lineStart(out)}\n`.replace(/\n{3,}$/, '\n\n');
    else if (BLOCK_TAGS.has(name)) out = lineStart(out);
  }
  return decodeEntities(out);
}

// A line that opens a quoted reply or forward. Everything from it on is the earlier message.
const REPLY_HEADERS: RegExp[] = [
  /^-{2,}\s*(original message|forwarded message|message d'origine|ursprüngliche nachricht|mensaje original)\s*-{2,}$/i,
  /^begin forwarded message:?$/i,
  /^on\s.{1,240}\swrote:$/i,
  /^le\s.{1,240}\sa écrit\s?:$/i,
  /^am\s.{1,240}\sschrieb\s.{0,240}:$/i,
  /^el\s.{1,240}\sescribió:$/i,
];
const HEADER_FROM = /^\*?(from|de|von|van)\s?:\*?\s/i;
const HEADER_FOLLOWS = /^\*?(sent|date|to|subject|envoyé|gesendet|enviado|datum)\s?:\*?\s/i;

// A line that starts the signature, or is a client's sign-off. Everything from it on is dropped.
const SIGNATURE_STARTS: RegExp[] = [
  /^--\s?$/,
  /^sent from my (iphone|ipad|android|samsung|galaxy|pixel|blackberry|mobile|phone|smartphone|surface)\b.{0,40}$/i,
  /^sent from (outlook|mail|yahoo mail|gmail)\b.{0,60}$/i,
  /^get outlook for (ios|android)\b.{0,40}$/i,
];

// A paragraph that is a footer, a disclaimer or a banner, judged by how it opens.
const FOOTER_OPENINGS: RegExp[] = [
  /^[*[]{0,2}\s*(confidentiality (notice|note|statement|disclaimer)|confidential notice|e-?mail disclaimer|disclaimer\s*[:\-–]|legal notice\s*[:\-–])/i,
  /^[*[]{0,2}\s*(privileged|confidential)\b.{0,600}\bintended recipient/i,
  /^this (e-?mail|message|communication|transmission)\b.{0,160}\b(confidential|privileged|intended (solely|only|exclusively)|may contain)/i,
  /^(the information (contained )?in this (e-?mail|message)|if you (are not|have received this))\b/i,
  /^(\[?\s*external\s*\]?|caution|warning|notice)\s*[:\-–]?\s*(this (e-?mail|message) (originated|came|was sent) from outside|external (e-?mail|sender))/i,
  /^(you (are )?receiv(ed|ing) this (e-?mail|message) because|to unsubscribe|unsubscribe\b|manage (your )?(email )?preferences)/i,
  /^please consider the environment before printing/i,
];
/** A paragraph longer than this is the sender's own text, whatever it opens with. */
const FOOTER_MAX_CHARS = 1200;

function isReplyHeader(lines: string[], at: number): boolean {
  // eslint-disable-next-line security/detect-object-injection -- at is a numeric index into a local array
  const line = lines[at];
  if (REPLY_HEADERS.some((re) => re.test(line))) return true;
  // "On Tue, Jan 1, 2026 at 9:00 AM Someone <x@example.com>" often wraps before "wrote:".
  const next = lines[at + 1] ?? '';
  if (/^(on|le|am|el)\s/i.test(line) && /(wrote|a écrit|schrieb|escribió)\s?:$/i.test(`${line} ${next}`) && `${line} ${next}`.length <= 300) return true;
  // Outlook's plain header block: From: then, within a few lines, Sent: or Date:.
  if (HEADER_FROM.test(line)) {
    for (let j = at + 1; j <= at + 4 && j < lines.length; j++) {
      // eslint-disable-next-line security/detect-object-injection -- j is a numeric index into a local array
      if (HEADER_FOLLOWS.test(lines[j])) return true;
    }
  }
  return false;
}

/**
 * The sender's own text from a plain-text body (or text taken from HTML):
 * quoted history, the signature and footers removed, then normalised
 * (normalizeText).
 */
export function stripMailText(text: string): string {
  const lines = normalizeText(text).split('\n');
  const kept: string[] = [];
  for (let i = 0; i < lines.length; i++) {
    // eslint-disable-next-line security/detect-object-injection -- i is a numeric index into a local array
    const line = lines[i];
    // An Outlook separator rule directly above a header block belongs to the quote.
    if (/^_{8,}$/.test(line) && i + 1 < lines.length && isReplyHeader(lines, i + 1)) break;
    if (isReplyHeader(lines, i)) break;
    if (SIGNATURE_STARTS.some((re) => re.test(line))) break;
    if (line.startsWith('>')) continue;
    kept.push(line);
  }
  const paragraphs = kept.join('\n').split(/\n{2,}/);
  const body = paragraphs.filter((p) => {
    const t = p.trim();
    return !(t.length <= FOOTER_MAX_CHARS && FOOTER_OPENINGS.some((re) => re.test(t)));
  });
  return normalizeText(body.join('\n\n'));
}

/** The sender's own text from a Graph message body. */
export function cleanMailBody(body: { contentType?: string | null; content?: string | null } | null | undefined): string {
  const content = body?.content ?? '';
  if (!content) return '';
  const text = (body?.contentType ?? '').toLowerCase() === 'html' ? mailHtmlToText(content) : content;
  return stripMailText(text);
}
