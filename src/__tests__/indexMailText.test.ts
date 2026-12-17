/**
 * A message's own words for the index (indexMailText.ts).
 *
 * Covered:
 *   - HTML: Outlook's reply marker drops everything after it; Gmail's quote and
 *     signature containers, Outlook's signature div (with its `x_` reply
 *     prefix) and any `<blockquote>` are dropped, nested elements included;
 *     scripts and styles are dropped; entities are decoded;
 *   - text: "On ... wrote:" (one line or wrapped), "-----Original Message-----"
 *     and Outlook's From/Sent block end the message; `>` lines are dropped;
 *     the `-- ` delimiter and mobile sign-offs end it;
 *   - disclaimers, external-sender banners and unsubscribe footers are dropped,
 *     and an ordinary paragraph that opens with "Confidential" is kept;
 *   - the same body cleans to the same text every time.
 */

import { cleanMailBody, mailHtmlToText, stripMailText } from '../services/indexMailText.js';

const html = (content: string) => cleanMailBody({ contentType: 'html', content });
const text = (content: string) => cleanMailBody({ contentType: 'text', content });

describe('HTML bodies', () => {
  it('drops everything from Outlook\'s reply marker on', () => {
    const body = `<html><head><style>p{color:red}</style></head><body>
      <div>Thanks, the numbers look right.</div><div>Let's sign Friday.</div>
      <div id="appendonsend"></div><hr>
      <div id="divRplyFwdMsg"><b>From:</b> Someone &lt;a@example.com&gt;<br><b>Sent:</b> Monday</div>
      <div>Earlier message text that is already indexed.</div></body></html>`;
    expect(html(body)).toBe("Thanks, the numbers look right.\nLet's sign Friday.");
  });

  it('drops quoted and signature containers, nested elements included', () => {
    const body = `<div dir="ltr">New point here &amp; there.<div><br></div>
      <div class="gmail_signature"><div>Jane Doe</div><div>Director</div></div></div>
      <div class="gmail_quote"><div>On Mon wrote:</div><blockquote><div><div>old</div></div></blockquote></div>
      <p>After the quote.</p>`;
    expect(html(body)).toBe('New point here & there.\n\nAfter the quote.');
  });

  it("drops Outlook's signature div, including the x_ form in a reply", () => {
    expect(html('<p>Body.</p><div id="Signature"><p>Pat</p><p>555-0100</p></div>')).toBe('Body.');
    expect(html('<p>Body.</p><div id="x_Signature"><p>Pat</p></div>')).toBe('Body.');
  });

  it('drops any blockquote, scripts and comments, and decodes entities', () => {
    expect(html('<p>Keep &#8220;this&#8221;</p><blockquote>quoted<blockquote>deeper</blockquote>still</blockquote><script>x()</script><!-- c --><p>and this</p>'))
      .toBe('Keep “this”\n\nand this');
  });

  it('turns block elements into lines and list items into bullets', () => {
    expect(mailHtmlToText('<ul><li>one</li><li>two</li></ul>')).toContain('- one');
    expect(html('<table><tr><td>a</td><td>b</td></tr></table>')).toBe('a b');
  });
});

describe('text bodies', () => {
  it('ends the message at a reply header', () => {
    expect(text('Sounds good.\n\nOn Mon, Jan 5, 2026 at 9:00 AM Pat <p@example.com> wrote:\n> old\n> older')).toBe('Sounds good.');
    expect(text('Sounds good.\nOn Mon, Jan 5, 2026 at 9:00 AM Pat\n<p@example.com> wrote:\nold')).toBe('Sounds good.');
    expect(text('Yes.\n-----Original Message-----\nFrom: x\nold')).toBe('Yes.');
    expect(text('Yes.\n________________________________\nFrom: Pat <p@example.com>\nSent: Monday\nTo: me\nSubject: Re\nold')).toBe('Yes.');
  });

  it('drops > lines and keeps the rest', () => {
    expect(text('> earlier\nMy answer.\n> more earlier\nMore answer.')).toBe('My answer.\nMore answer.');
  });

  it('ends the message at the signature delimiter or a mobile sign-off', () => {
    expect(text('Body.\n-- \nPat\nDirector')).toBe('Body.');
    expect(text('Body.\n\nSent from my iPhone')).toBe('Body.');
    expect(text('Body.\n\nGet Outlook for iOS')).toBe('Body.');
  });

  it('keeps a From: line that is not a header block', () => {
    expect(text('From: the board, a decision.\nWe go ahead.')).toBe('From: the board, a decision.\nWe go ahead.');
  });
});

describe('footers and banners', () => {
  it('drops disclaimers, external banners and unsubscribe footers', () => {
    const body = [
      'CAUTION: This email originated from outside of the organization. Do not click links.',
      'The real message.',
      'CONFIDENTIALITY NOTICE: This e-mail is for the sole use of the intended recipient(s).',
      'This message and any attachments are confidential and intended solely for the addressee.',
      'If you have received this email in error, please notify the sender.',
      'To unsubscribe from this list, click here.',
    ].join('\n\n');
    expect(text(body)).toBe('The real message.');
  });

  it('keeps an ordinary paragraph that opens with "Confidential"', () => {
    expect(text('Confidential: the deal closes Friday at the agreed price.')).toBe('Confidential: the deal closes Friday at the agreed price.');
  });

  it('keeps a long paragraph whatever it opens with', () => {
    const long = `This message is confidential, and here is why: ${'detail '.repeat(300)}`.trim();
    expect(stripMailText(long)).toBe(long);
  });
});

describe('determinism', () => {
  it('cleans the same body to the same text every time', () => {
    const body = '<div>One</div><div>Two&nbsp;three</div><div class="gmail_quote">old</div>';
    expect(html(body)).toBe(html(body));
    expect(html(body)).toBe('One\nTwo three');
  });

  it('cleans an empty or missing body to nothing', () => {
    expect(cleanMailBody(null)).toBe('');
    expect(cleanMailBody({ contentType: 'html', content: '' })).toBe('');
  });
});
