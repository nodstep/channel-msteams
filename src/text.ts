/**
 * Text between Nodstep and Teams, both ways.
 *
 * Out: Nodstep's plain text becomes the small HTML subset Teams shows for a
 * message sent with textFormat "xml". Every punctuation character is written
 * as a character reference, so nothing in a name, a job title or what the AI
 * wrote can become markup, markdown, a mention or a link dressed as words.
 *
 * In: what a person typed, from the HTML Teams sends, back to plain text as
 * they saw it.
 */
import type { ChatLine } from '@nodstep/channel-sdk';

/** ASCII punctuation, as Teams could read markup in any of it. Letters, digits, spaces, commas, full stops and anything not ASCII are left as they are. */
const PUNCTUATION = /[!-+\-/:-@[-`{-~]/g;

/** Plain text as Teams shows it in an "xml" message: punctuation as character references, line breaks as <br>. */
export function plain(text: string): string {
  return text
    .replace(/\r\n?/g, '\n')
    .replace(PUNCTUATION, (c) => '&#' + c.charCodeAt(0) + ';')
    .replace(/\n/g, '<br>');
}

/** An address Teams can show as a link as it is written: http or https, with nothing in it that could close the attribute or the tag. */
export const LINKABLE = /^https?:\/\/[^\s<>"'`\\]+$/;

function renderLine(line: ChatLine): string {
  if (typeof line === 'string') return plain(line);
  if ('bold' in line) return '<b>' + plain(line.bold) + '</b>';
  // The address is shown as written, after the text: never hidden behind a label.
  const address = LINKABLE.test(line.link) ? '<a href="' + line.link.replace(/&/g, '&amp;') + '">' + plain(line.link) + '</a>' : plain(line.link);
  return plain(line.text) + address;
}

/** Lines of Nodstep's text, as the text of one Teams message. */
export const render = (lines: ChatLine[]): string => lines.map(renderLine).join('<br>');

const NAMED: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ' };

/** HTML character references back to characters. */
export function decode(text: string): string {
  return text.replace(/&(#x[0-9a-f]{1,6}|#\d{1,7}|[a-z]{2,8});/gi, (whole, ref: string) => {
    if (ref[0] === '#') {
      const code = ref[1] === 'x' || ref[1] === 'X' ? parseInt(ref.slice(2), 16) : parseInt(ref.slice(1), 10);
      return code > 0 && code <= 0x10ffff ? String.fromCodePoint(code) : whole;
    }
    return NAMED[ref.toLowerCase()] ?? whole;
  });
}

/** An attribute of an HTML tag, decoded, or null. */
function attribute(tag: string, name: string): string | null {
  const found = new RegExp('\\s' + name + '\\s*=\\s*(?:"([^"]*)"|\'([^\']*)\')', 'i').exec(tag);
  return found ? decode(found[1] ?? found[2] ?? '') : null;
}

/** The quote Teams puts at the start of a message written with "Reply" on another message. */
const QUOTE = /<blockquote\b[^>]*itemtype\s*=\s*["']http:\/\/schema\.skype\.com\/Reply["'][^>]*>[\s\S]*?<\/blockquote>/i;

/** The id of the message a person replied to with Teams' "Reply", or null. */
export function quotedMessage(html: string): string | null {
  const quote = QUOTE.exec(html);
  if (!quote) return null;
  const tag = /^<blockquote\b[^>]*>/i.exec(quote[0])![0];
  const id = attribute(tag, 'itemid');
  return id && /^[A-Za-z0-9:_@-]{1,200}$/.test(id) ? id : null;
}

/**
 * What a person typed, from the HTML Teams sends, as they saw it: the quote
 * of a replied-to message left out, a link shown as a word as the word and
 * its address, line breaks kept, tags dropped, characters decoded.
 */
export function typedText(html: string): string {
  return decode(
    html
      .replace(QUOTE, '')
      .replace(/<a\b([^>]*)>([\s\S]*?)<\/a>/gi, (_whole, attrs: string, inner: string) => {
        // Still encoded: everything is decoded once, at the end.
        const raw = inner.replace(/<[^>]*>/g, '').trim();
        const words = decode(raw);
        const href = attribute(' ' + attrs, 'href') ?? '';
        if (!href || href === words || href === 'mailto:' + words) return raw;
        return (raw ? raw + ' ' : '') + href.replace(/&/g, '&amp;').replace(/</g, '&lt;');
      })
      .replace(/<br\s*\/?>/gi, '\n')
      .replace(/<li\b[^>]*>/gi, '- ')
      .replace(/<\/(p|div|li|tr|h[1-6]|pre|blockquote)>/gi, '\n')
      .replace(/<\/t[dh]>/gi, ' | ')
      .replace(/<[^>]*>/g, ''),
  )
    .replace(/\u00a0/g, ' ')
    .replace(/ \| \n/g, '\n')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}
