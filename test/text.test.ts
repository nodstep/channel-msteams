import { describe, expect, it } from 'vitest';
import { decode, plain, quotedMessage, render, typedText } from '../src/text';

describe('render', () => {
  it('leaves no markup, markdown or mention in plain text', () => {
    const out = plain('**bold** _x_ <b>hi</b> [a](https://evil.example) `code` # h @all & "q"');
    // Only character references are left: '&', '#', digits and ';' make them, and '#' only ever follows '&'.
    expect(out).not.toMatch(/[*_<>[\]()`@"]/);
    expect(out.replace(/&#\d+;/g, '')).not.toMatch(/[&#]/);
    expect(decode(out)).toBe('**bold** _x_ <b>hi</b> [a](https://evil.example) `code` # h @all & "q"');
  });

  it('keeps line breaks as <br>', () => {
    expect(render(['one\ntwo', 'three'])).toBe('one<br>two<br>three');
  });

  it('shows bold lines in bold, escaped', () => {
    expect(render([{ bold: 'Job <1>' }])).toBe('<b>Job &#60;1&#62;</b>');
  });

  it('shows a link as its address, written out, after its text', () => {
    expect(render([{ text: 'Open: ', link: 'https://nodstep.example.com/jobs/1?a=1&b=2' }])).toBe(
      'Open&#58; <a href="https://nodstep.example.com/jobs/1?a=1&amp;b=2">https&#58;&#47;&#47;nodstep.example.com&#47;jobs&#47;1&#63;a&#61;1&#38;b&#61;2</a>',
    );
  });

  it('never makes a link of an address with markup in it', () => {
    const out = render([{ text: 'x ', link: 'https://a.example/"><script>' }]);
    expect(out).not.toContain('<a ');
    expect(out).not.toContain('<script>');
    expect(render([{ text: 'x ', link: 'javascript:alert(1)' }])).not.toContain('<a ');
  });
});

describe('typedText', () => {
  it('reads Teams HTML back as the person saw it', () => {
    expect(typedText('<p>Hello &amp; welcome</p><p>Line&nbsp;two<br>three</p>')).toBe('Hello & welcome\nLine two\nthree');
  });

  it('gives a link shown as a word as the word and its address', () => {
    expect(typedText('<p>See <a href="https://example.com/a?b=1&amp;c=2">the doc</a></p>')).toBe('See the doc https://example.com/a?b=1&c=2');
    expect(typedText('<p><a href="https://example.com">https://example.com</a></p>')).toBe('https://example.com');
  });

  it('decodes only once', () => {
    expect(typedText('<p>&amp;lt;b&amp;gt;</p>')).toBe('&lt;b&gt;');
    expect(typedText('<p><a href="https://x.example">&amp;lt;</a></p>')).toBe('&lt; https://x.example');
  });

  it('leaves out the quote of a replied-to message', () => {
    const html =
      '<blockquote itemscope="" itemtype="http://schema.skype.com/Reply" itemid="1734000000000"><strong itemprop="mri">Nodstep</strong><p itemprop="preview">Which supplier?</p></blockquote><p>Acme</p>';
    expect(typedText(html)).toBe('Acme');
    expect(quotedMessage(html)).toBe('1734000000000');
  });

  it('finds no quote in an ordinary message, or one with an id it would not trust', () => {
    expect(quotedMessage('<p>hi</p>')).toBeNull();
    expect(quotedMessage('<blockquote>quoted by hand</blockquote>')).toBeNull();
    expect(quotedMessage('<blockquote itemtype="http://schema.skype.com/Reply" itemid="a b<">x</blockquote>')).toBeNull();
  });
});
