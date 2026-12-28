import { describe, expect, it } from 'vitest';

import { XmlError } from '../util/errors';
import {
  XML_DECLARATION,
  XmlWriter,
  assertXmlText,
  attr,
  childElements,
  escapeAttribute,
  escapeText,
  parseXml,
} from './index';

describe('XmlWriter', () => {
  it('writes escaped, well-formed XML that parses back to the same values', () => {
    const tricky = 'a & b < c > d " e\ttab\nline\rcr';
    const xml = new XmlWriter()
      .declaration()
      .open('root', { xmlns: 'urn:x', skipped: undefined, n: 3 })
      .leaf('empty', [{ name: 'v', value: tricky }])
      .open('t')
      .text(tricky)
      .close()
      .open('nothing')
      .close()
      .close()
      .toString();
    expect(xml).toContain('<nothing/>');
    expect(xml).not.toContain('skipped');
    const root = parseXml(xml);
    expect(attr(childElements(root)[0]!, 'v')).toBe(tricky);
    expect(childElements(root)[1]!.children[0]).toBe(tricky);
  });

  it('refuses to serialize with unclosed elements', () => {
    expect(() => new XmlWriter().open('a').toString()).toThrow(/unclosed/);
  });

  it('refuses close() without an open element', () => {
    expect(() => new XmlWriter().close()).toThrow(
      'XmlWriter.close() without an open element',
    );
    expect(() => new XmlWriter().open('a').close().close()).toThrow(Error);
  });

  it('names the innermost unclosed element', () => {
    expect(() => new XmlWriter().open('a').open('b').toString()).toThrow(
      'XmlWriter has unclosed element <b>',
    );
  });

  it('writes raw markup as-is after closing a pending start tag', () => {
    expect(
      new XmlWriter().open('a').raw('<b x="&amp;"/>').close().toString(),
    ).toBe('<a><b x="&amp;"/></a>');
    expect(new XmlWriter().raw('<!--c-->').toString()).toBe('<!--c-->');
  });

  it('skips empty text so an element stays self-closing', () => {
    expect(new XmlWriter().open('a').text('').close().toString()).toBe('<a/>');
    expect(new XmlWriter().text('t').toString()).toBe('t');
  });

  it('writes attributes in the given order with number and boolean values', () => {
    expect(
      new XmlWriter()
        .leaf('a', { z: 1, y: true, x: false, w: undefined, v: '' })
        .leaf('b', [
          { name: 'q', value: '1' },
          { name: 'p', value: '2' },
        ])
        .leaf('c')
        .leaf('d', {})
        .toString(),
    ).toBe('<a z="1" y="true" x="false" v=""/><b q="1" p="2"/><c/><d/>');
  });

  it('closes elements with end tags once they have content', () => {
    expect(
      new XmlWriter()
        .declaration()
        .open('a')
        .open('b')
        .close()
        .text('t')
        .close()
        .toString(),
    ).toBe(`${XML_DECLARATION}<a><b/>t</a>`);
  });
});

describe('escapeText', () => {
  it('escapes markup characters and CR, but not quotes or tabs', () => {
    expect(escapeText('a&b<c>d]]>e\rf"g\th\ni')).toBe(
      'a&amp;b&lt;c&gt;d]]&gt;e&#13;f"g\th\ni',
    );
    expect(escapeText('plain')).toBe('plain');
  });
});

describe('escapeAttribute', () => {
  it('escapes quotes and whitespace that normalization would change', () => {
    expect(escapeAttribute('a&b<c>d"e\tf\ng\rh\'i')).toBe(
      "a&amp;b&lt;c&gt;d&quot;e&#9;f&#10;g&#13;h'i",
    );
  });
});

describe('characters XML cannot carry', () => {
  it.each([
    ['\u0001', '0001'],
    ['\u000B', '000B'],
    ['￾', 'FFFE'],
    ['\uD800', 'D800'],
    ['a\uDC00', 'DC00'],
  ])('refuses %j', (ch, code) => {
    expect(() => escapeText(`x${ch}y`)).toThrow(
      `U+${code} cannot be written to XML`,
    );
    expect(() => escapeAttribute(ch)).toThrow(/cannot be written to XML/);
    expect(() => assertXmlText(ch)).toThrow(XmlError);
  });

  it('accepts tabs, newlines, astral characters and the BMP edges', () => {
    expect(() => assertXmlText('\t\n\r 😀 ퟿�')).not.toThrow();
    expect(escapeText('😀')).toBe('😀');
  });
});
