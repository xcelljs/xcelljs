import type { XmlAttribute } from './index';

import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { XmlError } from '../util/errors';
import { SaxParser } from './index';
import { MAX_CACHED_NAMES, MAX_DEPTH, MAX_NAMESPACES } from './sax';

type Event = [string, ...unknown[]];

function events(chunks: string[]): Event[] {
  const out: Event[] = [];
  const parser = new SaxParser({
    openTag: (name, attributes, selfClosing) =>
      out.push([
        'open',
        name,
        attributes.map((a: XmlAttribute) => `${a.name}=${a.value}`),
        selfClosing,
      ]),
    closeTag: (name) => out.push(['close', name]),
    text: (text) => out.push(['text', text]),
    cdata: (text) => out.push(['cdata', text]),
    comment: (text) => out.push(['comment', text]),
    processingInstruction: (target, data) => out.push(['pi', target, data]),
  });
  for (const chunk of chunks) parser.write(chunk);
  parser.end();
  return out;
}

const SAMPLE =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' +
  '<root xmlns:r="urn:r" a="1" r:id=\'rId1\'>' +
  '<!-- note --><t xml:space="preserve"> A &amp; B &lt;&#x41;&#66;&gt; </t>' +
  '<c/><![CDATA[<raw> & stuff]]><v attr="x&quot;y&#10;z	w">값</v></root>';

describe('SaxParser', () => {
  it('emits events in document order', () => {
    expect(events([SAMPLE])).toEqual([
      ['pi', 'xml', 'version="1.0" encoding="UTF-8" standalone="yes"'],
      ['open', 'root', ['xmlns:r=urn:r', 'a=1', 'r:id=rId1'], false],
      ['comment', ' note '],
      ['open', 't', ['xml:space=preserve'], false],
      ['text', ' A & B <AB> '],
      ['close', 't'],
      ['open', 'c', [], true],
      ['close', 'c'],
      ['cdata', '<raw> & stuff'],
      ['open', 'v', ['attr=x"y\nz w'], false],
      ['text', '값'],
      ['close', 'v'],
      ['close', 'root'],
    ]);
  });

  it('gives the same result for every chunking', () => {
    const whole = events([SAMPLE]);
    for (let size = 1; size <= 17; size++) {
      const chunks: string[] = [];
      for (let i = 0; i < SAMPLE.length; i += size)
        chunks.push(SAMPLE.slice(i, i + size));
      expect(events(chunks)).toEqual(whole);
    }
  });

  it('reports tag spans in the whole document for every chunking', () => {
    const tags = (chunks: string[]) => {
      const out: string[] = [];
      const parser = new SaxParser({
        openTag: (_n, _a, _s, span) =>
          out.push(SAMPLE.slice(span.start, span.end)),
        closeTag: (_n, span) => out.push(SAMPLE.slice(span.start, span.end)),
      });
      for (const chunk of chunks) parser.write(chunk);
      parser.end();
      return out;
    };
    const whole = tags([SAMPLE]);
    expect(whole).toEqual([
      '<root xmlns:r="urn:r" a="1" r:id=\'rId1\'>',
      '<t xml:space="preserve">',
      '</t>',
      '<c/>',
      '<c/>',
      '<v attr="x&quot;y&#10;z\tw">',
      '</v>',
      '</root>',
    ]);
    for (let size = 1; size <= 9; size++) {
      const chunks: string[] = [];
      for (let i = 0; i < SAMPLE.length; i += size)
        chunks.push(SAMPLE.slice(i, i + size));
      expect(tags(chunks)).toEqual(whole);
    }
  });

  it('gives the same events for repeated tags split at any point', () => {
    const xml =
      "<r b='1' c=\"2\"><a b='1'/><a b='x&amp;y' c=\"\"/><a/><a b='3' /></r>";
    const whole = events([xml]);
    for (let i = 1; i < xml.length; i++)
      expect(events([xml.slice(0, i), xml.slice(i)])).toEqual(whole);
    expect(whole).toContainEqual(['open', 'a', ['b=x&y', 'c='], true]);
  });

  it('caps its name cache and still parses names past the cap', () => {
    const count = MAX_CACHED_NAMES + 50;
    const attrs = (n: number) => `<a z:k${n}="${n}"/>`;
    let xml = '<r xmlns:z="urn:z">';
    for (let n = 0; n < count; n++) xml += attrs(n) + attrs(n);
    const parser = new SaxParser({});
    parser.write(xml + '</r>').end();
    const cache = (parser as unknown as { validNames: Set<string> }).validNames;
    expect(cache.size).toBe(MAX_CACHED_NAMES);
    const out = events([xml + attrs(count + 1) + '</r>']);
    expect(out.at(-3)).toEqual([
      'open',
      'a',
      [`z:k${count + 1}=${count + 1}`],
      true,
    ]);
    expect(() => events([`${xml}<a z:k${count - 1}=1/></r>`])).toThrow(
      /unquoted value/,
    );
  });

  it('normalizes CRLF in text', () => {
    expect(events(['<a>x\r\ny\rz</a>'])).toContainEqual(['text', 'x\ny\nz']);
  });

  it.each([
    ['<!DOCTYPE x [<!ENTITY a "b">]><x/>', /DOCTYPE is not allowed/],
    ['<a><b></a>', /does not match/],
    ['<a></a><b/>', /multiple root elements/],
    ['<a/><a/>', /multiple root elements/],
    ['<a></a "x">', /<\/a "x"> does not match <a>/],
    ['<a b="&amp;<"/>', /"<" in attribute "b"/],
    ['<a b="1" b="2"/>', /duplicate attribute/],
    // Second tags with names already seen take the one-pass path first.
    ['<r><a b="1"/><a b="1" b="2"/></r>', /duplicate attribute/],
    ['<r><a b="1"/><a b="1"b="2"/></r>', /missing whitespace/],
    ['<a b=1/>', /unquoted value/],
    ['<a>&foo;</a>', /undefined entity/],
    ['<a>&amp</a>', /unterminated reference/],
    ['<a>&#0;</a>', /invalid character reference/],
    ['<a b="<"/>', /"<" in attribute/],
    ['text<a/>', /text outside the root/],
    ['<a>', /unclosed element/],
    ['', /no root element/],
    ['<a><!-- never ends</a>', /unterminated markup/],
    ['<a><![CDATA[never ends</a>', /unterminated markup/],
    ['<a><?pi never ends</a>', /unterminated markup/],
    ['<a b="x></a>', /unterminated markup/],
    ['<a><!DOC', /unterminated markup/],
    ['<a/><', /unterminated markup/],
    ['<a><??></a>', /processing instruction without a target/],
    ['<a><? x?></a>', /processing instruction without a target/],
    ['<a><!ELEMENT a ANY></a>', /unsupported markup declaration/],
    ['<a><!-></a>', /unsupported markup declaration/],
    ['<1a/>', /invalid element name "1a"/],
    ['<-a/>', /invalid element name "-a"/],
    ['<.a/>', /invalid element name ".a"/],
    ['< a/>', /invalid element name ""/],
    ['<a&b/>', /invalid element name "a&b"/],
    ['<a b/>', /attribute without value in <a>/],
    ['<a b c="1"/>', /invalid attribute name "b c"/],
    ['<a ="1"/>', /invalid attribute name ""/],
    ['<a 1="x"/>', /invalid attribute name "1"/],
    ['<a b="1"c="2"/>', /missing whitespace after attribute "b"/],
    ['<a b="1" / >', /attribute without value in <a>/],
    ['</a>', /unexpected <\/a>/],
    ['<a></b>', /<\/b> does not match <a>/],
    ['<![CDATA[x]]><a/>', /CDATA section outside the root element/],
    ['<a/>x', /text outside the root element/],
    ['<a/>&amp;<b/>', /text outside the root element/],
    ['<a>&;</a>', /undefined entity "&;"/],
    ['<a>&a&amp;</a>', /unterminated reference "&a"/],
    ['<a b="&amp"/>', /unterminated reference/],
    ['<a b="&nbsp;"/>', /undefined entity "&nbsp;"/],
  ])('rejects %s', (xml, message) => {
    expect(() => events([xml])).toThrow(XmlError);
    expect(() => events([xml])).toThrow(message);
  });

  it.each(['constructor', 'toString', '__proto__', 'hasOwnProperty'])(
    'rejects the inherited object property &%s; as an undefined entity',
    (name) => {
      expect(() => events([`<a>&${name};</a>`])).toThrow(
        `undefined entity "&${name};"`,
      );
      expect(() => events([`<a b="&${name};"/>`])).toThrow(XmlError);
    },
  );

  it.each([
    ['&#9;', '\t'],
    ['&#10;', '\n'],
    ['&#13;', '\r'],
    ['&#x20;', ' '],
    ['&#xD7FF;', '\uD7FF'],
    ['&#xE000;', '\uE000'],
    ['&#xFFFD;', '\uFFFD'],
    ['&#x10000;', '\u{10000}'],
    ['&#x10FFFF;', '\u{10FFFF}'],
    ['&#xaBc;', '\u0ABC'],
    ['&#0065;', 'A'],
  ])('decodes the character reference %s', (ref, char) => {
    expect(events([`<a>${ref}</a>`])).toContainEqual(['text', char]);
  });

  it.each([
    '&#x1;',
    '&#8;',
    '&#x1F;',
    '&#xD800;',
    '&#xDFFF;',
    '&#xFFFE;',
    '&#xFFFF;',
    '&#x110000;',
    '&#99999999999999999999;',
    '&#x;',
    '&#;',
    '&#xZZ;',
    '&#X41;',
    '&#65z;',
    '&#x41g;',
    '&#-65;',
    '&# 65;',
  ])('rejects the character reference %s', (ref) => {
    expect(() => events([`<a>${ref}</a>`])).toThrow(
      `invalid character reference "${ref}"`,
    );
  });

  it('normalizes attribute whitespace but keeps character references', () => {
    expect(events(['<a b="x\ty\r\nz&#9;&#10;&#13;"/>'])[0]).toEqual([
      'open',
      'a',
      ['b=x y  z\t\n\r'],
      true,
    ]);
  });

  it('accepts spaces around "=" and before ">"', () => {
    expect(events(['<a  b = \'x\' \n c="y" ></a >'])).toEqual([
      ['open', 'a', ['b=x', 'c=y'], false],
      ['close', 'a'],
    ]);
  });

  it('keeps quotes of the other kind and ">" inside attribute values', () => {
    expect(events(['<a b="it\'s > 1" c=\'say "hi"\'/>'])[0]).toEqual([
      'open',
      'a',
      ["b=it's > 1", 'c=say "hi"'],
      true,
    ]);
  });

  it('normalizes CR in CDATA and keeps entities undecoded there', () => {
    expect(events(['<a><![CDATA[x\r\ny\r&amp;]]></a>'])).toContainEqual([
      'cdata',
      'x\ny\n&amp;',
    ]);
  });

  it('reports comments and processing instructions outside the root', () => {
    expect(
      events(['<!--a--><?pi?>\n<?t  data  here ?><r/><!--b-->\n']),
    ).toEqual([
      ['comment', 'a'],
      ['pi', 'pi', ''],
      ['pi', 't', 'data  here'],
      ['open', 'r', [], true],
      ['close', 'r'],
      ['comment', 'b'],
    ]);
  });

  it('allows trailing whitespace after the root without a final "<"', () => {
    expect(events(['<a/>', '  \r\n\t'])).toEqual([
      ['open', 'a', [], true],
      ['close', 'a'],
    ]);
  });

  it('works without any handler callbacks', () => {
    const parser = new SaxParser({});
    parser.write('<?pi?><!--c--><a b="1"><b/>t<![CDATA[c]]></a>');
    expect(() => parser.end()).not.toThrow();
  });

  it('holds partial markup until the next chunk', () => {
    const cases: [string[], Event[]][] = [
      [
        ['<a><!', '--x--></a>'],
        [
          ['open', 'a', [], false],
          ['comment', 'x'],
          ['close', 'a'],
        ],
      ],
      [
        ['<a><![CD', 'ATA[y]]></a>'],
        [
          ['open', 'a', [], false],
          ['cdata', 'y'],
          ['close', 'a'],
        ],
      ],
      [
        ['<a><?p', 'i d?', '></a>'],
        [
          ['open', 'a', [], false],
          ['pi', 'pi', 'd'],
          ['close', 'a'],
        ],
      ],
      [
        ['<a>x &am', 'p; y</a>'],
        [
          ['open', 'a', [], false],
          ['text', 'x & y'],
          ['close', 'a'],
        ],
      ],
      [
        ['<a b="x>', '"/>'],
        [
          ['open', 'a', ['b=x>'], true],
          ['close', 'a'],
        ],
      ],
      [
        ['<', 'a/', '>'],
        [
          ['open', 'a', [], true],
          ['close', 'a'],
        ],
      ],
    ];
    for (const [chunks, expected] of cases) {
      expect(events(chunks)).toEqual(expected);
    }
  });

  it('refuses a split DOCTYPE once enough of it has arrived', () => {
    const parser = new SaxParser({});
    parser.write('<!DOC');
    expect(() => parser.write('TYPE x>')).toThrow('DOCTYPE is not allowed');
  });

  it('reports error offsets in the whole document across chunks', () => {
    const parser = new SaxParser({});
    parser.write('<root>');
    parser.write('<a>ok</a>');
    let error: unknown;
    try {
      parser.write('<b></c>');
    } catch (e) {
      error = e;
    }
    expect(error).toBeInstanceOf(XmlError);
    expect((error as XmlError).offset).toBe(18);
    expect((error as XmlError).message).toBe(
      '</c> does not match <b> (at offset 18)',
    );
  });

  it('reports entity errors at the offset of the text or value', () => {
    const offsetOf = (xml: string) => {
      try {
        events([xml]);
      } catch (e) {
        return (e as XmlError).offset;
      }
      return undefined;
    };
    expect(offsetOf('<a>ok &bad;</a>')).toBe(3);
    expect(offsetOf('<a x="1" y="&bad;"/>')).toBe(11);
  });

  it('reports unclosed elements and missing roots at the end offset', () => {
    const parser = new SaxParser({});
    parser.write('<a><b>');
    expect(() => parser.end()).toThrow('unclosed element <b> (at offset 6)');
    const empty = new SaxParser({});
    empty.write('  <!-- only a comment -->  ');
    expect(() => empty.end()).toThrow(
      'document has no root element (at offset 27)',
    );
  });

  it('ignores a second end() and refuses write() after end()', () => {
    const parser = new SaxParser({});
    expect(parser.write('<a/>')).toBe(parser);
    parser.end();
    expect(() => parser.end()).not.toThrow();
    expect(() => parser.write('<b/>')).toThrow(XmlError);
    expect(() => parser.write('<b/>')).toThrow('write after end');
  });

  it.each([
    ['text', ' ', '<a>', '<b/></a>'],
    ['a comment', ' ', '<a><!--', '--><b/></a>'],
    ['an attribute', ' ', '<a><b c="', '"/></a>'],
    ['a comment of tag ends', '>', '<a><!--', '--><b/></a>'],
    ['CDATA of tag ends', '>', '<a><![CDATA[', ']]><b/></a>'],
    ['an instruction of tag ends', '>', '<a><?x ', '?><b/></a>'],
    ['an attribute of tag ends', '>', '<a><b c="', '"/></a>'],
  ])('looks once at %s that comes in many pieces', (_what, one, start, end) => {
    const opened: string[] = [];
    const parser = new SaxParser({ openTag: (name) => opened.push(name) });
    const piece = one.repeat(1 << 12);
    const began = cpuMillis();
    parser.write(start);
    // 16 MB. Looking at all of it again with every piece is 32 GB.
    for (let left = 1 << 12; left > 0; left--) parser.write(piece);
    parser.write(end).end();
    expect(opened).toEqual(['a', 'b']);
    expect(cpuMillis() - began).toBeLessThan(3000);
  });

  it.each([
    ['a comment', `<!--${'>'.repeat(5000)}-->`],
    ['CDATA', `<![CDATA[${'>'.repeat(5000)}]]>`],
    ['an instruction', `<?x ${'>'.repeat(5000)}?>`],
    ['a tag', `<c a="${'>'.repeat(5000)}" b='>"'></c>`],
    ['an end tag', `<c></c${' '.repeat(5000)}>`],
    ['text', ' '.repeat(5000)],
    ['short markup', `<!----><?x?><c a='>'/><![CDATA[]]>`],
  ])('reads what follows %s as soon as it is there', (_what, markup) => {
    const text = `<a>${markup}<b/>`;
    const read = (pieces: Iterable<string>) => {
      const told: unknown[] = [];
      const parser = new SaxParser({
        openTag: (name, attributes) => told.push(name, attributes),
        closeTag: (name, span) => told.push(name, span),
        comment: (value) => told.push('comment', value),
        cdata: (value) => told.push('cdata', value),
        processingInstruction: (name, data) => told.push(name, data),
      });
      for (const piece of pieces) parser.write(piece);
      return told;
    };
    const whole = read([text]);
    expect(whole).toContain('b');
    // Cut in two anywhere, and one character at a time; never ended.
    expect(read(text)).toEqual(whole);
    for (
      let at = 1;
      at < text.length;
      at += at < 40 || at > text.length - 40 ? 1 : 997
    )
      expect(read([text.slice(0, at), text.slice(at)])).toEqual(whole);
  });

  it('refuses elements nested past its bound', () => {
    const nested = (depth: number) =>
      new SaxParser({}).write('<a>'.repeat(depth) + '</a>'.repeat(depth)).end();
    expect(() => nested(MAX_DEPTH)).not.toThrow();
    expect(() => nested(MAX_DEPTH + 1)).toThrow(
      `elements nested more than ${MAX_DEPTH} deep (at offset ${3 * MAX_DEPTH})`,
    );
  });

  it('refuses more namespaces in effect at once than its bound', () => {
    const declaring = (count: number) =>
      Array.from({ length: count }, (_, i) => ` xmlns:p${i}="u"`).join('');
    const parse = (text: string) => new SaxParser({}).write(text).end();
    // One element after another may declare its own.
    const half = `<b${declaring(MAX_NAMESPACES / 2)}><c/></b>`;
    expect(() =>
      parse(`<a xmlns="u" xmlnsx="1">${half}${half}${half}</a>`),
    ).not.toThrow();
    expect(() => parse(`<a${declaring(MAX_NAMESPACES)}/>`)).not.toThrow();
    // One declared again takes the place of the one above it.
    const again = `<b${declaring(MAX_NAMESPACES)}>`;
    expect(() =>
      parse(`<a xmlns:p0="u">${again.repeat(20)}${'</b>'.repeat(20)}</a>`),
    ).not.toThrow();
    // It is in effect until the last that declares it ends, and no longer.
    const inner = '<b xmlns:p0="v"></b>';
    expect(() =>
      parse(`<a xmlns:p0="u">${inner}<b${declaring(MAX_NAMESPACES)}/></a>`),
    ).not.toThrow();
    expect(() =>
      parse(`<a xmlns:q="u">${inner}<b${declaring(MAX_NAMESPACES - 1)}/></a>`),
    ).not.toThrow();
    for (const text of [
      `<a${declaring(MAX_NAMESPACES + 1)}/>`,
      `<a xmlns="u"><b${declaring(MAX_NAMESPACES)}/></a>`,
      `<a xmlns:p0="u">${inner}<b${declaring(MAX_NAMESPACES)} xmlns="u"/></a>`,
      `<a xmlns:q="u"><b xmlns:q="v"></b><b${declaring(MAX_NAMESPACES)}/></a>`,
    ])
      expect(() => parse(text)).toThrow(
        `more than ${MAX_NAMESPACES} namespace declarations in effect`,
      );
  });

  it('sees a duplicate among many attributes it has seen before', () => {
    const names = Array.from({ length: 1000 }, (_, i) => ` a${i}=""`).join('');
    const tag = `<b${names}/>`;
    let read = 0;
    const parser = new SaxParser({
      openTag: (_name, attributes) => (read += attributes.length),
    });
    const began = cpuMillis();
    parser.write(`<a>${tag.repeat(1000)}`);
    expect(read).toBe(1_000_000);
    // Each held against all before it is 500 million comparisons.
    expect(cpuMillis() - began).toBeLessThan(1500);
    expect(() => parser.write(`<b${names} a7=""/>`)).toThrow(
      'duplicate attribute "a7"',
    );
  });

  it('reads a tag of very many attributes, and sees a duplicate in it', () => {
    const many = Array.from({ length: 50_000 }, (_, i) => ` a${i}=""`).join('');
    let read = 0;
    const parser = new SaxParser({
      openTag: (_name, attributes) => (read = attributes.length),
    });
    const began = cpuMillis();
    parser.write(`<a${many}/>`).end();
    expect(read).toBe(50_000);
    // Each held against all before it is 1.2 billion comparisons.
    expect(cpuMillis() - began).toBeLessThan(1500);
    expect(() => new SaxParser({}).write(`<a${many} a7=""/>`)).toThrow(
      'duplicate attribute "a7"',
    );
  });
});
