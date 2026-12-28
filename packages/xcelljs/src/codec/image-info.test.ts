import { describe, expect, it } from 'vitest';

import { imageInfo, looksLikeSvg } from './image-info';

const bytes = (...parts: (number[] | string)[]) =>
  new Uint8Array(
    parts.flatMap((p) =>
      typeof p === 'string' ? [...p].map((c) => c.charCodeAt(0)) : p,
    ),
  );
const u32 = (n: number) => [
  n >>> 24,
  (n >>> 16) & 255,
  (n >>> 8) & 255,
  n & 255,
];
const le16 = (n: number) => [n & 255, (n >>> 8) & 255];
const le32 = (n: number) => [
  n & 255,
  (n >>> 8) & 255,
  (n >>> 16) & 255,
  (n >>> 24) & 255,
];

const PNG = (w: number, h: number) =>
  bytes(
    [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a],
    u32(13),
    'IHDR',
    u32(w),
    u32(h),
  );
const GIF = (w: number, h: number) => bytes('GIF89a', le16(w), le16(h));
const BMP = (w: number, h: number) =>
  bytes('BM', new Array(12).fill(0), le32(40), le32(w), le32(h));
const CORE = (w: number, h: number) =>
  bytes('BM', new Array(12).fill(0), le32(12), le16(w), le16(h));
const segment = (marker: number, body: number[]) => [
  0xff,
  marker,
  (body.length + 2) >> 8,
  (body.length + 2) & 255,
  ...body,
];
const sof = (marker: number, w: number, h: number) =>
  segment(marker, [8, h >> 8, h & 255, w >> 8, w & 255, 3]);

describe('image headers', () => {
  it('reads PNG, GIF and BMP sizes', () => {
    expect(imageInfo(PNG(300, 2))).toEqual({
      type: 'png',
      width: 300,
      height: 2,
    });
    expect(imageInfo(GIF(16, 9))).toEqual({
      type: 'gif',
      width: 16,
      height: 9,
    });
    // A negative height is a top-down bitmap.
    expect(imageInfo(BMP(40, -30))).toEqual({
      type: 'bmp',
      width: 40,
      height: 30,
    });
    // An OS/2 core header: 16-bit sizes.
    expect(imageInfo(CORE(1, 1))).toEqual({ type: 'bmp', width: 1, height: 1 });
  });

  it('walks JPEG segments to the frame header', () => {
    const jpeg = bytes(
      [0xff, 0xd8],
      segment(0xe0, [1, 2, 3]), // APP0
      [0xff], // fill byte
      [0xff, 0x01], // TEM: no length
      [0xff, 0xd0], // RST0: no length
      segment(0xc4, [0, 0]), // DHT is no frame
      sof(0xc2, 640, 480),
    );
    expect(imageInfo(jpeg)).toEqual({ type: 'jpeg', width: 640, height: 480 });
    expect(imageInfo(bytes([0xff, 0xd8], sof(0xc0, 1, 1)))).toEqual({
      type: 'jpeg',
      width: 1,
      height: 1,
    });
  });

  it.each([
    ['an unknown format', bytes('RIFF....WEBP'), /unsupported image format/],
    ['a single byte', bytes([0x89]), /unsupported image format/],
    ['a truncated PNG', PNG(1, 1).slice(0, 20), /PNG image is truncated/],
    ['a truncated GIF', bytes('GIF8'), /GIF image is truncated/],
    ['a truncated BMP', bytes('BM', [0, 0]), /BMP image is truncated/],
    ['a truncated core BMP', CORE(1, 1).slice(0, 20), /BMP image is truncated/],
    ['a truncated info BMP', BMP(1, 1).slice(0, 24), /BMP image is truncated/],
    [
      'an unknown BMP header',
      bytes('BM', new Array(12).fill(0), le32(16), le32(1), le32(1)),
      /unsupported BMP header \(16 bytes\)/,
    ],
    ['a PNG without size', PNG(0, 5), /PNG image has no size/],
    [
      'a JPEG ending before a frame',
      bytes([0xff, 0xd8], segment(0xe0, [1])),
      /no frame header/,
    ],
    [
      'a JPEG reaching its scan',
      bytes([0xff, 0xd8], segment(0xda, [1, 2])),
      /no frame header/,
    ],
    [
      'a JPEG at its end',
      bytes([0xff, 0xd8, 0xff, 0xd9, 0, 0]),
      /no frame header/,
    ],
    [
      'a JPEG with junk between segments',
      bytes([0xff, 0xd8, 0x00, 0x00, 0x00, 0x00]),
      /no frame header/,
    ],
    [
      'a truncated JPEG frame',
      bytes([0xff, 0xd8, 0xff, 0xc0, 0, 17, 8]),
      /JPEG image is truncated/,
    ],
  ])('refuses %s', (_, data, error) => {
    expect(() => imageInfo(data)).toThrow(error);
  });
});

describe('looksLikeSvg', () => {
  const utf8 = (text: string) => new TextEncoder().encode(text);
  const utf16 = (text: string, big = false) => {
    const data = new Uint8Array(2 + text.length * 2);
    data[0] = big ? 0xfe : 0xff;
    data[1] = big ? 0xff : 0xfe;
    for (let i = 0; i < text.length; i++) {
      const unit = text.charCodeAt(i);
      data[2 + i * 2] = big ? unit >> 8 : unit & 255;
      data[3 + i * 2] = big ? unit & 255 : unit >> 8;
    }
    return data;
  };
  const NS = 'http://www.w3.org/2000/svg';
  /** A root with the namespace bound, as every SVG has it. */
  const svg = (attributes = '', body?: string) =>
    body === undefined
      ? `<svg xmlns="${NS}"${attributes}/>`
      : `<svg xmlns="${NS}"${attributes}>${body}</svg>`;
  const DOCTYPE =
    '<!DOCTYPE svg PUBLIC "-//W3C//DTD SVG 1.1//EN" "svg11.dtd"' +
    ' [<!ENTITY ns "http://www.w3.org/2000/svg]>">]>';

  it.each([
    ['a bare root', utf8(svg())],
    [
      'a prefixed root with children',
      utf8(`<s:svg xmlns:s="${NS}"><s:g/></s:svg>\n`),
    ],
    [
      'a declaration and a long comment first',
      utf8(`<?xml version="1.0"?>\n<!--${'x'.repeat(4100)}-->\n${svg()}`),
    ],
    [
      'a namespace the doctype declares as an entity',
      utf8(`${DOCTYPE}\n<svg xmlns="&ns;"><g/></svg><!--after-->`),
    ],
    ['a `>` inside an attribute', utf8(svg(' viewBox="0>0"'))],
    [
      'a comment inside the internal subset',
      utf8(`<!DOCTYPE svg [<!-- it's [one] --> <!ENTITY a "b">]>${svg()}`),
    ],
    [
      'an end tag written again in a trailing comment',
      utf8(`${svg('', '<g/>')}<!-- ends with </svg> -->`),
    ],
    [
      'markup around the content',
      utf8(
        svg('', '<?a b?><![CDATA[</svg>]]><style>a > b { fill: red }</style>'),
      ),
    ],
    ['the namespace bound with single quotes', utf8(`<svg xmlns='${NS}'/>`)],
    [
      'a namespace spelled with a decimal character reference',
      utf8('<svg xmlns="http://www.w3.org/2000/sv&#103;"/>'),
    ],
    [
      'a namespace spelled with a hex character reference',
      utf8('<svg xmlns="http://www.w3.org/2000/sv&#x67;"/>'),
    ],
    [
      'UTF-16LE with the mark',
      utf16(`<?xml version="1.0" encoding="UTF-16"?>${svg()}`),
    ],
    ['UTF-16BE with the mark', utf16(svg(), true)],
  ])('takes %s', (_, data) => {
    expect(looksLikeSvg(data)).toBe(true);
  });

  it.each([
    ['an image', bytes([0x89], 'PNG')],
    ['an HTML page holding one', utf8(`<html><body>${svg()}</body></html>`)],
    [
      'one inside a comment',
      utf8(`<?xml version="1.0"?><!--${svg()}--><plan/>`),
    ],
    ['a root in another namespace', utf8('<svg xmlns="urn:not-svg"/>')],
    [
      'a namespace that merely holds an entity',
      utf8('<svg xmlns="urn:not-svg&amp;x"/>'),
    ],
    ['a namespace that is a known entity', utf8('<svg xmlns="&lt;"/>')],
    [
      'a namespace with a character reference outside Unicode',
      utf8('<svg xmlns="http://www.w3.org/2000/sv&#1114112;"/>'),
    ],
    [
      'a namespace spliced together by dropping a bad reference',
      utf8('<svg xmlns="http://www.w3.org/2000/sv&#x110000;g"/>'),
    ],
    [
      'a namespace spliced together by dropping a surrogate',
      utf8('<svg xmlns="http://www.w3.org/2000/sv&#xD800;g"/>'),
    ],
    ['a root with no namespace', utf8('<svg/>')],
    ['a prefix the root does not bind', utf8(`<s:svg xmlns="${NS}"/>`)],
    ['a root that only looks like one', utf8(`<svgx xmlns="${NS}"/>`)],
    ['a root in the wrong case', utf8(`<SVG xmlns="${NS}"/>`)],
    ['text before the root', utf8(`hi ${svg()}`)],
    ['a comment that never ends', utf8(`<!--${svg()}`)],
    ['a root that never ends', utf8('<svg width="1"')],
    ['an attribute that never ends', utf8('<svg width="1/>')],
    ['a doctype that never ends', utf8(`<!DOCTYPE svg [${svg()}`)],
    [
      'a doctype whose comment never ends',
      utf8(`<!DOCTYPE svg [<!--x${svg()}`),
    ],
    [
      'a doctype whose entity never ends',
      utf8(`<!DOCTYPE svg [<!ENTITY ns "x>${svg()}`),
    ],
    ['a root that is never closed', utf8(`<svg xmlns="${NS}"><g/>`)],
    ['an end tag that never ends', utf8(`<svg xmlns="${NS}"><g/></svg`)],
    [
      'an end tag inside a comment that never ends',
      utf8(`<svg xmlns="${NS}"><!--</svg>`),
    ],
    [
      'an end tag inside CDATA that never ends',
      utf8(`<svg xmlns="${NS}"><![CDATA[</svg>`),
    ],
    [
      'an end tag inside an instruction that never ends',
      utf8(`<svg xmlns="${NS}"><?a </svg>`),
    ],
    ['tags that do not match', utf8(`<svg xmlns="${NS}"><g></svg>`)],
    ['an inner tag that never ends', utf8(`<svg xmlns="${NS}"><g `)],
    ['something after the end tag', utf8(`${svg('', '<g/>')}junk`)],
    ['something after an empty root', utf8(`${svg()}junk`)],
  ])('refuses %s', (_, data) => {
    expect(looksLikeSvg(data)).toBe(false);
  });
});
