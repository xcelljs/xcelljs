import { describe, expect, it } from 'vitest';

import { OpcError, XmlError } from '../util/errors';
import { ContentTypes } from './content-types';

const NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
const types = (body: string, root = 'Types') =>
  `<${root} xmlns="${NS}">${body}</${root}>`;

describe('ContentTypes.parse', () => {
  it('reads defaults by extension and overrides by part name, case-insensitively', () => {
    const ct = ContentTypes.parse(
      types(
        '<Default Extension="XML" ContentType="application/xml"/>' +
          '<Default Extension="png" ContentType="image/png"/>' +
          '<Override PartName="/xl/Workbook.xml" ContentType="wb"/>',
      ),
    );
    expect(ct.get('/a/b.xml')).toBe('application/xml');
    expect(ct.get('/A/B.XML')).toBe('application/xml');
    expect(ct.get('/media/x.PNG')).toBe('image/png');
    expect(ct.get('/xl/workbook.xml')).toBe('wb');
    expect(ct.get('/XL/WORKBOOK.XML')).toBe('wb');
    expect(ct.get('/x.bin')).toBeUndefined();
    expect(ct.get('/noext')).toBeUndefined();
  });

  it('accepts a prefixed root and ignores foreign elements', () => {
    const ct = ContentTypes.parse(
      `<c:Types xmlns:c="${NS}"><c:Default Extension="xml" ContentType="x"/><Other/></c:Types>`,
    );
    expect(ct.get('/a.xml')).toBe('x');
    expect(ct.serialize()).not.toContain('Other');
  });

  it('refuses a wrong root element', () => {
    expect(() => ContentTypes.parse(types('', 'Relationships'))).toThrow(
      OpcError,
    );
    expect(() => ContentTypes.parse(types('', 'Relationships'))).toThrow(
      '[Content_Types].xml: root element is not <Types>',
    );
  });

  it.each(['<Default ContentType="x"/>', '<Default Extension="xml"/>'])(
    'refuses an incomplete Default: %s',
    (body) => {
      expect(() => ContentTypes.parse(types(body))).toThrow(
        '[Content_Types].xml: <Default> needs Extension and ContentType',
      );
    },
  );

  it.each(['<Override ContentType="x"/>', '<Override PartName="/a.xml"/>'])(
    'refuses an incomplete Override: %s',
    (body) => {
      expect(() => ContentTypes.parse(types(body))).toThrow(
        '[Content_Types].xml: <Override> needs PartName and ContentType',
      );
    },
  );

  it('propagates XML errors', () => {
    expect(() => ContentTypes.parse('<Types>')).toThrow(XmlError);
  });
});

describe('ContentTypes', () => {
  it('prefers an Override over the Default', () => {
    const ct = new ContentTypes();
    ct.setDefault('xml', 'application/xml');
    ct.set('/a.xml', 'special');
    expect(ct.get('/a.xml')).toBe('special');
    expect(ct.get('/b.xml')).toBe('application/xml');
  });

  it('uses no Override when the Default already matches', () => {
    const ct = new ContentTypes();
    ct.setDefault('xml', 'application/xml');
    ct.set('/a.xml', 'special');
    ct.set('/A.XML', 'application/xml');
    expect(ct.get('/a.xml')).toBe('application/xml');
    expect(ct.serialize()).not.toContain('Override');
  });

  it('replaces an Override case-insensitively, keeping the latest spelling', () => {
    const ct = new ContentTypes();
    ct.set('/a.bin', 'one');
    ct.set('/A.BIN', 'two');
    const xml = ct.serialize();
    expect(xml).toContain('<Override PartName="/A.BIN" ContentType="two"/>');
    expect(xml.match(/<Override/g)).toHaveLength(1);
  });

  it('replaces a Default case-insensitively', () => {
    const ct = new ContentTypes();
    ct.setDefault('PNG', 'one');
    ct.setDefault('png', 'two');
    expect(ct.get('/x.Png')).toBe('two');
    expect(ct.serialize().match(/<Default/g)).toHaveLength(1);
  });

  it('removes Overrides only', () => {
    const ct = new ContentTypes();
    ct.setDefault('xml', 'application/xml');
    ct.set('/a.xml', 'special');
    ct.remove('/A.xml');
    expect(ct.get('/a.xml')).toBe('application/xml');
    ct.remove('/missing.bin');
    expect(ct.get('/missing.bin')).toBeUndefined();
  });

  it('clones independently', () => {
    const ct = new ContentTypes();
    ct.setDefault('xml', 'application/xml');
    ct.set('/a.bin', 'bin');
    const copy = ct.clone();
    copy.set('/b.bin', 'other');
    copy.setDefault('png', 'image/png');
    copy.remove('/a.bin');
    expect(ct.get('/a.bin')).toBe('bin');
    expect(ct.get('/b.bin')).toBeUndefined();
    expect(ct.get('/c.png')).toBeUndefined();
    expect(copy.get('/a.bin')).toBeUndefined();
    expect(copy.get('/b.bin')).toBe('other');
    expect(copy.get('/a.xml')).toBe('application/xml');
  });

  it('serializes Defaults before Overrides, as written, and parses back', () => {
    const ct = new ContentTypes();
    ct.set('/Xl/A&B.bin', 'x"y');
    ct.setDefault('Rels', 'r');
    const xml = ct.serialize();
    expect(xml).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        `<Types xmlns="${NS}">` +
        '<Default Extension="Rels" ContentType="r"/>' +
        '<Override PartName="/Xl/A&amp;B.bin" ContentType="x&quot;y"/>' +
        '</Types>',
    );
    const back = ContentTypes.parse(xml);
    expect(back.get('/xl/a&b.bin')).toBe('x"y');
    expect(back.get('/_rels/.rels')).toBe('r');
    expect(back.serialize()).toBe(xml);
  });

  it('serializes an empty Types element', () => {
    expect(new ContentTypes().serialize()).toContain(`<Types xmlns="${NS}"/>`);
  });
});
