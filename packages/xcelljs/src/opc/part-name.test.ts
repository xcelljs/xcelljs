import { describe, expect, it } from 'vitest';

import { OpcError } from '../util/errors';
import {
  CONTENT_TYPES_ZIP_NAME,
  PACKAGE_ROOT,
  extensionOf,
  isRelationshipsPart,
  partKey,
  partNameToZipName,
  relationshipsPartFor,
  relativeTarget,
  resolveTarget,
  sourceOfRelationshipsPart,
  zipNameToPartName,
} from './part-name';

describe('constants', () => {
  it('names the content types item and the package root', () => {
    expect(CONTENT_TYPES_ZIP_NAME).toBe('[Content_Types].xml');
    expect(PACKAGE_ROOT).toBe('/');
  });
});

describe('zipNameToPartName / partNameToZipName', () => {
  it('adds and strips the leading slash', () => {
    expect(zipNameToPartName('xl/workbook.xml')).toBe('/xl/workbook.xml');
    expect(partNameToZipName('/xl/workbook.xml')).toBe('xl/workbook.xml');
    expect(partNameToZipName('/a')).toBe('a');
  });

  it('takes no name for a part that leads elsewhere as a path', () => {
    for (const name of [
      '../evil.xml',
      'xl/../../evil.xml',
      'xl\\..\\..\\evil.xml',
      '/etc/evil.xml',
      '\\\\host\\evil.xml',
      'C:\\evil.xml',
      'c:evil.xml',
      'xl/./workbook.xml',
      'xl//workbook.xml',
      '',
    ])
      expect(zipNameToPartName(name)).toBeUndefined();
    for (const name of ['xl\\workbook.xml', 'xl/..a/b..'])
      expect(zipNameToPartName(name)).toBe('/' + name);
  });

  it('refuses a relative part name', () => {
    expect(() => partNameToZipName('xl/workbook.xml')).toThrow(OpcError);
    expect(() => partNameToZipName('xl/workbook.xml')).toThrow(
      'part name must start with "/": xl/workbook.xml',
    );
  });

  it.each(['/', '/xl/', '//a.xml', '/xl//a.xml', '/./a.xml', '/xl/../a.xml'])(
    'refuses the part name %s with an empty or dot segment',
    (name) => {
      expect(() => partNameToZipName(name)).toThrow(OpcError);
      expect(() => partNameToZipName(name)).toThrow(
        `invalid part name: ${name}`,
      );
    },
  );
});

describe('partKey', () => {
  it('compares part names case-insensitively', () => {
    expect(partKey('/XL/Workbook.XML')).toBe(partKey('/xl/workbook.xml'));
  });
});

describe('isRelationshipsPart', () => {
  it.each([
    ['/_rels/.rels', true],
    ['/xl/_rels/workbook.xml.rels', true],
    ['/XL/_RELS/WORKBOOK.XML.RELS', true],
    ['_rels/.rels', true],
    ['/xl/workbook.xml', false],
    ['/xl/rels/workbook.xml.rels', false],
    ['/xl/_rels/a/b.rels', false],
    ['/xl/_rels/workbook.xml', false],
    ['/xl/a_rels/b.rels', false],
  ])('%s → %s', (name, expected) => {
    expect(isRelationshipsPart(name)).toBe(expected);
  });
});

describe('relationshipsPartFor / sourceOfRelationshipsPart', () => {
  it.each([
    [PACKAGE_ROOT, '/_rels/.rels'],
    ['/xl/workbook.xml', '/xl/_rels/workbook.xml.rels'],
    ['/doc.xml', '/_rels/doc.xml.rels'],
    ['/a/b/c.bin', '/a/b/_rels/c.bin.rels'],
    ['/xl/', '/xl/_rels/.rels'],
  ])('%s ↔ %s', (source, rels) => {
    expect(relationshipsPartFor(source)).toBe(rels);
    expect(sourceOfRelationshipsPart(rels)).toBe(source);
  });

  it('matches the _rels folder case-insensitively', () => {
    expect(sourceOfRelationshipsPart('/xl/_RELS/workbook.xml.RELS')).toBe(
      '/xl/workbook.xml',
    );
  });

  it('refuses a part that is not a relationships part', () => {
    expect(() => sourceOfRelationshipsPart('/xl/workbook.xml')).toThrow(
      OpcError,
    );
    expect(() => sourceOfRelationshipsPart('/xl/workbook.xml')).toThrow(
      'not a relationships part: /xl/workbook.xml',
    );
    expect(() => sourceOfRelationshipsPart('_rels/.rels')).toThrow(OpcError);
  });
});

describe('resolveTarget', () => {
  it.each([
    ['/xl/workbook.xml', 'worksheets/sheet1.xml', '/xl/worksheets/sheet1.xml'],
    ['/xl/worksheets/sheet1.xml', '../media/a.png', '/xl/media/a.png'],
    ['/xl/workbook.xml', './styles.xml', '/xl/styles.xml'],
    ['/xl/workbook.xml', '/docProps/app.xml', '/docProps/app.xml'],
    [PACKAGE_ROOT, 'xl/workbook.xml', '/xl/workbook.xml'],
    [PACKAGE_ROOT, '/xl/workbook.xml', '/xl/workbook.xml'],
    ['/a.xml', 'b.xml', '/b.xml'],
    ['/xl/workbook.xml', '../../../x.xml', '/x.xml'],
    ['/xl/workbook.xml', 'a//b.xml', '/xl/a/b.xml'],
    ['/xl/workbook.xml', 'sheet.xml#A1', '/xl/sheet.xml'],
    ['/xl/workbook.xml', '#Sheet1!A1', '/xl'],
  ])('%s + %s → %s', (source, target, expected) => {
    expect(resolveTarget(source, target)).toBe(expected);
  });
});

describe('extensionOf', () => {
  it.each([
    ['/xl/workbook.xml', 'xml'],
    ['/xl/media/IMAGE.PNG', 'png'],
    ['/a.b/c', ''],
    ['/_rels/.rels', 'rels'],
    ['/x.tar.gz', 'gz'],
    ['/noext', ''],
    ['/trailing.', ''],
  ])('%s → "%s"', (name, expected) => {
    expect(extensionOf(name)).toBe(expected);
  });
});

describe('relativeTarget', () => {
  it('climbs out of the source folder as far as needed', () => {
    expect(
      relativeTarget('/xl/workbook.xml', '/xl/worksheets/sheet1.xml'),
    ).toBe('worksheets/sheet1.xml');
    expect(
      relativeTarget('/xl/worksheets/sheet1.xml', '/xl/tables/table1.xml'),
    ).toBe('../tables/table1.xml');
    expect(relativeTarget('/a.xml', '/b/c.xml')).toBe('b/c.xml');
  });
});
