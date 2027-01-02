import { describe, expect, it } from 'vitest';

import { splice } from '../xml';
import {
  validationExtensionEdits,
  validationExtensions,
  validationExtensionsRest,
  writeValidationExtensions,
} from './validation-extensions';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';
const NONE = new Map<string, string>();

const f = (n: 1 | 2, text: string) =>
  `<x14:formula${n}><xm:f>${text}</xm:f></x14:formula${n}>`;
const rule = (body: string, attributes = '') =>
  `<x14:dataValidation type="list"${attributes}>${body}</x14:dataValidation>`;
const cells = (sqref: string) => `<xm:sqref>${sqref}</xm:sqref>`;
const ext = (rules: string, attributes = ' count="2"', beside = '') =>
  `<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="${X14}"><x14:dataValidations${attributes} xmlns:xm="${XM}">${rules}</x14:dataValidations></ext>${beside}</extLst>`;

const LIST = rule(
  f(1, 'Lists!$A$1:$A$3') + cells('B2:B9 D2'),
  ` xmlns:xr="${XR}" xr:uid="{1}"`,
);
const BETWEEN = rule(f(1, 'S&amp;P!A1') + f(2, '9') + cells('C1'));

describe('data validations of an <extLst>', () => {
  it('reads the rules in full', () => {
    const [list, between] = validationExtensions(ext(LIST + BETWEEN), NONE);
    expect(list).toMatchObject({
      xml: LIST,
      sqref: 'B2:B9 D2',
      formula1: 'Lists!$A$1:$A$3',
      revisionIds: ['xr:uid'],
    });
    expect(list).not.toHaveProperty('formula2');
    expect(between).toMatchObject({
      formula1: 'S&P!A1',
      formula2: '9',
      revisionIds: [],
    });
    expect(
      validationExtensions(ext(rule(cells('A1'))), NONE)[0],
    ).not.toHaveProperty('formula1');
  });

  it('leaves out a group holding anything it does not read', () => {
    for (const odd of [
      '<x14:other/>',
      '<!-- note -->',
      rule(f(1, 'A1')),
      rule(cells('')),
      rule(cells('nowhere')),
      rule(cells('A1') + cells('A2')),
      rule(cells('A1') + '<x14:other/>'),
      rule(cells('A1') + '<x14:formula1/>'),
      rule(cells('A1') + '<x14:formula1><x14:f>A1</x14:f></x14:formula1>'),
      rule(cells('A1') + f(1, 'A1<xm:b/>')),
      rule(cells('A1'), ' xmlns:z="urn:z" z:at="Lists!A1"'),
      rule(cells('A1'), ' xmlns:z="urn:z" z:uid="1"'),
    ]) {
      const markup = ext(LIST + odd);
      expect(validationExtensions(markup, NONE), odd).toEqual([]);
      expect(validationExtensionsRest(markup, NONE), odd).toBe(markup);
    }
  });

  it('tells what is left beside the rules', () => {
    expect(validationExtensionsRest(ext(LIST), NONE)).toBe('');
    expect(
      validationExtensionsRest(ext(LIST, '', '<ext uri="x"/>'), NONE),
    ).toBe('<extLst><ext uri="x"/></extLst>');
    expect(validationExtensionsRest('<extLst/>', NONE)).toBe('');
  });

  it('writes each rule where it was, counting them', () => {
    const markup = ext(LIST + BETWEEN);
    expect(writeValidationExtensions(markup, NONE, [[LIST], [BETWEEN]])).toBe(
      markup,
    );
    expect(
      writeValidationExtensions(markup, NONE, [['<a/>', '<b/>'], [BETWEEN]]),
    ).toBe(ext(`<a/><b/>${BETWEEN}`, ' count="3"'));
    expect(writeValidationExtensions(markup, NONE, [[], [BETWEEN]])).toBe(
      ext(BETWEEN, ' count="1"'),
    );
    expect(
      writeValidationExtensions(ext(LIST + BETWEEN, ''), NONE, [[], [BETWEEN]]),
    ).toBe(ext(BETWEEN, ''));
    expect(writeValidationExtensions(markup, NONE, [[], []])).toBe('');
  });

  it('puts what they read through a map', () => {
    const markup = ext(LIST + BETWEEN);
    const edits = validationExtensionEdits(markup, NONE, (formula) =>
      formula.replace('Lists!', 'New!'),
    );
    expect(edits).toHaveLength(1);
    expect(splice(markup, edits)).toBe(markup.replace('Lists!', 'New!'));
  });
});
