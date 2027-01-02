import type { ExcelDate } from '../model/date';
import type { CellValue, FormulaValue } from '../model/value';
import type { DecodeContext, SheetContext } from './worksheet';

import { describe, expect, it } from 'vitest';

import { MAX_COLUMNS, MAX_ROWS } from '../model/address';
import { assertNamespacesBound } from '../testing/namespaces';
import { SpreadsheetError, WriteError } from '../util/errors';
import { getAttribute, withAttribute } from './attributes';
import { HYPERLINK_RELATIONSHIP } from './hyperlinks';
import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_RELATIONSHIPS,
  Spelling,
} from './namespace';
import { SharedStringsPart, parseStringItem } from './shared-strings';
import { StylesPart } from './styles';
import {
  MAX_STRING_LENGTH,
  SheetDecoder,
  WorksheetPart,
  checkCell,
} from './worksheet';

const open = `<worksheet xmlns="${NS_MAIN}">`;
const sheet = (data: string, before = '<dimension ref="A1"/>', after = '') =>
  `${open}${before}<sheetData>${data}</sheetData>${after}</worksheet>`;

const STYLES =
  `<styleSheet xmlns="${NS_MAIN}">` +
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>' +
  '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
  '<cellXfs count="3"><xf/><xf numFmtId="164" applyNumberFormat="1"/><xf numFmtId="2"/></cellXfs></styleSheet>';

function context(overrides: Partial<SheetContext> = {}): SheetContext {
  return {
    sharedStrings: SharedStringsPart.parse(
      `<sst xmlns="${NS_MAIN}" count="2" uniqueCount="2"><si><t>zero</t></si>` +
        '<si><r><rPr><b/></rPr><t>one</t></r></si></sst>',
    ),
    styles: StylesPart.parse(STYLES),
    dateSystem: 1900,
    ...overrides,
  };
}

const date = (
  year: number,
  month: number,
  day: number,
  hour = 0,
  minute = 0,
): ExcelDate => ({
  year,
  month,
  day,
  hour,
  minute,
  second: 0,
  millisecond: 0,
});

/** The `<sheetData>` content of a serialized sheet. */
function sheetData(xml: string): string {
  const match = /<sheetData>(.*)<\/sheetData>/.exec(xml);
  return match ? match[1]! : '';
}

describe('worksheet decoding', () => {
  it('decodes every cell type', () => {
    const ctx = context();
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1" spans="1:9" ht="20" customHeight="1">' +
          '<c r="A1" t="s"><v>0</v></c>' +
          '<c r="B1" t="str"><v>a_x0009_b</v></c>' +
          '<c r="C1" t="inlineStr"><is><t>inline</t></is></c>' +
          '<c r="D1" t="b"><v> 1 </v></c>' +
          '<c r="E1" t="e"><v>#N/A</v></c>' +
          '<c r="F1" t="d"><v>2024-01-02T03:04:05</v></c>' +
          '<c r="G1"><v>1.5</v></c>' +
          '<c r="H1" s="2"/>' +
          '<c r="I1" t="s"><v>1</v></c>' +
          '</row>',
      ),
      ctx,
    );
    const values = [...part.rows.get(1)!.cells].map(([col, c]) => [
      col,
      c.value,
      c.style,
    ]);
    expect(values).toEqual([
      [1, { kind: 'string', value: 'zero' }, 0],
      [2, { kind: 'string', value: 'a\tb' }, 0],
      [3, { kind: 'string', value: 'inline' }, 0],
      [4, { kind: 'boolean', value: true }, 0],
      [5, { kind: 'error', code: '#N/A' }, 0],
      [6, { kind: 'date', value: { ...date(2024, 1, 2, 3, 4), second: 5 } }, 0],
      [7, { kind: 'number', value: 1.5 }, 0],
      [8, { kind: 'empty' }, 2],
      [9, ctx.sharedStrings!.get(1), 0],
    ]);
    // Rich text is the table's own entry, so writing it back reuses the index.
    expect(part.cell(1, 9)!.value).toBe(ctx.sharedStrings!.get(1));
    expect(part.rows.get(1)!.attributes).toEqual([
      { name: 'ht', value: '20' },
      { name: 'customHeight', value: '1' },
    ]);
    expect(part.isModified).toBe(false);
    expect(part.serialize(ctx)).toBeUndefined();
  });

  it('decodes missing and unusual values', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row>' +
          '<c t="s"/><c t="str"/><c t="inlineStr"><v>plain</v></c><c t="inlineStr"/>' +
          '<c t="b"/><c t="b"><v>true</v></c><c t="b"><v>0</v></c>' +
          '<c t="e"/><c t="d"/><c t="d"><v>2023-02-29</v></c>' +
          '<c><v> </v></c><c><v/></c>' +
          '</row><row><c><v>2</v></c></row>',
      ),
      { sharedStrings: undefined, dateSystem: 1900 },
    );
    expect([...part.rows.get(1)!.cells.values()].map((c) => c.value)).toEqual([
      { kind: 'empty' },
      { kind: 'string', value: '' },
      { kind: 'string', value: 'plain' },
      { kind: 'string', value: '' },
      { kind: 'empty' },
      { kind: 'boolean', value: true },
      { kind: 'boolean', value: false },
      { kind: 'empty' },
      { kind: 'empty' },
      { kind: 'empty' },
      { kind: 'empty' },
      { kind: 'empty' },
    ]);
    // Rows and cells without `r` follow the previous one.
    expect(part.cell(2, 1)!.value).toEqual({ kind: 'number', value: 2 });
  });

  it('reads numbers with date formats as dates, following the date system', () => {
    const cells =
      '<row r="1"><c r="A1" s="1"><v>45293</v></c><c r="B1" s="1"><v>-1</v></c>' +
      '<c r="C1" s="2"><v>45293</v></c></row>';
    const part = WorksheetPart.parse(sheet(cells), context());
    expect(part.cell(1, 1)!.value).toEqual({
      kind: 'date',
      value: date(2024, 1, 2),
    });
    // Outside the date range: stays a number.
    expect(part.cell(1, 2)!.value).toEqual({ kind: 'number', value: -1 });
    expect(part.cell(1, 3)!.value).toEqual({ kind: 'number', value: 45293 });

    const p1904 = WorksheetPart.parse(
      sheet(cells),
      context({ dateSystem: 1904 }),
    );
    expect(p1904.cell(1, 1)!.value).toEqual({
      kind: 'date',
      value: date(2028, 1, 3),
    });

    // Without a styles part numbers stay numbers.
    const noStyles = WorksheetPart.parse(sheet(cells), {
      sharedStrings: undefined,
      dateSystem: 1900,
    });
    expect(noStyles.cell(1, 1)!.value).toEqual({
      kind: 'number',
      value: 45293,
    });
  });

  it('decodes formulas and keeps unmodelled formula attributes', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1">' +
          '<c r="A1"><f>SUM(B1:C1)</f><v>3</v></c>' +
          '<c r="B1" t="str"><f ca="1">"x"&amp;"_x0041_"</f><v>xA</v></c>' +
          '<c r="C1"><f t="shared" ref="C1:C2" si="0">D1</f><v>1</v></c>' +
          '<c r="D1"><f t="array" ref="D1:D2" aca="1">E1:E2*2</f><v>2</v></c>' +
          '<c r="E1"><f t="array">X</f></c>' +
          '<c r="F1"><f t="array" ref="bad">Y</f></c>' +
          '<c r="G1" cm="1"><f t="dataTable" ref="G1:H2" dt2D="1"/></c>' +
          '</row>' +
          '<row r="2"><c r="C2"><f t="shared" si="0"/><v>2</v></c></row>',
      ),
      context(),
    );
    expect(part.cell(1, 1)).toEqual({
      value: {
        kind: 'formula',
        formula: 'SUM(B1:C1)',
        result: { kind: 'number', value: 3 },
      },
      style: 0,
    });
    expect(part.cell(1, 2)).toEqual({
      value: {
        kind: 'formula',
        formula: '"x"&"A"',
        result: { kind: 'string', value: 'xA' },
      },
      style: 0,
      formulaAttributes: [{ name: 'ca', value: '1' }],
    });
    expect(part.cell(1, 3)!.value).toEqual({
      kind: 'formula',
      formula: 'D1',
      result: { kind: 'number', value: 1 },
      shared: { index: 0, ref: 'C1:C2' },
    });
    expect(part.cell(2, 3)!.value).toEqual({
      kind: 'formula',
      formula: '',
      result: { kind: 'number', value: 2 },
      shared: { index: 0 },
    });
    expect(part.cell(1, 4)).toEqual({
      value: {
        kind: 'formula',
        formula: 'E1:E2*2',
        result: { kind: 'number', value: 2 },
        array: { ref: 'D1:D2' },
      },
      style: 0,
      formulaAttributes: [{ name: 'aca', value: '1' }],
    });
    expect(part.cell(1, 5)).toEqual({
      value: { kind: 'formula', formula: 'X' },
      style: 0,
      formulaAttributes: [{ name: 't', value: 'array' }],
    });
    expect(part.cell(1, 6)!.value).toEqual({
      kind: 'formula',
      formula: 'Y',
      array: { ref: 'bad' },
    });
    expect(part.cell(1, 7)).toEqual({
      value: { kind: 'formula', formula: '' },
      style: 0,
      attributes: [{ name: 'cm', value: '1' }],
      formulaAttributes: [
        { name: 't', value: 'dataTable' },
        { name: 'ref', value: 'G1:H2' },
        { name: 'dt2D', value: '1' },
      ],
    });
  });

  it('keeps unknown row and cell children as extra', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><v>1</v><extLst><ext uri="u"><a/></ext></extLst><z/></c>' +
          '<extLst><ext/></extLst><e:x xmlns:e="urn:e"><y/></e:x></row>',
      ),
      context(),
    );
    expect(part.rows.get(1)!.extra).toBe(
      '<extLst><ext/></extLst><e:x xmlns:e="urn:e"><y/></e:x>',
    );
    expect(part.cell(1, 1)).toEqual({
      value: { kind: 'number', value: 1 },
      style: 0,
      extra: '<extLst><ext uri="u"><a/></ext></extLst><z/>',
    });
  });

  it('ignores nested markup outside sheetData and inside <v>', () => {
    const part = WorksheetPart.parse(
      `${open}<sheetViews><sheetView><selection><x/></selection></sheetView></sheetViews>` +
        '<sheetData><row r="1"><c r="A1"><v>4<q/>2</v></c>' +
        '<c r="B1"><f><![CDATA[1<2]]></f><v><![CDATA[1]]></v></c></row></sheetData>' +
        '<headerFooter><oddHeader><![CDATA[&C]]></oddHeader></headerFooter></worksheet>',
      context(),
    );
    expect(part.cell(1, 1)!.value).toEqual({ kind: 'number', value: 42 });
    expect(part.cell(1, 2)!.value).toEqual({
      kind: 'formula',
      formula: '1<2',
      result: { kind: 'number', value: 1 },
    });
  });

  it('rejects malformed sheets', () => {
    const ctx = context();
    const parse = (data: string) => () => WorksheetPart.parse(sheet(data), ctx);
    expect(parse('<row r="1"><c r="A1" t="s"><v>9</v></c></row>')).toThrow(
      'A1: shared string 9 does not exist',
    );
    expect(() =>
      WorksheetPart.parse(
        sheet('<row r="2"><c r="B2" t="s"><v>0</v></c></row>'),
        {
          sharedStrings: undefined,
          dateSystem: 1900,
        },
      ),
    ).toThrow('B2: shared string 0 does not exist');
    expect(parse('<row r="1"><c r="C1"><v>abc</v></c></row>')).toThrow(
      'C1: invalid number "abc"',
    );
    expect(parse('<row r="0"/>')).toThrow('invalid row number: 0');
    expect(parse('<row r="x"/>')).toThrow('invalid row number: x');
    expect(parse(`<row r="${MAX_ROWS + 1}"/>`)).toThrow(SpreadsheetError);
    expect(parse('<row r="1"><c r="1A"/></row>')).toThrow(
      'invalid cell reference: 1A',
    );
    expect(parse('<mergeCell/>')).toThrow(
      'unexpected <mergeCell> in <sheetData>',
    );
    expect(() =>
      WorksheetPart.parse(`${open}<dimension ref="A1"/></worksheet>`, ctx),
    ).toThrow('worksheet has no <sheetData>');
    expect(() => WorksheetPart.parse('<worksheet/>', ctx)).toThrow(
      SpreadsheetError,
    );
  });
});

describe('worksheet encoding', () => {
  it('writes every value type with shared strings', () => {
    const ctx = context();
    const part = WorksheetPart.create();
    const values: CellValue[] = [
      { kind: 'number', value: 1.5 },
      { kind: 'boolean', value: true },
      { kind: 'boolean', value: false },
      { kind: 'error', code: '#DIV/0!' },
      { kind: 'string', value: 'zero' },
      { kind: 'string', value: 'new' },
      { kind: 'richText', runs: [{ text: 'r', font: { italic: true } }] },
      { kind: 'empty' },
    ];
    values.forEach((value, i) => part.setCell(1, i + 1, value));
    part.setCell(2, 2, { kind: 'empty' }, 2);
    expect(part.isModified).toBe(true);
    const xml = part.serialize(ctx)!;
    expect(sheetData(xml)).toBe(
      '<row r="1"><c r="A1"><v>1.5</v></c><c r="B1" t="b"><v>1</v></c>' +
        '<c r="C1" t="b"><v>0</v></c><c r="D1" t="e"><v>#DIV/0!</v></c>' +
        '<c r="E1" t="s"><v>0</v></c><c r="F1" t="s"><v>2</v></c>' +
        '<c r="G1" t="s"><v>3</v></c><c r="H1"/></row>' +
        '<row r="2"><c r="B2" s="2"/></row>',
    );
    expect(xml).toContain('<dimension ref="A1:H2"/>');
    expect(ctx.sharedStrings!.serialize()).toContain(
      '<si><t>new</t></si><si><r><rPr><i/></rPr><t>r</t></r></si></sst>',
    );
  });

  it('writes inline strings when there is no shared strings part', () => {
    const part = WorksheetPart.create();
    part.setCell(1, 1, { kind: 'string', value: ' a<b ' });
    part.setCell(1, 2, { kind: 'richText', runs: [{ text: 'x' }] });
    expect(
      sheetData(part.serialize(context({ sharedStrings: undefined }))!),
    ).toBe(
      '<row r="1"><c r="A1" t="inlineStr"><is><t xml:space="preserve"> a&lt;b </t></is></c>' +
        '<c r="B1" t="inlineStr"><is><r><t>x</t></r></is></c></row>',
    );
  });

  it('writes formulas with their cached results', () => {
    const part = WorksheetPart.create();
    part.setCell(1, 1, {
      kind: 'formula',
      formula: 'A2+1',
      result: { kind: 'number', value: 2 },
    });
    part.setCell(1, 2, {
      kind: 'formula',
      formula: '"a"&"<"',
      result: { kind: 'string', value: 'a<' },
    });
    part.setCell(1, 3, {
      kind: 'formula',
      formula: 'R()',
      result: { kind: 'richText', runs: [{ text: 'p' }, { text: 'q' }] },
    });
    part.setCell(1, 4, { kind: 'formula', formula: 'NOW()' });
    part.setCell(1, 5, {
      kind: 'formula',
      formula: 'F1',
      shared: { index: 0, ref: 'E1:E2' },
      result: { kind: 'boolean', value: true },
    });
    part.setCell(2, 5, { kind: 'formula', formula: '', shared: { index: 0 } });
    part.setCell(1, 6, {
      kind: 'formula',
      formula: 'G1:G2',
      array: { ref: 'F1:F2' },
      result: { kind: 'error', code: '#REF!' },
    });
    expect(sheetData(part.serialize(context())!)).toBe(
      '<row r="1"><c r="A1"><f>A2+1</f><v>2</v></c>' +
        '<c r="B1" t="str"><f>"a"&amp;"&lt;"</f><v>a&lt;</v></c>' +
        '<c r="C1" t="str"><f>R()</f><v>pq</v></c>' +
        '<c r="D1"><f>NOW()</f></c>' +
        '<c r="E1" t="b"><f t="shared" ref="E1:E2" si="0">F1</f><v>1</v></c>' +
        '<c r="F1" t="e"><f t="array" ref="F1:F2">G1:G2</f><v>#REF!</v></c></row>' +
        '<row r="2"><c r="E2"><f t="shared" si="0"/></c></row>',
    );
  });

  it('round-trips raw cell, formula and row attributes and extras', () => {
    const ctx = context();
    const text = sheet(
      '<row r="1" ht="30" customHeight="1"><c r="A1" s="2" cm="1"><f ca="1">RAND()</f><v>0.5</v>' +
        '<extLst/></c><extLst><ext/></extLst></row><row r="3" hidden="1"/><row r="4"/>' +
        '<row r="5"><e:x xmlns:e="urn:e"/></row>',
      '<dimension ref="A1:A5"/><cols><col min="1" max="1" width="9"/></cols>',
      '<mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>',
    );
    const part = WorksheetPart.parse(text, ctx);
    part.markModified();
    expect(part.serialize(ctx)).toBe(
      sheet(
        '<row r="1" ht="30" customHeight="1"><c r="A1" s="2" cm="1"><f ca="1">RAND()</f><v>0.5</v>' +
          '<extLst/></c><extLst><ext/></extLst></row><row r="3" hidden="1"/>' +
          '<row r="5"><e:x xmlns:e="urn:e"/></row>',
        '<dimension ref="A1"/><cols><col min="1" max="1" width="9"/></cols>',
        '<mergeCells count="1"><mergeCell ref="B1:C1"/></mergeCells>',
      ),
    );
  });

  it('expands a self-closing sheetData and works without a dimension', () => {
    const text = `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData /><x:pageMargins/></x:worksheet>`;
    const part = WorksheetPart.parse(text, context());
    part.markModified();
    expect(part.serialize(context())).toBe(text);
    part.setCell(2, 3, { kind: 'number', value: 7 });
    expect(part.serialize(context())).toBe(
      `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData><x:row r="2"><x:c r="C2"><x:v>7</x:v></x:c></x:row>` +
        '</x:sheetData><x:pageMargins/></x:worksheet>',
    );
  });

  it('rewrites a <col> spelled with its own namespace declarations', () => {
    const MAIN = `xmlns:m="${NS_MAIN}"`;
    const sheet = (root: string, cols: string) =>
      root === 'x'
        ? `<x:worksheet xmlns:x="${NS_MAIN}">${cols}<x:sheetData/></x:worksheet>`
        : `<worksheet xmlns="${NS_MAIN}">${cols}<sheetData/></worksheet>`;
    const width = [{ name: 'width', value: '9' }];
    // The default namespace it rebinds goes, so <col> stays SpreadsheetML.
    const plain = WorksheetPart.parse(
      sheet(
        '',
        `<cols><m:col ${MAIN} xmlns="urn:foreign" min="3" max="3" width="20" customWidth="1"/></cols>`,
      ),
      context(),
    );
    plain.updateColumn(5, () => width);
    const text = plain.serialize(context())!;
    expect(text).toContain(
      `<cols><col min="3" max="3" ${MAIN} width="20" customWidth="1"/><col min="5" max="5" width="9"/></cols>`,
    );
    expect(text).not.toContain('urn:foreign');
    expect(
      getAttribute(
        WorksheetPart.parse(text, context()).columnAttributes(3),
        'width',
      ),
    ).toBe('20');
    // So does a prefix the sheet writes with, when no attribute uses it.
    const prefixed = WorksheetPart.parse(
      sheet(
        'x',
        `<x:cols><m:col ${MAIN} xmlns:x="urn:z" min="3" max="3"/></x:cols>`,
      ),
      context(),
    );
    prefixed.updateColumn(5, () => width);
    expect(prefixed.serialize(context())).toContain(
      `<x:cols><x:col min="3" max="3" ${MAIN}/><x:col min="5" max="5" width="9"/></x:cols>`,
    );
    // Otherwise, or when <cols> itself rebinds it, <cols> is not rewritten.
    for (const refused of [
      sheet(
        'x',
        `<x:cols><m:col ${MAIN} xmlns:x="urn:z" x:k="1" min="3" max="3"/></x:cols>`,
      ),
      sheet(
        '',
        `<cols xmlns="urn:foreign"><m:col ${MAIN} min="3" max="3"/></cols>`,
      ),
    ]) {
      const part = WorksheetPart.parse(refused, context());
      expect(() => part.updateColumn(5, () => width)).toThrow(
        /column definitions \(<cols>\) hold extensions/,
      );
    }
  });

  it('creates an empty sheet', () => {
    const part = WorksheetPart.create();
    expect(part.serialize(context())).toBeUndefined();
    expect(part.usedRange()).toBeUndefined();
    part.markModified();
    expect(part.serialize(context())).toContain(
      '<dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
        '<sheetFormatPr defaultRowHeight="15"/><sheetData/>',
    );
  });

  it('interns date formats for dates in non-date styles', () => {
    const ctx = context();
    const part = WorksheetPart.create();
    part.setCell(1, 1, { kind: 'date', value: date(2024, 1, 2) });
    part.setCell(1, 2, { kind: 'date', value: date(2024, 1, 2, 12) });
    part.setCell(1, 3, { kind: 'date', value: date(2024, 1, 2) }, 1);
    part.setCell(1, 4, { kind: 'date', value: date(2024, 1, 3) });
    expect(sheetData(part.serialize(ctx)!)).toBe(
      '<row r="1"><c r="A1" s="3"><v>45293</v></c><c r="B1" s="4"><v>45293.5</v></c>' +
        '<c r="C1" s="1"><v>45293</v></c><c r="D1" s="3"><v>45294</v></c></row>',
    );
    expect(part.cell(1, 1)!.style).toBe(3);
    expect(part.cell(1, 2)!.style).toBe(4);
    expect(ctx.styles.resolve(3).numberFormat).toBe('mm-dd-yy');
    expect(ctx.styles.resolve(4).numberFormat).toBe('m/d/yy h:mm');

    const p1904 = WorksheetPart.create();
    p1904.setCell(1, 1, { kind: 'date', value: date(2024, 1, 2) }, 1);
    expect(sheetData(p1904.serialize(context({ dateSystem: 1904 }))!)).toBe(
      '<row r="1"><c r="A1" s="1"><v>43831</v></c></row>',
    );
  });

  it('refuses values Excel cannot store', () => {
    const write = (value: CellValue) => {
      const part = WorksheetPart.create();
      part.setCell(1, 1, value);
      return () => part.serialize(context());
    };
    expect(write({ kind: 'number', value: NaN })).toThrow(
      new WriteError('A1: NaN cannot be stored in a cell'),
    );
    expect(write({ kind: 'number', value: -Infinity })).toThrow(WriteError);
    const long = 'x'.repeat(MAX_STRING_LENGTH + 1);
    expect(write({ kind: 'string', value: long })).toThrow(
      `A1: text is ${MAX_STRING_LENGTH + 1} characters; Excel allows ${MAX_STRING_LENGTH}`,
    );
    expect(
      write({
        kind: 'richText',
        runs: [{ text: 'x'.repeat(MAX_STRING_LENGTH) }, { text: 'y' }],
      }),
    ).toThrow(WriteError);
    expect(
      write({ kind: 'string', value: 'x'.repeat(MAX_STRING_LENGTH) }),
    ).not.toThrow();
  });

  it('refuses to write Strict sheets', () => {
    const part = WorksheetPart.parse(
      `<worksheet xmlns="${NS_MAIN_STRICT}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
      context(),
    );
    expect(part.ns.strict).toBe(true);
    expect(part.cell(1, 1)!.value).toEqual({ kind: 'number', value: 1 });
    expect(part.serialize(context())).toBeUndefined();
    part.setCell(1, 1, { kind: 'number', value: 2 });
    expect(() => part.serialize(context())).toThrow(
      'editing Strict OOXML workbooks is not supported',
    );
  });
});

describe('worksheet edits', () => {
  it('checks positions', () => {
    const part = WorksheetPart.create();
    const v: CellValue = { kind: 'number', value: 1 };
    expect(() => part.setCell(0, 1, v)).toThrow(
      `row out of range: 0 (1–${MAX_ROWS})`,
    );
    expect(() => part.setCell(1.5, 1, v)).toThrow(WriteError);
    expect(() => part.setCell(MAX_ROWS + 1, 1, v)).toThrow(WriteError);
    expect(() => part.setCell(1, 0, v)).toThrow(
      `column out of range: 0 (1–${MAX_COLUMNS})`,
    );
    expect(() => part.setCell(1, 2.5, v)).toThrow(WriteError);
    expect(() => part.setCell(1, MAX_COLUMNS + 1, v)).toThrow(WriteError);
    part.setCell(MAX_ROWS, MAX_COLUMNS, v);
    expect(part.usedRange()).toEqual({
      top: MAX_ROWS,
      left: MAX_COLUMNS,
      bottom: MAX_ROWS,
      right: MAX_COLUMNS,
    });
  });

  it('keeps style and extra; keeps attributes only while the value is unchanged', () => {
    const ctx = context();
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1" s="2" vm="1"><v>1</v><extLst/></c><c r="B1" s="2"><v>2</v></c></row>',
      ),
      ctx,
    );
    const a1 = part.cell(1, 1)!;
    // Same value object: only the style changes, attributes stay.
    part.setCell(1, 1, a1.value, 0);
    expect(part.cell(1, 1)).toEqual({
      value: a1.value,
      style: 0,
      attributes: [{ name: 'vm', value: '1' }],
      extra: '<extLst/>',
    });
    // A new value drops the value metadata but keeps style and extra.
    part.setCell(1, 1, { kind: 'number', value: 5 });
    expect(part.cell(1, 1)).toEqual({
      value: { kind: 'number', value: 5 },
      style: 0,
      extra: '<extLst/>',
    });
    const b1 = part.cell(1, 2)!;
    part.setCell(1, 2, b1.value);
    expect(part.cell(1, 2)).toEqual({ value: b1.value, style: 2 });
    expect(sheetData(part.serialize(ctx)!)).toBe(
      '<row r="1"><c r="A1"><v>5</v><extLst/></c><c r="B1" s="2"><v>2</v></c></row>',
    );
  });

  it('deletes cells and rows that become empty', () => {
    const ctx = context();
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>2</v></c></row>' +
          '<row r="2" ht="20"><c r="A2"><v>3</v></c></row>' +
          '<row r="3"><c r="A3"><v>4</v></c><extLst/></row>',
      ),
      ctx,
    );
    part.deleteCell(9, 9);
    part.deleteCell(1, 9);
    expect(part.isModified).toBe(false);
    part.deleteCell(1, 1);
    expect(part.rows.has(1)).toBe(true);
    part.deleteCell(1, 2);
    expect(part.rows.has(1)).toBe(false);
    part.deleteCell(2, 1);
    part.deleteCell(3, 1);
    expect(part.isModified).toBe(true);
    expect(part.usedRange()).toBeUndefined();
    const xml = part.serialize(ctx)!;
    expect(sheetData(xml)).toBe(
      '<row r="2" ht="20"/><row r="3"><extLst/></row>',
    );
    expect(xml).toContain('<dimension ref="A1"/>');
  });

  it('lets rows move past the pictures of a header', () => {
    const blockers = (after: string) =>
      WorksheetPart.parse(
        sheet('<row r="1"/>', undefined, after),
        context(),
      ).structureBlockers();
    // They stand on the page, and not at any cell.
    expect(blockers('<legacyDrawingHF r:id="rId1"/>')).toEqual([]);
    expect(blockers('<customSheetViews/>')).not.toEqual([]);
  });

  it('refuses to overwrite or delete a shared formula anchor', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1</f><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><f t="shared" si="0"/><v>1</v></c></row>',
      ),
      context(),
    );
    const message =
      'A1 is the anchor of a shared formula (A1:A2); overwriting it would break the other cells in the group';
    expect(() => part.setCell(1, 1, { kind: 'number', value: 1 })).toThrow(
      new WriteError(message),
    );
    expect(() => part.deleteCell(1, 1)).toThrow(message);
    // Restyling with the same value is allowed.
    part.setCell(1, 1, part.cell(1, 1)!.value, 2);
    // So is saying what the formula last came to, and no more than that.
    const anchor = part.cell(1, 1)!.value as FormulaValue;
    const result = { kind: 'number', value: 7 } as const;
    part.setCell(1, 1, { ...anchor, result });
    expect(part.cell(1, 1)!.value).toEqual({ ...anchor, result });
    for (const other of [
      { ...anchor, formula: 'C1' },
      { ...anchor, shared: { index: 1, ref: 'A1:A2' } },
      { ...anchor, shared: { index: 0, ref: 'A1:A3' } },
      { kind: 'formula', formula: 'B1' } as const,
    ])
      expect(() => part.setCell(1, 1, other)).toThrow(message);
    // Members can be overwritten.
    part.setCell(2, 1, { kind: 'number', value: 9 });
    expect(part.cell(2, 1)!.value).toEqual({ kind: 'number', value: 9 });
  });

  it('guards array formula ranges and follows a moved anchor', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><v>0</v></c></row>' +
          '<row r="3"><c r="A3"><v>0</v></c></row>',
      ),
      context(),
    );
    expect(() => part.setCell(2, 1, { kind: 'number', value: 5 })).toThrow(
      'A2 is inside the array formula A1:A2; only its anchor cell can be changed',
    );
    expect(() => part.deleteCell(2, 1)).toThrow(WriteError);
    // The same value object is not an edit.
    part.setCell(2, 1, part.cell(2, 1)!.value, 2);

    // Re-anchor the array: it now covers A1:B1.
    part.setCell(1, 1, {
      kind: 'formula',
      formula: 'C1:D1',
      array: { ref: 'A1:B1' },
    });
    part.setCell(2, 1, { kind: 'number', value: 5 });
    expect(() => part.setCell(1, 2, { kind: 'number', value: 5 })).toThrow(
      'B1 is inside the array formula A1:B1',
    );

    // Replacing the anchor with a plain value releases the range.
    part.setCell(1, 1, { kind: 'number', value: 0 });
    part.setCell(1, 2, { kind: 'number', value: 5 });

    // A new array formula on an empty cell guards its range too.
    part.setCell(3, 2, {
      kind: 'formula',
      formula: 'X',
      array: { ref: 'A3:B3' },
    });
    expect(() => part.deleteCell(3, 1)).toThrow(
      'A3 is inside the array formula A3:B3',
    );
    part.deleteCell(3, 2);
    part.deleteCell(3, 1);
    expect(part.rows.has(3)).toBe(false);
  });

  it('guards absent cells inside an array range read from the file', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><f t="array" ref="A1:A3">B1:B3</f><v>1</v></c></row>',
      ),
      context(),
    );
    expect(() => part.setCell(3, 1, { kind: 'number', value: 1 })).toThrow(
      'A3 is inside the array formula A1:A3',
    );
    part.setCell(4, 1, { kind: 'number', value: 1 });
  });

  it('rejects an invalid array formula range', () => {
    const part = WorksheetPart.create();
    expect(() =>
      part.setCell(1, 1, {
        kind: 'formula',
        formula: 'X',
        array: { ref: 'nope' },
      }),
    ).toThrow('invalid array formula range: nope');
  });

  it('does not guard arrays whose ref cannot be parsed on read', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><f t="array" ref="bad">X</f></c><c r="B1"><v>1</v></c></row>',
      ),
      context(),
    );
    part.setCell(1, 2, { kind: 'number', value: 2 });
    expect(part.cell(1, 2)!.value).toEqual({ kind: 'number', value: 2 });
  });

  it('validates a cell on its own for writers that keep no rows', () => {
    expect(checkCell(1, 1, { kind: 'number', value: 1 })).toBeUndefined();
    expect(
      checkCell(2, 3, {
        kind: 'formula',
        formula: 'X',
        array: { ref: 'C2:D3' },
      }),
    ).toEqual({ top: 2, left: 3, bottom: 3, right: 4 });
    expect(() =>
      checkCell(1, 1, { kind: 'formula', formula: 'X', array: { ref: 'bad' } }),
    ).toThrow('invalid array formula range: bad');
    expect(() =>
      checkCell(1, MAX_COLUMNS + 1, { kind: 'number', value: 1 }),
    ).toThrow(/column out of range/);
  });

  it('decodes inline strings as parseStringItem does, in one pass or not', () => {
    const items = [
      '<is><t>plain</t></is>',
      '<is/>',
      '<is><t/></is>',
      '<is><t>a</t><t>b</t></is>',
      '<is><t>_x0041__x</t><t>0042_</t></is>',
      '<is><t xml:space="preserve"> x &amp; &lt;y&gt; </t></is>',
      '<is><t><![CDATA[<raw>]]></t></is>',
      '<is>\n  <t>spaced</t>\n</is>',
      '<is><r><rPr><b/></rPr><t>bold</t></r><r><t>plain</t></r></is>',
      '<is><t>base</t><rPh sb="0" eb="1"><t>ruby</t></rPh></is>',
      '<is><phoneticPr fontId="1"/><t>after</t></is>',
      '<is><t>in<x/>side</t></is>',
    ];
    const cells = items
      .map((xml, i) => `<c r="A${i + 1}" t="inlineStr">${xml}</c>`)
      .map((c, i) => `<row r="${i + 1}">${c}</row>`)
      .join('');
    const part = WorksheetPart.parse(sheet(cells), context());
    items.forEach((xml, i) => {
      const cell = part.cell(i + 1, 1)!;
      expect(cell.value, xml).toEqual(parseStringItem(xml, Spelling.DEFAULT));
      expect(cell.inlineXml).toBe(xml);
    });
  });

  it('can decode without collecting array ranges', () => {
    const rows: number[] = [];
    const decoder = new SheetDecoder(
      context(),
      (index) => rows.push(index),
      false,
    );
    decoder.write(
      sheet('<row r="1"><c r="A1"><f t="array" ref="A1:A2">X</f></c></row>'),
    );
    const decoded = decoder.end();
    expect(rows).toEqual([1]);
    expect(decoded.arrays.size).toBe(0);
  });

  it('keeps a declared row outline level when no rows are kept', () => {
    const part = WorksheetPart.create();
    part.declareRowOutline();
    part.setSheetFormatAttribute('outlineLevelRow', '2');
    part.updateRow(1, () => [{ name: 'outlineLevel', value: '1' }]);
    part.rows.delete(1);
    expect(part.serialize(context())).toContain('outlineLevelRow="2"');
    expect(part.sheetFormatAttribute('outlineLevelRow')).toBe('2');
  });

  it('reads a cell spelled with another prefix for the same namespace', () => {
    // A file may bind SpreadsheetML to more than one prefix. Reading
    // a cell by the prefix the root picked drops the others, and the
    // dropped cell comes back as opaque markup beside the one that
    // replaces it — two cells for one address in the written file.
    const part = WorksheetPart.parse(
      sheet(
        '<row r="2"><x:c r="B2"><x:v>1</x:v></x:c><c r="D2"><v>2</v></c></row>',
      ).replace(open, `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`),
      context(),
    );
    expect(part.cell(2, 2)?.value).toEqual({ kind: 'number', value: 1 });
    expect(part.cell(2, 4)?.value).toEqual({ kind: 'number', value: 2 });
  });

  it('reads a row spelled with another prefix for the same namespace', () => {
    const part = WorksheetPart.parse(
      sheet('<x:row r="3"><x:c r="A3"><x:v>7</x:v></x:c></x:row>').replace(
        open,
        `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`,
      ),
      context(),
    );
    expect(part.rows.size).toBe(1);
    expect(part.cell(3, 1)?.value).toEqual({ kind: 'number', value: 7 });
  });

  it('writes one cell for an address a prefixed cell already held', () => {
    const text = sheet(
      '<row r="2"><x:c r="B2"><x:v>1</x:v></x:c><c r="D2"><v>2</v></c></row>',
    ).replace(open, `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`);
    const part = WorksheetPart.parse(text, context());
    part.setCell(2, 2, { kind: 'number', value: 42 });
    const written = sheetData(wellFormed(part.serialize(context())!));
    expect(written.match(/r="B2"/gu)).toHaveLength(1);
    expect(written).toContain('42');
  });

  it('reads an inline string spelled with another prefix', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><x:c r="A1" t="inlineStr"><x:is><x:t>hi</x:t></x:is></x:c></row>',
      ).replace(open, `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`),
      context(),
    );
    expect(part.cell(1, 1)?.value).toEqual({ kind: 'string', value: 'hi' });
  });

  it('reads a cell whose row declares the prefix it uses', () => {
    // Nothing the root said binds `x`; the row does. A reader that
    // only looked at the root would drop the cell.
    const part = WorksheetPart.parse(
      sheet(
        `<row r="1" xmlns:x="${NS_MAIN}"><x:c r="A1"><x:v>5</x:v></x:c></row>` +
          '<row r="2"><c r="A2"><v>6</v></c></row>',
      ),
      context(),
    );
    expect(part.cell(1, 1)?.value).toEqual({ kind: 'number', value: 5 });
    expect(part.cell(2, 1)?.value).toEqual({ kind: 'number', value: 6 });
  });

  it('leaves a cell alone that rebinds the spelling it would be written with', () => {
    // It is a cell by its prefix, but its own `xmlns` hands the name
    // the writer would use to another namespace. Written back under
    // the sheet's spelling it would stop being a cell, so it is
    // carried through untouched instead.
    const text = sheet(
      '<row r="2"><x:c xmlns="urn:z" r="B2"><x:v>1</x:v></x:c>' +
        '<c r="D2"><v>2</v></c></row>',
    ).replace(open, `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`);
    const part = WorksheetPart.parse(text, context());
    expect(part.cell(2, 2)).toBeUndefined();
    part.setCell(5, 1, { kind: 'number', value: 9 });
    const written = sheetData(wellFormed(part.serialize(context())!));
    expect(written).toContain('<x:c xmlns="urn:z" r="B2"><x:v>1</x:v></x:c>');
    expect(written.match(/r="B2"/gu)).toHaveLength(1);
  });

  it('refuses a row that rebinds the spelling it would be written with', () => {
    expect(() =>
      WorksheetPart.parse(
        sheet('<x:row xmlns="urn:z" r="2"><x:c r="B2"/></x:row>').replace(
          open,
          `<worksheet xmlns="${NS_MAIN}" xmlns:x="${NS_MAIN}">`,
        ),
        context(),
      ),
    ).toThrow('unexpected <x:row> in <sheetData>');
  });

  it('reads an inline string whose row declares the prefix it uses', () => {
    // The markup of an `<is>` is cut out of the part and parsed on its
    // own, so the declarations standing over it have to travel with it.
    const part = WorksheetPart.parse(
      sheet(
        `<row r="1" xmlns:x="${NS_MAIN}"><x:c r="A1" t="inlineStr">` +
          '<x:is><x:r><x:t>hi</x:t></x:r></x:is></x:c></row>',
      ),
      context(),
    );
    expect(part.cell(1, 1)?.value).toEqual({
      kind: 'richText',
      runs: [{ text: 'hi' }],
    });
  });

  it('still refuses an element of another namespace in <sheetData>', () => {
    expect(() =>
      WorksheetPart.parse(
        sheet('<z:row r="1"/>').replace(
          open,
          `<worksheet xmlns="${NS_MAIN}" xmlns:z="urn:z">`,
        ),
        context(),
      ),
    ).toThrow('unexpected <z:row> in <sheetData>');
  });

  it('accepts a decode-only context without styles', () => {
    const ctx: DecodeContext = { sharedStrings: undefined, dateSystem: 1900 };
    const part = WorksheetPart.parse(sheet(''), ctx);
    expect(part.rows.size).toBe(0);
  });
});

/** Re-parses output with the core SAX parser: every edit must leave well-formed XML. */
function wellFormed(xml: string): string {
  return assertNamespacesBound(xml);
}

describe('merged ranges', () => {
  const r = (top: number, left: number, bottom: number, right: number) => ({
    top,
    left,
    bottom,
    right,
  });

  it('reads merges and rewrites only <mergeCells>, keeping its start tag', () => {
    const text = sheet(
      '<row r="1"><c r="A1"><v>1</v></c></row>',
      '<dimension ref="A1"/>',
      '<mergeCells count="1" xmlns:z="urn:z" z:k="v"><mergeCell ref="A1:B2"/></mergeCells><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/>',
    );
    const part = WorksheetPart.parse(text, context());
    expect(part.merges.refs).toEqual(['A1:B2']);
    expect(part.isModified).toBe(false);
    part.merges.add(r(4, 1, 5, 3));
    expect(part.isModified).toBe(true);
    const xml = wellFormed(part.serialize(context())!);
    expect(xml).toContain(
      '<mergeCells count="2" xmlns:z="urn:z" z:k="v"><mergeCell ref="A1:B2"/><mergeCell ref="A4:C5"/></mergeCells><pageMargins',
    );
    expect(sheetData(xml)).toBe('<row r="1"><c r="A1"><v>1</v></c></row>');
  });

  it('rewrites <dataValidations> in place, keeping its start tag and counting rules', () => {
    const rule = {
      type: 'whole' as const,
      operator: 'equal' as const,
      formula1: '1',
      allowBlank: true,
      showDropDown: false,
      showInputMessage: true,
      showErrorMessage: true,
      errorStyle: 'stop' as const,
    };
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<dataValidations count="1" disablePrompts="1"><dataValidation type="any" sqref="A1"/></dataValidations><hyperlinks/>',
      ),
      context(),
    );
    part.validations.add([r(2, 1, 2, 1)], rule);
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<dataValidations count="2" disablePrompts="1"><dataValidation type="any" sqref="A1"/><dataValidation type="whole" operator="equal"',
    );
    part.validations.remove(r(1, 1, 2, 1));
    expect(part.serialize(context())).not.toContain('dataValidation');
    const noop = WorksheetPart.parse(sheet(''), context());
    noop.validations.add([r(1, 1, 1, 1)], rule);
    noop.validations.remove(r(1, 1, 1, 1));
    expect(noop.serialize(context())).not.toContain('dataValidation');
    // A new element goes in schema order, before <hyperlinks>.
    const fresh = WorksheetPart.parse(
      sheet('', '', '<hyperlinks/>'),
      context(),
    );
    fresh.validations.add([r(1, 1, 1, 1)], rule);
    expect(fresh.serialize(context())).toMatch(
      /<dataValidations count="1"><dataValidation .*<\/dataValidations><hyperlinks\/>/,
    );
  });

  it('reads only <mergeCell ref> children and adds nothing for a net no-op', () => {
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<mergeCells count="3"><mergeCell/><mergeCell ref="A1:A2"/><extLst><mergeCell ref="Z1:Z2"/></extLst></mergeCells>',
      ),
      context(),
    );
    expect(part.merges.refs).toEqual(['A1:A2']);
    const plain = WorksheetPart.parse(sheet(''), context());
    plain.merges.add(r(1, 1, 2, 2));
    plain.merges.remove(r(1, 1, 2, 2));
    expect(plain.serialize(context())).not.toContain('mergeCells');
  });

  it('keeps unmodelled attributes and children of existing merges', () => {
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<mergeCells count="2" xmlns:z="urn:z"><mergeCell ref="A1:B2" z:k="v"><z:x/></mergeCell><mergeCell/></mergeCells>',
      ),
      context(),
    );
    part.merges.add(r(4, 1, 4, 2));
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<mergeCells count="3" xmlns:z="urn:z"><mergeCell ref="A1:B2" z:k="v"><z:x/></mergeCell><mergeCell/><mergeCell ref="A4:B4"/></mergeCells>',
    );
  });

  it('keeps a comment standing among the merges', () => {
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<mergeCells count="2"><!-- why --><mergeCell ref="A1:B2"/><mergeCell ref="E1:F1"><!-- inside --></mergeCell></mergeCells>',
      ),
      context(),
    );
    // The element is written afresh once a merge changes, so a comment
    // among the merges is kept with them; one inside a <mergeCell> is
    // already part of that element's markup.
    part.merges.resize(r(1, 1, 2, 2), r(1, 1, 2, 3));
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<mergeCells count="2"><!-- why --><mergeCell ref="A1:C2"/><mergeCell ref="E1:F1"><!-- inside --></mergeCell></mergeCells>',
    );
    // Any change at all rewrites the element, so adding a merge has to
    // carry the comment too.
    part.merges.add(r(4, 1, 4, 2));
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<mergeCells count="3"><!-- why --><mergeCell ref="A1:C2"/><mergeCell ref="E1:F1"><!-- inside --></mergeCell><mergeCell ref="A4:B4"/></mergeCells>',
    );
  });

  it('lets a comment go with the <mergeCells> it stood in', () => {
    const made = (): WorksheetPart =>
      WorksheetPart.parse(
        sheet(
          '',
          '',
          '<mergeCells count="1"><!-- why --><mergeCell ref="A1:B2"/></mergeCells>',
        ),
        context(),
      );
    // <mergeCells> needs at least one merge, so the comment cannot be
    // kept once the last one goes. Markup xcelljs does not model holds
    // the container open instead (the test above); a comment does not,
    // or a file carrying one could not have its merges taken apart.
    const part = made();
    expect(part.merges.remove(r(1, 1, 2, 2))).toBe(true);
    expect(part.serialize(context())).not.toContain('mergeCells');
    // The same where deleting rows takes the merge away: an unmodelled
    // element would stop the delete, a comment does not.
    const shifted = made();
    expect(
      shifted.merges.checkShift({ axis: 'row', at: 1, count: -2 }),
    ).toBeUndefined();
    shifted.merges.shift({ axis: 'row', at: 1, count: -2 });
    expect(shifted.serialize(context())).not.toContain('mergeCells');
  });

  it('removes <mergeCells> when no merge is left', () => {
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells>',
      ),
      context(),
    );
    part.merges.remove(r(1, 1, 2, 2));
    expect(wellFormed(part.serialize(context())!)).not.toContain('mergeCells');
  });

  it('inserts <mergeCells> in schema order, with the part prefix', () => {
    const text =
      `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData/>` +
      '<x:conditionalFormatting sqref="A1"/><x:pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></x:worksheet>';
    const part = WorksheetPart.parse(text, context());
    part.merges.add(r(1, 1, 1, 2));
    const xml = wellFormed(part.serialize(context())!);
    expect(xml).toContain(
      '<x:sheetData/><x:mergeCells count="1"><x:mergeCell ref="A1:B1"/></x:mergeCells><x:conditionalFormatting',
    );
    // A self-closing original element gains content.
    const empty = WorksheetPart.parse(
      sheet('', '', '<mergeCells count="0"/>'),
      context(),
    );
    empty.merges.add(r(1, 1, 2, 1));
    expect(wellFormed(empty.serialize(context())!)).toContain(
      '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells></worksheet>',
    );
  });
});

describe('top-level elements and hyperlinks', () => {
  it('replaces, removes and inserts elements; the layout ones only while open', () => {
    const part = WorksheetPart.parse(
      sheet(
        '',
        '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
        '<autoFilter ref="A1:B2"/>',
      ),
      context(),
    );
    expect(part.section('autoFilter')).toBe('<autoFilter ref="A1:B2"/>');
    expect(part.section('sheetPr')).toBeUndefined();
    part.replaceSection('autoFilter', '');
    part.replaceSection('printOptions', ''); // absent and removed: nothing to do
    part.replaceSection('sheetPr', '<sheetPr codeName="S"/>');
    expect(part.section('autoFilter')).toBeUndefined();
    const xml = wellFormed(part.serialize(context())!);
    expect(xml).toMatch(
      /^<worksheet[^>]*><sheetPr codeName="S"\/><sheetViews>/,
    );
    expect(xml).not.toContain('autoFilter');
    part.freezeLayout('layout is fixed');
    expect(() => part.replaceSection('sheetViews', '')).toThrow(
      'layout is fixed',
    );
    part.replaceSection('hyperlinks', ''); // after <sheetData>: still allowed
  });

  it('inserts elements at the same place in schema order', () => {
    const part = WorksheetPart.create();
    part.hyperlinks.set(1, 1, { location: 'A2' });
    part.merges.add({ top: 1, left: 2, bottom: 1, right: 3 });
    part.replaceSection('autoFilter', '<autoFilter ref="A1:C1"/>');
    const xml = wellFormed(part.serialize(context())!);
    expect(xml.indexOf('<autoFilter')).toBeLessThan(xml.indexOf('<mergeCells'));
    expect(xml.indexOf('<mergeCells')).toBeLessThan(xml.indexOf('<hyperlinks'));
    expect(xml.indexOf('<hyperlinks')).toBeLessThan(
      xml.indexOf('<pageMargins'),
    );
    // Before <sheetData>: views, then sheet defaults, then columns.
    const bare = WorksheetPart.parse(sheet('', ''), context());
    bare.updateColumn(2, () => [{ name: 'width', value: '5' }]);
    bare.setSheetFormatAttribute('defaultRowHeight', '20');
    bare.replaceSection(
      'sheetViews',
      '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
    );
    expect(wellFormed(bare.serialize(context())!)).toMatch(
      /<sheetViews>.*<\/sheetViews><sheetFormatPr [^>]*\/><cols>.*<\/cols><sheetData>/,
    );
  });

  it('writes hyperlinks and reports relationship changes', () => {
    const rels = [
      {
        id: 'rId1',
        type: HYPERLINK_RELATIONSHIP,
        target: 'https://a/',
        targetMode: 'External',
      },
    ];
    const part = WorksheetPart.parse(
      sheet(
        '',
        '',
        '<hyperlinks xmlns:z="urn:z"><hyperlink ref="A1" r:id="rId1"/></hyperlinks>',
      ).replace('<worksheet ', `<worksheet xmlns:r="${NS_RELATIONSHIPS}" `),
      context(),
      rels,
    );
    expect(part.relationshipChanges()).toBeUndefined();
    part.hyperlinks.set(2, 1, { location: 'A1' }); // no relationship needed
    expect(part.relationshipChanges()).toBeUndefined();
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<hyperlinks xmlns:z="urn:z"><hyperlink ref="A1" r:id="rId1"/><hyperlink ref="A2" location="A1"/></hyperlinks>',
    );
    part.hyperlinks.set(1, 1, undefined);
    part.hyperlinks.set(2, 1, undefined);
    expect(part.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId1']),
    });
    expect(wellFormed(part.serialize(context())!)).not.toContain('hyperlink');
    // A new <hyperlinks> goes after <mergeCells>, before <pageMargins>.
    const fresh = WorksheetPart.create();
    fresh.hyperlinks.set(1, 1, { url: 'https://b/' });
    expect(fresh.serialize(context())).toMatch(
      /<sheetData\/><hyperlinks><hyperlink ref="A1" r:id="rId1"\/><\/hyperlinks><pageMargins/,
    );
    // Added and removed again on a sheet without links: no element at all.
    const none = WorksheetPart.create();
    none.hyperlinks.set(1, 1, { location: 'A2' });
    none.hyperlinks.set(1, 1, undefined);
    expect(none.serialize(context())).not.toContain('hyperlinks');
  });
});

describe('edits preserve what they did not change', () => {
  it('keeps namespace declarations and other attributes on a cell whose value changes', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1" xmlns:z="urn:z" ph="1" cm="1" vm="2"><v>1</v><z:payload/></c></row>',
      ),
      context(),
    );
    part.setCell(1, 1, { kind: 'number', value: 2 });
    const xml = wellFormed(part.serialize(context())!);
    // cm/vm point at metadata of the old value and go; everything else stays.
    expect(sheetData(xml)).toBe(
      '<row r="1"><c r="A1" xmlns:z="urn:z" ph="1"><v>2</v><z:payload/></c></row>',
    );
  });

  it('drops the old formula’s attributes but keeps the cell’s own', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1" ph="1"><f ca="1">NOW()</f><v>1</v></c></row>',
      ),
      context(),
    );
    part.setCell(1, 1, { kind: 'formula', formula: 'TODAY()' });
    expect(sheetData(part.serialize(context())!)).toBe(
      '<row r="1"><c r="A1" ph="1"><f>TODAY()</f></c></row>',
    );
  });

  it('keeps an unchanged inline string verbatim, phonetic runs included', () => {
    const inline =
      '<is><t>漢字</t><rPh sb="0" eb="2"><t>かんじ</t></rPh><phoneticPr fontId="0" type="noConversion"/></is>';
    const part = WorksheetPart.parse(
      sheet(
        `<row r="1"><c r="A1" t="inlineStr">${inline}</c><c r="B1"><v>1</v></c></row>`,
      ),
      context(),
    );
    part.setCell(1, 2, { kind: 'number', value: 2 });
    // Restyling keeps it too; only a new value replaces the markup.
    part.setCell(1, 1, part.cell(1, 1)!.value, 2);
    const xml = wellFormed(part.serialize(context())!);
    expect(sheetData(xml)).toBe(
      `<row r="1"><c r="A1" s="2" t="inlineStr">${inline}</c><c r="B1"><v>2</v></c></row>`,
    );
    part.setCell(1, 1, { kind: 'string', value: '新' });
    expect(
      sheetData(part.serialize(context({ sharedStrings: undefined }))!),
    ).toContain('<c r="A1" s="2" t="inlineStr"><is><t>新</t></is></c>');
  });

  it('keeps each shared-string reference on its own entry when texts are equal', () => {
    const sst = SharedStringsPart.parse(
      `<sst xmlns="${NS_MAIN}" count="2" uniqueCount="2">` +
        '<si><t>東</t><rPh sb="0" eb="1"><t>ひがし</t></rPh></si>' +
        '<si><t>東</t><rPh sb="0" eb="1"><t>あずま</t></rPh></si></sst>',
    );
    const ctx = context({ sharedStrings: sst });
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1"><v>1</v></c></row>',
      ),
      ctx,
    );
    part.setCell(1, 3, { kind: 'number', value: 2 });
    expect(sheetData(part.serialize(ctx)!)).toBe(
      '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1"><v>2</v></c></row>',
    );
    // New text still reuses the first entry with that text.
    expect(sst.indexOf({ kind: 'string', value: '東' })).toBe(0);
  });

  it('leaves the array formula guards intact when an array edit is rejected', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>1</v></c></row>' +
          '<row r="2"><c r="A2"><v>2</v></c></row>',
      ),
      context(),
    );
    expect(() =>
      part.setCell(1, 1, {
        kind: 'formula',
        formula: 'X',
        array: { ref: 'not a range' },
      }),
    ).toThrow(/invalid array formula range/);
    expect(part.cell(1, 1)!.value).toMatchObject({ array: { ref: 'A1:A2' } });
    expect(() => part.setCell(2, 1, { kind: 'number', value: 9 })).toThrow(
      /inside the array formula A1:A2/,
    );
  });
});

describe('real attributes in an f: namespace are not formula attributes', () => {
  it('keeps formula attributes when only the style changes', () => {
    const part = WorksheetPart.parse(
      sheet('<row r="1"><c r="A1"><f ca="1">NOW()</f><v>1</v></c></row>'),
      context(),
    );
    part.setCell(1, 1, part.cell(1, 1)!.value, 2);
    expect(sheetData(part.serialize(context())!)).toBe(
      '<row r="1"><c r="A1" s="2"><f ca="1">NOW()</f><v>1</v></c></row>',
    );
  });

  it('keeps f:-prefixed cell attributes on untouched and edited cells', () => {
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1"><c r="A1" xmlns:f="urn:custom" f:keep="yes"><v>1</v></c>' +
          '<c r="B1" xmlns:f="urn:custom" f:keep="too"><f ca="1">A1</f><v>1</v></c></row>',
      ),
      context(),
    );
    part.setCell(1, 2, { kind: 'number', value: 5 });
    const xml = wellFormed(part.serialize(context())!);
    expect(sheetData(xml)).toBe(
      '<row r="1"><c r="A1" xmlns:f="urn:custom" f:keep="yes"><v>1</v></c>' +
        '<c r="B1" xmlns:f="urn:custom" f:keep="too"><v>5</v></c></row>',
    );
  });
});

describe('rows, columns and sheet defaults', () => {
  const withCols = (
    cols: string,
    format = '<sheetFormatPr defaultRowHeight="15"/>',
  ) =>
    `${open}<dimension ref="A1"/>${format}${cols}<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/></worksheet>`;
  const set =
    (name: string, value: string | undefined) =>
    (a: readonly { name: string; value: string }[]) =>
      withAttribute(a, name, value);

  it('reads columns and sheet defaults, keeping unknown attributes', () => {
    const part = WorksheetPart.parse(
      withCols(
        '<cols><col min="1" max="3" width="12" customWidth="1" bestFit="1"/><col min="5" max="5" style="1"/></cols>',
        '<sheetFormatPr baseColWidth="10" defaultRowHeight="16" x14ac:dyDescent="0.2"/>',
      ),
      context(),
    );
    expect(part.columnAttributes(2)).toEqual([
      { name: 'width', value: '12' },
      { name: 'customWidth', value: '1' },
      { name: 'bestFit', value: '1' },
    ]);
    expect(part.columnAttributes(4)).toEqual([]);
    expect(part.sheetFormatAttribute('defaultRowHeight')).toBe('16');
    expect(part.isModified).toBe(false);
  });

  it('rejects an invalid <col>', () => {
    expect(() =>
      WorksheetPart.parse(
        withCols('<cols><col min="0" max="2"/></cols>'),
        context(),
      ),
    ).toThrow('invalid <col min="0" max="2">');
    expect(() =>
      WorksheetPart.parse(
        withCols('<cols><col min="3" max="2"/></cols>'),
        context(),
      ),
    ).toThrow(SpreadsheetError);
    expect(() =>
      WorksheetPart.parse(withCols('<cols><col max="2"/></cols>'), context()),
    ).toThrow(SpreadsheetError);
  });

  it('rewrites only <cols> when a column changes, splitting its range', () => {
    const original = withCols(
      '<cols><col min="1" max="3" width="12" customWidth="1"/></cols>',
    );
    const part = WorksheetPart.parse(original, context());
    part.updateColumn(2, set('hidden', '1'));
    const xml = wellFormed(part.serialize(context())!);
    expect(xml).toContain(
      '<cols><col min="1" max="1" width="12" customWidth="1"/><col min="2" max="2" width="12" customWidth="1" hidden="1"/><col min="3" max="3" width="12" customWidth="1"/></cols>',
    );
    expect(xml.slice(xml.indexOf('</sheetData>'))).toBe(
      original.slice(original.indexOf('</sheetData>')),
    );
  });

  it('inserts <cols> before <sheetData> and removes it when it empties', () => {
    const part = WorksheetPart.parse(withCols(''), context());
    part.updateColumn(4, set('width', '30'));
    expect(part.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15"/><cols><col min="4" max="4" width="30"/></cols><sheetData>',
    );
    const cleared = WorksheetPart.parse(
      withCols('<cols><col min="4" max="4" width="30"/></cols>'),
      context(),
    );
    cleared.updateColumn(4, () => []);
    expect(cleared.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15"/><sheetData>',
    );
  });

  it('edits <sheetFormatPr> in place, or inserts it in schema order with defaultRowHeight', () => {
    const part = WorksheetPart.parse(
      withCols('', '<sheetFormatPr baseColWidth="10"></sheetFormatPr>'),
      context(),
    );
    part.setSheetFormatAttribute('defaultColWidth', '20');
    expect(part.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15" baseColWidth="10" defaultColWidth="20"></sheetFormatPr>',
    );
    const missing = WorksheetPart.parse(
      withCols('<cols><col min="1" max="1" width="5"/></cols>', ''),
      context(),
    );
    missing.setSheetFormatAttribute('defaultColWidth', '9');
    expect(missing.serialize(context())).toContain(
      '<dimension ref="A1"/><sheetFormatPr defaultRowHeight="15" defaultColWidth="9"/><cols>',
    );
    const noCols = WorksheetPart.parse(withCols('', ''), context());
    noCols.setSheetFormatAttribute('defaultRowHeight', '20');
    noCols.updateColumn(1, set('width', '8'));
    expect(noCols.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="20"/><cols><col min="1" max="1" width="8"/></cols><sheetData>',
    );
  });

  it('keeps outline levels in <sheetFormatPr> at the highest level in use', () => {
    const part = WorksheetPart.parse(withCols(''), context());
    part.updateRow(3, set('outlineLevel', '2'));
    part.updateColumn(2, (a) =>
      withAttribute(withAttribute(a, 'width', '9'), 'outlineLevel', '1'),
    );
    expect(part.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="2" outlineLevelCol="1"/>',
    );
    part.updateRow(3, set('outlineLevel', undefined));
    part.updateColumn(2, set('outlineLevel', undefined));
    expect(part.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15"/>',
    );
    // Changes that leave the level alone do not touch <sheetFormatPr>.
    const untouched = WorksheetPart.parse(
      withCols(
        '',
        '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="0"/>',
      ),
      context(),
    );
    untouched.updateRow(1, set('ht', '20'));
    expect(untouched.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="0"/>',
    );
  });

  it('adds and removes row attributes, dropping a row left empty', () => {
    const part = WorksheetPart.parse(withCols(''), context());
    part.updateRow(5, set('hidden', '1'));
    expect(part.rowAttributes(5)).toEqual([{ name: 'hidden', value: '1' }]);
    expect(sheetData(part.serialize(context())!)).toContain(
      '<row r="5" hidden="1"/>',
    );
    part.updateRow(5, set('hidden', undefined));
    expect(part.rows.has(5)).toBe(false);
    part.updateRow(1, set('ht', '30'));
    expect(sheetData(part.serialize(context())!)).toContain(
      '<row r="1" ht="30"><c r="A1"><v>1</v></c></row>',
    );
    expect(() => part.updateRow(0, set('ht', '1'))).toThrow(/row out of range/);
    expect(() => part.updateColumn(16_385, set('width', '1'))).toThrow(
      /column out of range/,
    );
  });

  it('resolves the style an empty cell shows: row (customFormat), then column, then 0', () => {
    const part = WorksheetPart.parse(
      withCols('<cols><col min="2" max="2" width="9" style="1"/></cols>'),
      context(),
    );
    expect(part.inheritedStyle(1, 1)).toBe(0);
    expect(part.inheritedStyle(1, 2)).toBe(1);
    part.updateRow(1, (a) =>
      withAttribute(withAttribute(a, 's', '2'), 'customFormat', '1'),
    );
    expect(part.inheritedStyle(1, 2)).toBe(2);
    part.updateRow(1, set('customFormat', undefined));
    expect(part.inheritedStyle(1, 2)).toBe(1);
  });
});

describe('rows, columns and sheet defaults: edge cases', () => {
  const doc = (format: string, cols = '') =>
    `${open}${format}${cols}<sheetData/></worksheet>`;

  it('sets only the outline level that is in use', () => {
    const part = WorksheetPart.parse(
      doc('<sheetFormatPr defaultRowHeight="15"/>'),
      context(),
    );
    part.updateRow(2, (a) => withAttribute(a, 'outlineLevel', '1'));
    expect(part.serialize(context())).toContain(
      '<sheetFormatPr defaultRowHeight="15" outlineLevelRow="1"/>',
    );
  });

  it('ignores anything but <col> inside <cols>', () => {
    const part = WorksheetPart.parse(
      doc(
        '',
        '<cols><col min="1" max="1" width="5"/><foreign xmlns="urn:x"/></cols>',
      ),
      context(),
    );
    expect(part.columns.ranges).toHaveLength(1);
  });
});

describe('review fa8d2c2: what column and style edits must not break', () => {
  it('keeps the <cols> start tag and its namespace declarations', () => {
    const part = WorksheetPart.parse(
      `${open}<cols xmlns:z="urn:z"><col min="1" max="3" width="9" z:keep="yes"/></cols><sheetData/></worksheet>`,
      context(),
    );
    part.updateColumn(2, (a) => withAttribute(a, 'hidden', '1'));
    const xml = wellFormed(part.serialize(context())!);
    expect(xml).toContain(
      '<cols xmlns:z="urn:z"><col min="1" max="1" width="9" z:keep="yes"/><col min="2" max="2" width="9" z:keep="yes" hidden="1"/><col min="3" max="3" width="9" z:keep="yes"/></cols>',
    );
  });

  it('expands an empty <cols/> keeping its start tag', () => {
    const part = WorksheetPart.parse(
      `${open}<cols xmlns:z="urn:z"/><sheetData/></worksheet>`,
      context(),
    );
    part.updateColumn(1, () => [{ name: 'width', value: '5' }]);
    expect(wellFormed(part.serialize(context())!)).toContain(
      '<cols xmlns:z="urn:z"><col min="1" max="1" width="5"/></cols>',
    );
  });

  it('does not count styling an empty cell as a value change', () => {
    const part = WorksheetPart.parse(
      sheet('<row r="1"><c r="A1"><f>1+1</f><v>2</v></c></row>'),
      context(),
    );
    part.setCell(1, 2, { kind: 'empty' }, 2);
    expect(part.hasValueChanges).toBe(false);
    part.deleteCell(1, 2);
    expect(part.hasValueChanges).toBe(false);
    part.setCell(1, 2, { kind: 'number', value: 1 });
    expect(part.hasValueChanges).toBe(true);
  });
});

describe('worksheet notes', () => {
  it('needs a note context to add notes', () => {
    const part = WorksheetPart.create();
    expect(() =>
      part.setNote(1, 1, { text: { kind: 'string', value: 'a' } }),
    ).toThrow(/notes cannot be added/);
  });

  it('needs a note context to be asked about a note', () => {
    const part = WorksheetPart.create();
    expect(() => part.checkNote(1, 1, {})).toThrow(/notes cannot be added/);
    expect(() => part.checkNote(0, 1, {})).toThrow();
  });

  it('needs a note context to copy notes', () => {
    const scope = { sheet: 'Data', own: true, order: ['Data'] };
    const part = WorksheetPart.parse(
      sheet('', '<dimension ref="A1"/>', '<legacyDrawing r:id="rId2"/>'),
      context(),
      [],
      [],
      {
        comments: {
          relationshipId: 'rId1',
          partName: '/xl/comments1.xml',
          text: `<comments xmlns="${NS_MAIN}"><authors><author/></authors><commentList><comment ref="A1" authorId="0"/></commentList></comments>`,
        },
        drawings: [
          {
            relationshipId: 'rId2',
            partName: '/xl/drawings/vmlDrawing1.vml',
            text: '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 3, 15, 3, 16</x:Anchor><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
          },
        ],
        threaded: false,
      },
    );
    expect(part.checkCopy('row', 1, 1, 3, scope)).toBe(
      'notes cannot be added to this sheet',
    );
    expect(part.checkCopy('row', 2, 2, 3, scope)).toBeUndefined();
  });

  it('needs a note context to copy form controls', () => {
    const scope = { sheet: 'Data', own: true, order: ['Data'] };
    const XDR =
      'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const REL =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const corner = (col: number, row: number, side: string) =>
      `<${side}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff>` +
      `<xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></${side}>`;
    const part = WorksheetPart.parse(
      sheet(
        '',
        '<dimension ref="A1"/>',
        '<legacyDrawing r:id="rId2"/>' +
          `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">` +
          '<control shapeId="1025" r:id="rId3" name="Check Box 1">' +
          '<controlPr defaultSize="0"><anchor moveWithCells="1">' +
          `${corner(0, 0, 'from')}${corner(1, 1, 'to')}` +
          '</anchor></controlPr></control></controls>',
      ),
      context(),
      [],
      [],
      {
        drawings: [
          {
            relationshipId: 'rId2',
            partName: '/xl/drawings/vmlDrawing1.vml',
            text:
              '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
              '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">' +
              '<x:Anchor>0, 0, 0, 0, 1, 0, 1, 0</x:Anchor>' +
              '</x:ClientData></v:shape></xml>',
          },
        ],
        threaded: false,
      },
    );
    expect(part.checkCopy('row', 1, 1, 4, scope)).toBe(
      'form controls cannot be copied on this sheet',
    );
  });
});

describe('review 070e259: conditional formatting in a Strict file', () => {
  const STRICT = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
  const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
  const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
  const strictSheet = () =>
    WorksheetPart.parse(
      `<worksheet xmlns="${STRICT}"><dimension ref="A1"/><sheetData/>` +
        '<conditionalFormatting sqref="A1:A3">' +
        '<cfRule type="expression" priority="1"><formula>A1&gt;1</formula></cfRule>' +
        '</conditionalFormatting>' +
        `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
        '<x14:conditionalFormattings>' +
        `<x14:conditionalFormatting xmlns:xm="${XM}">` +
        '<x14:cfRule type="iconSet" priority="2" id="{1}"/>' +
        '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>' +
        '</x14:conditionalFormattings></ext></extLst></worksheet>',
      context(),
    );

  it('refuses to remove by element before anything changes', () => {
    const part = strictSheet();
    expect(() => part.removeConditionalFormatElements([0])).toThrow(
      /editing Strict OOXML workbooks is not supported/u,
    );
    // The sheet is as it was: the save would have failed anyway, and
    // leaving it edited in memory made a success that could not be kept.
    expect(part.conditionalFormats.list()).toHaveLength(1);
  });

  it('refuses to remove an Excel 2010 format of its own', () => {
    const part = strictSheet();
    expect(() => part.removeConditionalFormatElements([], [0])).toThrow(
      /Strict OOXML/u,
    );
    expect(part.conditionalFormats.extendedList()).toHaveLength(1);
  });

  it('refuses to cut one rule out of an Excel 2010 element', () => {
    const part = strictSheet();
    expect(() =>
      part.removeConditionalFormatElements([], [], [{ format: 0, rule: 0 }]),
    ).toThrow(/Strict OOXML/u);
  });

  it('refuses to add one, so nothing is half-written', () => {
    const part = strictSheet();
    expect(() => part.checkConditionalFormatEdit()).toThrow(/Strict OOXML/u);
  });

  it('refuses to remove by range, which is how a sheet is cleared', () => {
    const part = strictSheet();
    expect(() =>
      part.removeConditionalFormat({
        top: 0,
        left: 0,
        bottom: 1_048_575,
        right: 16_383,
      }),
    ).toThrow(/Strict OOXML/u);
    expect(part.conditionalFormats.list()).toHaveLength(1);
  });
});

describe('a row written twice', () => {
  it('goes on with it, as Excel reads one', () => {
    const counted: number[] = [];
    const part = WorksheetPart.parse(
      sheet(
        '<row r="1" ht="40"><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c><extLst/></row>' +
          '<row r="1" hidden="1"><c r="A1"><v>3</v></c><c r="B1"><v>4</v></c><extLst a="2"/></row>' +
          '<row r="2" ht="40"/><row r="2"/><row r="2"><c r="A2"><v>5</v></c><extLst/></row>',
      ),
      { ...context(), keeping: (more) => counted.push(more) },
    );
    const read = (row: number) => [
      ...[...part.rows.get(row)!.cells].map(([col, { value }]) => [
        col,
        value.kind === 'number' && value.value,
      ]),
    ];
    expect(read(1).sort()).toEqual([
      [1, 3],
      [2, 4],
      [3, 2],
    ]);
    expect(part.rows.get(1)!.attributes).toEqual([
      { name: 'hidden', value: '1' },
    ]);
    expect(part.rows.get(1)!.extra).toBe('<extLst/><extLst a="2"/>');
    expect(read(2)).toEqual([[1, 5]]);
    expect(part.rows.get(2)!.attributes).toEqual([]);
    expect(part.rows.get(2)!.extra).toBe('<extLst/>');
    // An empty row counts as a cell, and as none once it has one.
    expect(counted).toEqual([2, 1, 1, 0, 0]);
  });

  it('is not one cell written twice, where the first is read', () => {
    const part = WorksheetPart.parse(
      sheet('<row r="1"><c r="A1"><v>1</v></c><c r="A1"><v>2</v></c></row>'),
      context(),
    );
    expect(part.cell(1, 1)!.value).toEqual({ kind: 'number', value: 1 });
  });
});

describe('the namespaces of a row written twice', () => {
  const two = (first: string, second: string, root = '') =>
    WorksheetPart.parse(
      `<worksheet xmlns="${NS_MAIN}"${root}><sheetData>` +
        `<row r="1"${first}><c r="A1" v:mark="1"><v>1</v></c></row>` +
        `<row r="1"${second}><c r="B1"><v>2</v></c></row></sheetData></worksheet>`,
      context(),
    );

  it('stay with the cells that are written with them', () => {
    const part = two(' xmlns:v="urn:v" ht="9"', ' xmlns:w="urn:w" w:a="1"');
    part.setCell(1, 3, { kind: 'number', value: 3 }, 0);
    const text = part.serialize(context())!;
    assertNamespacesBound(text);
    expect(text).toContain(
      '<row r="1" xmlns:w="urn:w" w:a="1" xmlns:v="urn:v"><c r="A1" v:mark="1">',
    );
  });

  it('are said once where both rows or the sheet say them', () => {
    const names = (part: WorksheetPart) =>
      part.rows.get(1)!.attributes.map((a) => a.name);
    const v = ' xmlns:v="urn:v"';
    expect(names(two(v, v))).toEqual(['xmlns:v']);
    expect(names(two(v, '', v))).toEqual([]);
    expect(names(two('', v, v))).toEqual(['xmlns:v']);
    const main = ` xmlns="${NS_MAIN}"`;
    expect(names(two(v + main, main))).toEqual(['xmlns', 'xmlns:v']);
  });

  it.each([
    [' xmlns:v="urn:v"', ' xmlns:v="urn:w"', ''],
    [' xmlns:v="urn:w"', '', ' xmlns:v="urn:v"'],
    ['', ' xmlns:v="urn:w"', ' xmlns:v="urn:v"'],
  ])('cannot be two for one prefix: %s, %s, %s', (first, second, root) => {
    expect(() => two(first, second, root)).toThrow(
      'row 1 is written twice, with xmlns:v for two namespaces',
    );
  });

  it('are no more than a file may have', () => {
    const many = (prefix: string, n: number) =>
      Array.from({ length: n }, (_, i) => ` xmlns:${prefix}${i}="u"`).join('');
    // The sheet has one of its own.
    const v = ' xmlns:v="urn:v"';
    expect(() => two(v + many('a', 127), many('b', 127))).not.toThrow();
    expect(() => two(v + many('a', 127), many('b', 128))).toThrow(
      'row 1 is written twice, with more than 256 namespaces',
    );
  });
});
