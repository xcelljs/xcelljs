import { describe, expect, it } from 'vitest';

import { CellEncoder, MAX_STRING_LENGTH, formatAttributes } from './cells';
import { Spelling } from './namespace';
import { SharedStringsPart } from './shared-strings';
import { StylesPart } from './styles';

const context = (sharedStrings = false) => ({
  sharedStrings: sharedStrings ? SharedStringsPart.create() : undefined,
  styles: StylesPart.create(),
  dateSystem: 1900 as const,
});

describe('CellEncoder', () => {
  it('encodes rows: empty, attributes only, cells in column order', () => {
    const encoder = new CellEncoder(Spelling.DEFAULT, context());
    expect(encoder.row(1, { attributes: [], cells: new Map() })).toBe('');
    expect(
      encoder.row(2, {
        attributes: [{ name: 'ht', value: '20' }],
        cells: new Map(),
      }),
    ).toBe('<row r="2" ht="20"/>');
    const cells = new Map([
      [3, { value: { kind: 'number' as const, value: 3 }, style: 0 }],
      [1, { value: { kind: 'boolean' as const, value: true }, style: 0 }],
    ]);
    expect(encoder.row(4, { attributes: [], cells, extra: '<x/>' })).toBe(
      '<row r="4"><c r="A4" t="b"><v>1</v></c><c r="C4"><v>3</v></c><x/></row>',
    );
  });

  it('writes dynamic array formulas with their cell metadata', () => {
    let asked = 0;
    const encoder = new CellEncoder(Spelling.DEFAULT, {
      ...context(),
      dynamicArray: () => ++asked + 4,
    });
    const value = {
      kind: 'formula' as const,
      formula: '_xlfn._xlws.SORT(B1:B3)',
      dynamic: true,
    };
    expect(encoder.cell(1, 1, { value, style: 0 })).toBe(
      '<c r="A1" cm="5"><f t="array" ref="A1">_xlfn._xlws.SORT(B1:B3)</f></c>',
    );
    // Asked once; a cell read with its cm keeps it.
    expect(
      encoder.cell(2, 1, {
        value: { ...value, array: { ref: 'A2:A4' } },
        style: 0,
        attributes: [{ name: 'cm', value: '2' }],
      }),
    ).toBe(
      '<c r="A2" cm="2"><f t="array" ref="A2:A4">_xlfn._xlws.SORT(B1:B3)</f></c>',
    );
    expect(asked).toBe(1);
    // Without a metadata part to point at, it cannot be written.
    expect(() =>
      new CellEncoder(Spelling.DEFAULT, context()).cell(1, 1, {
        value,
        style: 0,
      }),
    ).toThrow(/cannot take dynamic array formulas/);
  });

  it('uses the part’s namespace prefix', () => {
    const encoder = new CellEncoder(new Spelling('x', false, 'r'), context());
    expect(
      encoder.cell(1, 1, { value: { kind: 'string', value: 'a' }, style: 0 }),
    ).toBe('<x:c r="A1" t="inlineStr"><x:is><x:t>a</x:t></x:is></x:c>');
  });

  it('writes strings to the shared table when there is one', () => {
    const ctx = context(true);
    const encoder = new CellEncoder(Spelling.DEFAULT, ctx);
    expect(
      encoder.cell(1, 1, { value: { kind: 'string', value: 'a' }, style: 0 }),
    ).toBe('<c r="A1" t="s"><v>0</v></c>');
    expect(() =>
      encoder.cell(1, 2, {
        value: { kind: 'string', value: 'x'.repeat(MAX_STRING_LENGTH + 1) },
        style: 0,
      }),
    ).toThrow(/Excel allows/);
  });

  it('gives a date in an unformatted cell a date format and updates the record', () => {
    const encoder = new CellEncoder(Spelling.DEFAULT, context());
    const record = {
      value: {
        kind: 'date' as const,
        value: {
          year: 2026,
          month: 1,
          day: 1,
          hour: 0,
          minute: 0,
          second: 0,
          millisecond: 0,
        },
      },
      style: 0,
    };
    expect(encoder.cell(1, 1, record)).toBe('<c r="A1" s="1"><v>46023</v></c>');
    expect(record.style).toBe(1);
  });

  it('formats attributes with escaping', () => {
    expect(formatAttributes([{ name: 'a', value: '<"&>' }])).toBe(
      ' a="&lt;&quot;&amp;&gt;"',
    );
  });
});
