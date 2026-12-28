import { MAX_ROWS } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import {
  DefinedNames,
  PENDING_DEFINED_NAMES,
  decodeRange,
} from './defined-names';
import { cpuMillis } from './testing/cpu';
import { Workbook } from './workbook';

/** What `wb.definedNames` carries, as ExcelJS 4.4.0 has it (measured 2026-12-01). */
const CARRIED = [
  'add',
  'addEx',
  'forEach',
  'getNames',
  'getNamesEx',
  'getRanges',
  'model',
  'remove',
  'removeAllNames',
  'removeEx',
  'spliceColumns',
  'spliceRows',
];

/** ExcelJS's own prototype, less its constructor and its private helper. */
const EXCELJS_MEMBERS = [
  'add',
  'addEx',
  'forEach',
  'getMatrix',
  'getNames',
  'getNamesEx',
  'getRanges',
  'model',
  'normaliseMatrix',
  'remove',
  'removeAllNames',
  'removeEx',
  'spliceColumns',
  'spliceRows',
];

function book(): Workbook {
  const wb = new Workbook();
  wb.addWorksheet('Data');
  wb.addWorksheet('Other');
  return wb;
}

describe('a workbook’s defined names', () => {
  it('says what every member of ExcelJS’s own is', () => {
    const own = new Set(Object.getOwnPropertyNames(DefinedNames.prototype));
    expect([...CARRIED, ...PENDING_DEFINED_NAMES].sort()).toEqual(
      EXCELJS_MEMBERS,
    );
    for (const name of [...CARRIED, ...PENDING_DEFINED_NAMES])
      expect([name, own.has(name)]).toEqual([name, true]);
  });

  it('refuses the members it does not carry', () => {
    const names = book().definedNames as unknown as Record<string, unknown>;
    for (const name of PENDING_DEFINED_NAMES) {
      const says = new RegExp(`\`${name}\`.*xcelljs/migration`);
      expect(() => names[name]).toThrow(says);
    }
  });

  it('takes a cell or a range apart, and says no to anything else', () => {
    expect(decodeRange('Data!$A$1')).toEqual({
      sheetName: 'Data',
      address: 'A1',
      row: 1,
      col: 1,
    });
    expect(decodeRange("'My Sheet'!$B$2:$C$3")).toEqual({
      sheetName: 'My Sheet',
      top: 2,
      left: 2,
      bottom: 3,
      right: 3,
    });
    // Written the other way round, it still names the same block.
    expect(decodeRange('Data!$C$3:$B$2')).toEqual({
      sheetName: 'Data',
      top: 2,
      left: 2,
      bottom: 3,
      right: 3,
    });
    expect(decodeRange("'O''Brien'!$A$1")?.sheetName).toBe("O'Brien");
    expect(decodeRange('$A$1')?.sheetName).toBeUndefined();
    // A quoted name runs to its closing quote, `!`s and all; an
    // unquoted one ends at the first `!`, which is where ExcelJS ends
    // it too (4.4.0 measured, 2026-12-06). So a second sheet inside a
    // range leaves an address no sheet has, rather than a sheet called
    // `S1!$A$1:S2`.
    expect(decodeRange("'A!B'!$A$1")?.sheetName).toBe('A!B');
    for (const text of [
      'S1!$A$1:S2!$B$2',
      // A quote that never closes is no sheet name, so what is left is
      // the whole text and no address.
      "'A'B'!$A$1",
      'Data!$A$1:$B',
      '0.07',
      'Data!$AAAA$1',
      // Three letters the sheet has no column for.
      'Data!$ZZZ$1',
      'Data!$A$1:$ZZZ$2',
      'Data!$ZZZ$1:$A$2',
    ])
      expect(decodeRange(text)).toBeUndefined();
  });

  it('moves every name a row splice moves, as ExcelJS moves them', () => {
    // What ExcelJS 4.4.0 answered for the same splices (measured
    // 2026-12-07). The splice is of the names alone: the sheet is not
    // touched, and a name on another sheet does not move.
    const made = (): Workbook => {
      const wb = book();
      wb.definedNames.add('Data!$B$2:$C$3', 'Blk');
      wb.definedNames.add('Data!$A$9', 'Low');
      wb.definedNames.add('Other!$B$2', 'Away');
      // A name over both sheets moves on the one spliced and stays put
      // on the other.
      wb.definedNames.add('Data!$E$5', 'Both');
      wb.definedNames.add('Other!$E$5', 'Both');
      return wb;
    };
    const down = made();
    down.definedNames.spliceRows('Data', 2, 0, 1);
    expect(down.definedNames.model).toEqual([
      { name: 'Blk', ranges: ['Data!$B$3:$C$4'] },
      { name: 'Low', ranges: ['Data!$A$10'] },
      { name: 'Away', ranges: ['Other!$B$2'] },
      { name: 'Both', ranges: ['Data!$E$6', 'Other!$E$5'] },
    ]);
    const up = made();
    up.definedNames.spliceRows('Data', 2, 1, 0);
    expect(up.definedNames.model).toEqual([
      { name: 'Blk', ranges: ['Data!$B$2:$C$2'] },
      { name: 'Low', ranges: ['Data!$A$8'] },
      { name: 'Away', ranges: ['Other!$B$2'] },
      { name: 'Both', ranges: ['Data!$E$4', 'Other!$E$5'] },
    ]);
    // A delete that crosses an edge takes the cells inside it.
    const crossed = made();
    crossed.definedNames.spliceRows('Data', 3, 2, 0);
    expect(crossed.definedNames.getRanges('Blk').ranges).toEqual([
      'Data!$B$2:$C$2',
    ]);
    // Sideways, the same.
    const right = made();
    right.definedNames.spliceColumns('Data', 2, 0, 1);
    expect(right.definedNames.model).toEqual([
      { name: 'Blk', ranges: ['Data!$C$2:$D$3'] },
      { name: 'Low', ranges: ['Data!$A$9'] },
      { name: 'Away', ranges: ['Other!$B$2'] },
      { name: 'Both', ranges: ['Data!$F$5', 'Other!$E$5'] },
    ]);
    // A sheet it has no name on, and a name spelled in another case,
    // move nothing: ExcelJS holds its cells by the spelling it was
    // given (4.4.0 measured, 2026-12-07).
    const still = made();
    still.definedNames.spliceRows('Nope', 1, 0, 1);
    still.definedNames.spliceRows('data', 1, 0, 1);
    expect(still.definedNames.model).toEqual(made().definedNames.model);
  });

  it('splits a block a splice puts a row inside, as ExcelJS does', () => {
    // The name keeps the cells it had, so the new row is not in it —
    // `ws.spliceRows` grows the block instead, which is Excel's answer.
    // Both are measured (4.4.0 and compat, 2026-12-07).
    const wb = book();
    wb.definedNames.add('Data!$B$2:$C$3', 'Blk');
    wb.definedNames.spliceRows('Data', 3, 0, 1);
    expect(wb.definedNames.getRanges('Blk').ranges).toEqual([
      'Data!$B$2:$C$2',
      'Data!$B$4:$C$4',
    ]);
    const sideways = book();
    sideways.definedNames.add('Data!$B$2:$C$3', 'Blk');
    sideways.definedNames.spliceColumns('Data', 3, 0, 1);
    expect(sideways.definedNames.getRanges('Blk').ranges).toEqual([
      'Data!$B$2:$B$3',
      'Data!$D$2:$D$3',
    ]);
    const sheet = book();
    sheet.definedNames.add('Data!$B$2:$C$3', 'Blk');
    sheet.getWorksheet('Data')!.getCell('B2').value = 1;
    sheet.getWorksheet('Data')!.spliceRows(3, 0, []);
    expect(sheet.definedNames.getRanges('Blk').ranges).toEqual([
      'Data!$B$2:$C$4',
    ]);
  });

  it('takes out a name a splice empties, and leaves the rest alone', () => {
    const wb = book();
    wb.definedNames.add('Data!$B$2:$C$3', 'Gone');
    // A name that is not a list of ranges was never laid out as cells,
    // so a splice does not touch it — ExcelJS's matrix never holds one.
    wb.xcelljs.setName('rate', '0.07');
    // A name written without the `$`s and a name on another sheet are
    // both left exactly as the workbook holds them: writing one again
    // would spell it anew.
    wb.xcelljs.setName('loose', 'Other!B2');
    // On the spliced sheet too, above everything that moves.
    wb.xcelljs.setName('still', 'Data!B1');
    // A name over more cells than compat lays out is not one it speaks
    // for either, however many of them are on the spliced sheet.
    wb.xcelljs.setName('huge', 'Data!$A$1:$XFD$100');
    wb.definedNames.spliceRows('Data', 5, 0, 1);
    wb.definedNames.spliceRows('Data', 2, 2, 0);
    expect(wb.definedNames.model).toEqual([
      { name: 'loose', ranges: ['Other!$B$2'] },
      { name: 'still', ranges: ['Data!$B$1'] },
    ]);
    expect(wb.xcelljs.names.map((held) => [held.name, held.formula])).toEqual([
      ['rate', '0.07'],
      ['loose', 'Other!B2'],
      ['still', 'Data!B1'],
      ['huge', 'Data!$A$1:$XFD$100'],
    ]);
  });

  it('carries the sheet a name belongs to, and its hiding, through a splice', () => {
    const wb = book();
    wb.xcelljs.setName('Shy', 'Data!$A$1', { sheet: 'Data', hidden: true });
    wb.xcelljs.setName('Shy', 'Data!$A$4');
    wb.definedNames.spliceRows('Data', 1, 0, 1);
    expect(
      wb.xcelljs.names.map((held) => [
        held.name,
        held.formula,
        held.sheet,
        held.hidden,
      ]),
    ).toEqual([
      ['Shy', 'Data!$A$2', 'Data', true],
      ['Shy', 'Data!$A$5', undefined, false],
    ]);
  });

  it('says no to a splice the sheet could not take', () => {
    const wb = book();
    wb.definedNames.add('Data!$B$2', 'N');
    const names = wb.definedNames as unknown as {
      spliceRows: (...args: unknown[]) => void;
      spliceColumns: (...args: unknown[]) => void;
    };
    // Row 0 is no row. ExcelJS splices its list at index 0 all the
    // same, so a splice nobody could mean moves every name by a row:
    // `spliceRows('S', 0, 1, 0)` took `$B$2` to `$B$1` (4.4.0 measured,
    // 2026-12-07).
    expect(() => names.spliceRows('Data', 0, 1, 0)).toThrow(
      'the row to splice at must be a whole number of at least 1: 0',
    );
    expect(() => names.spliceColumns('Data', 1.5, 0, 1)).toThrow(
      'the column to splice at must be a whole number of at least 1: 1.5',
    );
    expect(() => names.spliceRows('Data', 1, -1, 0)).toThrow(
      'the number to take out must be a whole number of at least 0: -1',
    );
    expect(() => names.spliceRows('Data', 1, 0, undefined)).toThrow(
      'the number to put in must be a whole number of at least 0: undefined',
    );
    expect(() => names.spliceRows(7, 1, 0, 1)).toThrow(
      'a splice is of one sheet, named: 7',
    );
    // Nothing of that was written.
    expect(wb.definedNames.getRanges('N').ranges).toEqual(['Data!$B$2']);
    // A cell pushed past the last row is refused, and the workbook is
    // as it was — the core refuses the same thing on `ws.spliceRows`.
    const far = book();
    far.definedNames.add(`Data!$B$${MAX_ROWS}`, 'Far');
    far.definedNames.add('Data!$A$1', 'Near');
    expect(() => far.definedNames.spliceRows('Data', 1, 0, 1)).toThrow(
      `the splice would push row ${MAX_ROWS} of "Far" past the sheet's last row (${MAX_ROWS})`,
    );
    expect(far.definedNames.model).toEqual([
      { name: 'Far', ranges: [`Data!$B$${MAX_ROWS}`] },
      { name: 'Near', ranges: ['Data!$A$1'] },
    ]);
  });

  it('grows cells back into the ranges ExcelJS reports', () => {
    const wb = book();
    const names = wb.definedNames;
    // Two cells one above the other are one range (4.4.0 measured).
    names.add('Data!$A$1', 'n');
    names.add('Data!$A$2', 'n');
    expect(names.getRanges('n')).toEqual({
      name: 'n',
      ranges: ['Data!$A$1:$A$2'],
    });
    // An L is the tall part and then the rest.
    names.add('Data!$B$2', 'n');
    expect(names.getRanges('n').ranges).toEqual([
      'Data!$A$1:$A$2',
      'Data!$B$2',
    ]);
    // A cell taken out of the middle leaves the two ends.
    names.add('Data!$A$1:$C$1', 'm');
    names.remove('Data!$B$1', 'm');
    expect(names.getRanges('m').ranges).toEqual(['Data!$A$1', 'Data!$C$1']);
    // A range takes nothing out, as in ExcelJS.
    names.remove('Data!$A$1:$C$1', 'm');
    expect(names.getRanges('m').ranges).toEqual(['Data!$A$1', 'Data!$C$1']);
    // Nor does a cell the name is not in: the name is not written at
    // all, so what the file says of it stays as it was said.
    names.remove('Data!$Z$9', 'm');
    expect(names.getRanges('m').ranges).toEqual(['Data!$A$1', 'Data!$C$1']);
    expect(names.getRanges('nothing')).toEqual({ name: 'nothing', ranges: [] });
    // Nothing to take out of a name that is not there, or out of
    // something that is not a cell at all.
    names.removeEx({ sheetName: 'Data', row: 1, col: 1 }, 'nothing');
    names.remove('0.07', 'n');
    names.removeEx({ row: 1, col: 1 }, 'n');
    expect(names.getRanges('n').ranges).toEqual([
      'Data!$A$1:$A$2',
      'Data!$B$2',
    ]);
  });

  it('says which names a cell is in, and walks every cell', () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1:$A$2', 'n');
    wb.definedNames.add('Data!$A$1', 'm');
    expect(wb.definedNames.getNames('Data!$A$1')).toEqual(['n', 'm']);
    expect(wb.definedNames.getNames('Data!$B$9')).toEqual([]);
    expect(wb.definedNames.getNames('0.07')).toEqual([]);
    expect(wb.definedNames.getNamesEx({ sheetName: 'Data' })).toEqual([]);
    // Two cells in one row, so the order of the columns is seen too.
    wb.definedNames.add('Data!$B$1', 'n');
    const seen: string[] = [];
    wb.definedNames.forEach((name, cell) =>
      seen.push(
        `${name} ${cell.sheetName}!${cell.address} ${cell.row},${cell.col}`,
      ),
    );
    expect(seen).toEqual([
      'n Data!A1 1,1',
      'n Data!B1 1,2',
      'n Data!A2 2,1',
      'm Data!A1 1,1',
    ]);
  });

  it('takes a cell out of every name', () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'n');
    wb.definedNames.add('Data!$A$1', 'm');
    wb.definedNames.removeAllNames({
      sheetName: 'Data',
      address: 'A1',
      row: 1,
      col: 1,
    });
    expect(wb.definedNames.model).toEqual([]);
    // A name with no cell left is gone from the workbook too.
    expect(wb.xcelljs.names).toEqual([]);
  });

  it('refuses what it cannot make a name of', () => {
    const wb = book();
    expect(() => wb.definedNames.add('0.07', 'n')).toThrow(
      /takes a cell or a range/,
    );
    expect(() => wb.definedNames.add('$A$1', 'n')).toThrow(
      /must say which sheet/,
    );
    // A name over a whole column would hold a cell object per cell in
    // ExcelJS; here it is turned down rather than left to crawl.
    expect(() => wb.definedNames.add('Data!$A$1:$A$300000', 'big')).toThrow(
      /may cover 250000 cells/,
    );
    expect(() => {
      wb.definedNames.model = [
        { name: 'big', ranges: ['Data!$A$1:$B$300000'] },
      ];
    }).toThrow(/may cover 250000 cells/);
    expect(() => {
      wb.definedNames.model = 'nope' as never;
    }).toThrow(/must be an array/);
  });

  it('writes the whole list through model, and keeps what it cannot say', () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'gone');
    // A name the core holds that is not a list of ranges is not in the
    // model and is not touched by setting one.
    wb.xcelljs.setName('rate', '0.07');
    wb.definedNames.model = [
      { name: 'kept', ranges: ['Data!$B$2', 'Data!A1'] },
    ];
    expect(wb.definedNames.model).toEqual([
      { name: 'kept', ranges: ['Data!$B$2'] },
    ]);
    expect(wb.xcelljs.names.map((held) => held.name).sort()).toEqual([
      'kept',
      'rate',
    ]);
  });

  it('takes a model entry with no ranges, and quotes a sheet that needs it', () => {
    const wb = book();
    wb.addWorksheet('My Sheet');
    wb.definedNames.model = [
      { name: 'empty' } as never,
      { name: 'spaced', ranges: ["'My Sheet'!$A$1"] },
    ];
    expect(wb.definedNames.model).toEqual([
      { name: 'spaced', ranges: ["'My Sheet'!$A$1"] },
    ]);
  });

  it('keeps a name hidden while its cells are changed', () => {
    const wb = book();
    wb.xcelljs.setName('shy', 'Data!$A$1', { hidden: true });
    wb.definedNames.add('Data!$A$2', 'shy');
    expect(wb.xcelljs.names).toEqual([
      {
        name: 'shy',
        formula: 'Data!$A$1:$A$2',
        sheet: undefined,
        hidden: true,
      },
    ]);
  });

  it('adds a thousand cells without crawling', () => {
    const wb = book();
    const start = cpuMillis();
    for (let row = 1; row <= 1000; row++)
      wb.definedNames.add(`Data!$A$` + row, 'many');
    const took = cpuMillis() - start;
    expect(wb.definedNames.getRanges('many').ranges).toEqual([
      'Data!$A$1:$A$1000',
    ]);
    // Every add reads the names back from the workbook, so this is the
    // shape of the cost; a thousand of them stay well inside a second.
    expect(took).toBeLessThan(5_000);
  });

  it('lays out no name a splice cannot touch', () => {
    const wb = book();
    // Eight names over a hundred thousand cells each, none of them on
    // the sheet being spliced. Laying them out to find that out costs
    // the memory of eight hundred thousand cells; reading the sheets
    // out of their formulas costs nothing.
    for (let n = 0; n < 8; n++)
      wb.xcelljs.setName(`wide_${n}`, 'Other!$A$1:$J$10000');
    wb.definedNames.add('Data!$A$1', 'small');
    const start = cpuMillis();
    wb.definedNames.spliceRows('Data', 1, 0, 1);
    const took = cpuMillis() - start;
    expect(wb.definedNames.getRanges('small').ranges).toEqual(['Data!$A$2']);
    // 0.6ms here against 199ms when every name was laid out first
    // (same machine, 2026-12-07).
    expect(took).toBeLessThan(50);
  });

  it('keeps a comma inside a sheet’s name out of the ranges', () => {
    const wb = new Workbook();
    wb.addWorksheet('Sales, Q4');
    wb.definedNames.add("'Sales, Q4'!$A$1", 'n');
    expect(wb.definedNames.getRanges('n').ranges).toEqual(["'Sales, Q4'!$A$1"]);
    wb.definedNames.add("'Sales, Q4'!$A$2", 'n');
    expect(wb.definedNames.getRanges('n').ranges).toEqual([
      "'Sales, Q4'!$A$1:$A$2",
    ]);
  });

  it('will not speak for a name that is not a list of ranges', () => {
    const wb = book();
    wb.xcelljs.setName('Discount', '0.07', { hidden: true });
    const says = /not a list of ranges \(0\.07\)/;
    expect(() => wb.definedNames.add('Data!$A$1', 'Discount')).toThrow(says);
    expect(() => wb.definedNames.add('Data!$A$1', 'discount')).toThrow(says);
    expect(() => wb.definedNames.remove('Data!$A$1', 'Discount')).toThrow(says);
    expect(() => {
      wb.definedNames.model = [{ name: 'Discount', ranges: [] }];
    }).toThrow(says);
    // The workbook still says what it said, untouched.
    expect(wb.xcelljs.names).toEqual([
      { name: 'Discount', formula: '0.07', sheet: undefined, hidden: true },
    ]);
  });

  it('takes an address without the dollars, and no row the sheet lacks', () => {
    const wb = book();
    // ExcelJS reads `Data!A1:B2` and answers absolute (4.4.0 measured).
    wb.definedNames.add('Data!A1:B2', 'rel');
    expect(wb.definedNames.getRanges('rel').ranges).toEqual(['Data!$A$1:$B$2']);
    for (const outside of ['Data!$A$0', 'Data!$A$1048577', 'Data!$A$1:$A$0'])
      expect(() => wb.definedNames.add(outside, 'out')).toThrow(
        /takes a cell or a range/,
      );
  });

  it('counts the cells a name ends up with, not the ones it was given', () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1:$J$25000', 'big');
    // Already covered, so the name is no bigger for being told again.
    wb.definedNames.add('Data!$A$1', 'big');
    expect(wb.definedNames.getRanges('big').ranges).toEqual([
      'Data!$A$1:$J$25000',
    ]);
  });

  it('turns a huge range down without laying its cells out', () => {
    const wb = book();
    const start = cpuMillis();
    // Twenty million cells: counted, never held. Laying them out to
    // find out how many there are runs the heap out.
    expect(() => wb.definedNames.add('Data!$A$1:$T$1000000', 'big')).toThrow(
      /may cover 250000 cells/,
    );
    expect(cpuMillis() - start).toBeLessThan(1_000);
  });

  it('takes no cell the sheet has not got, however it is handed one', () => {
    const wb = book();
    // `addEx` is given the cell already taken apart, so nothing has
    // looked at the address on the way in.
    for (const outside of [
      { sheetName: 'Data', address: 'A0', row: 0, col: 1 },
      { sheetName: 'Data', row: MAX_ROWS + 1, col: 1 },
      { sheetName: 'Data', row: 1, col: 0 },
      { sheetName: 'Data', top: 1, left: 1, bottom: 2, right: 20_000 },
      { sheetName: 'Data' },
    ])
      expect(() => wb.definedNames.addEx(outside, 'out')).toThrow(
        /takes a cell the sheet has/,
      );
    expect(wb.xcelljs.names).toEqual([]);
  });

  it('is the same name however it is spelled', () => {
    const wb = book();
    wb.definedNames.add('Data!$A$1', 'rate');
    // Excel tells names apart without case, so this is that name again
    // — ExcelJS would hold two (apps/docs/migration.md).
    wb.definedNames.add('Data!$A$2', 'Rate');
    // The spelling the workbook holds is the one it keeps: the caller's
    // is only how the name was looked up.
    expect(wb.definedNames.model).toEqual([
      { name: 'rate', ranges: ['Data!$A$1:$A$2'] },
    ]);
  });
});
