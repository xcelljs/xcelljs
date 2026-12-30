/**
 * What a sheet says of its cells is worked out once and then kept in step
 * with what is written. These tests hold what is kept against what a walk
 * of the whole sheet says, and hold the cost of keeping it down.
 */
import type { Table } from './table';
import type { Worksheet } from './worksheet';

import { PassThrough } from 'node:stream';
import { describe, expect, it } from 'vitest';

import ExcelJS, { Workbook } from './index';
import { cpuMillis } from './testing/cpu';

function sheet(): Worksheet {
  return new Workbook().addWorksheet('S');
}

/** Everything the sheet answers from what it keeps. */
function answers(ws: Worksheet): unknown {
  // `rowCount` goes by the rows handed out too, which would hide the rest.
  ws['touched'] = 0;
  const rows: unknown[] = [];
  ws.eachRow((row, number) => {
    const cells: unknown[] = [];
    row.eachCell((cell, col) => cells.push([col, cell.value]));
    rows.push([number, row.cellCount, row.actualCellCount, cells]);
  });
  return {
    rowCount: ws.rowCount,
    actualRowCount: ws.actualRowCount,
    columnCount: ws.columnCount,
    actualColumnCount: ws.actualColumnCount,
    columns: ws.columns.length,
    held: ws.findRows(1, 8)?.map((row) => row?.number),
    covered: [1, 2, 3, 4, 5, 6, 7, 8].map((row) => ws.coveredColumns(row)),
    reach: [1, 2, 3, 4, 5, 6, 7, 8].map((row) => ws.getRow(row).cellCount),
    rows,
  };
}

/** The same, read off the sheet anew. */
function readAgain(ws: Worksheet): unknown {
  (ws as unknown as { forget(): void }).forget();
  return answers(ws);
}

/** How many rows hold a value, counted on the sheet itself. */
function readRows(ws: Worksheet): number {
  const rows = new Set<number>();
  for (const cell of ws.core.cells())
    if (cell.value.kind !== 'empty') rows.add(cell.row);
  return rows.size;
}

/** The same numbers on every run (mulberry32). */
function numbers(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (state + 0x6d2b79f5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t;
    return ((t ^ (t >>> 14)) >>> 0) % below;
  };
}

describe('what a sheet keeps about its cells', () => {
  it('is what a walk of the sheet says, whatever was written', () => {
    for (let seed = 1; seed <= 40; seed++) {
      const next = numbers(seed);
      const ws = sheet();
      const done: string[] = [];
      for (let step = 0; step < 40; step++) {
        const row = next(8) + 1;
        const col = next(6) + 1;
        const what = next(9);
        done.push(`${what}@${row}:${col}`);
        const cell = ws.getCell(row, col);
        if (what < 2) cell.value = step;
        else if (what < 5) cell.value = null;
        else if (what === 5) cell.font = { bold: true };
        else if (what === 6)
          ws.getRow(row).values = [null, step, null, next(2) ? 'x' : null];
        else if (what === 7) {
          if (cell.isMerged) ws.unMergeCells(row, col, row, col);
          else if (!ws.getCell(row, col + 1).isMerged)
            ws.mergeCells(row, col, row, col + 1);
        } else ws.getRow(row).font = { italic: true };
        const kept = answers(ws);
        expect(kept, `${seed}: ${done.join(' ')}`).toEqual(readAgain(ws));
      }
    }
  });

  it('is that after writes that reach many cells, with nothing read between', () => {
    const cellOf = (row: number, col: number) => 'ABCDEFGH'[col - 1]! + row;
    /** How often each kind of write went through: one never done tells nothing. */
    const through = new Map<string, number>();
    /** One of these, or a refusal where there is none to write to. */
    const one = <T>(of: Iterable<T>, next: (below: number) => number): T => {
      const all = [...of];
      if (all.length === 0) throw new Error('nothing to write to');
      return all[next(all.length)]!;
    };
    for (let seed = 1; seed <= 300; seed++) {
      const next = numbers(seed);
      const ws = sheet();
      const done: string[] = [];
      for (let step = 0; step < 25; step++) {
        const row = next(6) + 1;
        const col = next(5) + 1;
        const at = cellOf(row, col);
        const box = `${at}:${cellOf(row + next(3), col + next(3))}`;
        const tables = () => ws.getTables() as unknown as Table[];
        const writes: Record<string, () => void> = {
          value: () => (ws.getCell(at).value = step),
          null: () => (ws.getCell(at).value = null),
          again: () => (ws.getCell(at).value = null),
          font: () => (ws.getCell(at).font = { bold: true }),
          style: () => (ws.getCell(at).style = { numFmt: '0.0' }),
          rowFont: () => (ws.getRow(row).font = { bold: true }),
          columnFont: () => (ws.getColumn(col).font = { bold: true }),
          values: () => (ws.getRow(row).values = [step, null, 'x', null]),
          shared: () =>
            (ws.getCell(at).value = {
              formula: 'H1',
              shareType: 'shared',
              ref: box,
            }),
          joins: () => {
            const from = one(
              [...ws.core.cells()].filter(
                ({ value }) => value.kind === 'formula' && value.formula !== '',
              ),
              next,
            );
            ws.getCell(from.row + next(3), from.col + next(3)).value = {
              sharedFormula: from.address,
            };
          },
          fill: () => ws.fillFormula(box, 'H1', [1, 2]),
          array: () => ws.fillFormula(box, 'H1', [1, 2], 'array'),
          merge: () => ws.mergeCells(box),
          unmerge: () => ws.unMergeCells(one(ws.core.merges, next)),
          table: () =>
            ws.addTable({
              name: `Table_${step}`, // `T1` is a cell, and refused
              ref: at,
              headerRow: true,
              totalsRow: next(2) === 0,
              columns: [{ name: 'a' }, { name: 'b' }],
              rows: [
                [1, null],
                [null, 2],
              ],
            }),
          tableRow: () => {
            const table = one(tables(), next);
            if (next(2)) table.addRow([step, null]);
            else table.removeRows(0, 1);
            table.commit();
          },
          tableColumn: () => {
            const table = one(tables(), next);
            if (next(2)) table.addColumn({ name: `c${step}` }, [step, null]);
            else table.removeColumns(0, 1);
            table.commit();
          },
          tableTotals: () => {
            const table = one(tables(), next);
            table.totalsRow = !table.totalsRow;
            table.commit();
          },
          tableHeader: () => {
            const table = one(tables(), next);
            table.headerRow = !table.headerRow;
            table.commit();
          },
          tableGone: () => ws.removeTable(one(tables(), next).name),
          splice: () => ws.spliceRows(row, next(2), ...(next(2) ? [[1]] : [])),
          spliceColumns: () => ws.spliceColumns(col, 1, [1, null, 3]),
          insert: () => ws.insertRow(row, [null, step]),
          copy: () => ws.duplicateRow(row, 1, next(2) === 0),
          link: () =>
            (ws.getCell(at).value = { text: 'x', hyperlink: 'https://a.b/' }),
          cellMerge: () =>
            ws.getCell(row + next(2), col + 1).merge(ws.getCell(at)),
          height: () => (ws.getRow(row).height = next(2) ? 20 : undefined),
          rowHidden: () => (ws.getRow(row).hidden = next(2) === 0),
          width: () => (ws.getColumn(col).width = next(2) ? 20 : undefined),
          columnHidden: () => (ws.getColumn(col).hidden = next(2) === 0),
          columns: () => (ws.columns = [{ header: 'h', width: 9 }, {}]),
          coreColumn: () =>
            (ws.core.column(col).width = next(2) ? 20 : undefined),
          core: () => (ws.core.cell(at).value = next(2) ? step : null),
          coreStyle: () =>
            (ws.core.cell(at).style = { numberFormat: `0"${step}"` }),
          coreClear: () => ws.core.cell(at).clear(),
          coreRow: () => (ws.core.row(row).height = next(2) ? 20 : undefined),
          coreMerge: () => ws.core.merge(box),
        };
        // The writes to a table need one, so tables are made more often.
        const names = [...Object.keys(writes), 'table', 'table', 'table'];
        const name = names[next(names.length)]!;
        try {
          through.set(name, through.get(name) ?? 0);
          writes[name]!();
          through.set(name, through.get(name)! + 1);
          done.push(`${name}@${box}`);
        } catch {
          done.push(`(${name}@${box})`); // refused, and nothing is written
        }
        if (next(3) > 0) continue;
        const kept = answers(ws);
        expect(kept, `${seed}: ${done.join(' ')}`).toEqual(readAgain(ws));
      }
    }
    for (const [name, times] of through)
      expect(times, name).toBeGreaterThan(10);
  });

  it('counts every cell a shared formula is written over', () => {
    for (const write of [
      (ws: Worksheet) => (ws.getCell('B1').value = null),
      (ws: Worksheet) => (ws.getRow(1).font = { bold: true }),
      (ws: Worksheet) => (ws.getCell('B1').font = { bold: true }),
    ]) {
      const ws = sheet();
      ws.addRow([1, 2, 3]);
      ws.getCell('A2').value = {
        formula: 'C1',
        shareType: 'shared',
        ref: 'A2:A5',
      };
      write(ws);
      expect(ws.rowCount).toBe(5);
      expect(ws.addRow([123]).number).toBe(6);
      expect(ws.getCell('A3').value).toEqual({ sharedFormula: 'A2' });
    }
  });

  it('counts what is written before a row is emptied', () => {
    // A fill, and a write through the core, each with a splice right after:
    // emptying the row is a write of its own, and is not to hide the other.
    for (const write of [
      (ws: Worksheet) => ws.fillFormula('B2:D4', 'A1'),
      (ws: Worksheet) => (ws.core.cell('D4').value = 1),
    ]) {
      const ws = sheet();
      ws.getCell('A1').value = 1;
      expect([ws.rowCount, ws.columnCount]).toEqual([1, 1]);
      write(ws);
      ws.spliceRows(6, 1, [1]);
      expect([ws.columnCount, ws.getRow(4).cellCount]).toEqual([4, 4]);
      expect(ws.actualRowCount).toBe(readRows(ws));
    }
  });

  it('counts the cells of a table that hold something, and no others', () => {
    const ws = sheet();
    const table = ws.addTable({
      name: 'Sales',
      ref: 'A1',
      columns: [{ name: 'a' }, { name: 'b' }],
      rows: [
        [1, 2],
        [null, null],
        [5, 6],
      ],
    });
    const held = () => {
      const rows: number[] = [];
      ws.eachRow((_row, number) => rows.push(number));
      return [ws.actualRowCount, rows, ws.getRow(4).actualCellCount];
    };
    expect(held()).toEqual([3, [1, 2, 4], 2]);
    table.removeRows(2, 1);
    table.commit();
    expect(ws.core.hasCell(4, 1)).toBe(false);
    expect(held()).toEqual([2, [1, 2], 0]);
  });

  it('counts what went through the core before a table was written', () => {
    const columns = [{ name: 'a' }];
    for (const write of [
      (ws: Worksheet) => {
        ws.addTable({ name: 'More', ref: 'E1', columns, rows: [[1]] });
      },
      (ws: Worksheet) => {
        const table = ws.getTable('Sales') as unknown as Table;
        table.totalsRow = true;
        table.commit();
      },
    ]) {
      const ws = sheet();
      ws.addTable({ name: 'Sales', ref: 'A1', columns, rows: [[1]] });
      expect(ws.coveredColumns(7)).toEqual([]);
      ws.core.merge('B7:C7');
      write(ws);
      expect(ws.coveredColumns(7)).toEqual([2, 3]);
    }
  });

  it('reaches a row stored for nothing but a format', () => {
    const ws = sheet();
    ws.getCell('A1').value = 1;
    expect(ws.rowCount).toBe(1);
    ws.getCell('B5').font = { bold: true };
    ws['touched'] = 0; // the row was handed out as well, which hides it
    expect(ws.rowCount).toBe(5);
  });

  it('counts no cell for the format its column shows already', () => {
    const ws = sheet();
    ws.getCell('A1').value = 1;
    ws.getColumn(2).font = { bold: true };
    expect(ws.getRow(1).cellCount).toBe(1);
    ws.getCell('B1').font = { bold: true };
    expect(ws.core.hasCell(1, 2)).toBe(false);
    expect(ws.getRow(1).cellCount).toBe(1);
    ws.getCell('B1').font = { italic: true };
    expect(ws.getRow(1).cellCount).toBe(2);
  });

  it('lets go of the last row when its last cell is emptied', () => {
    const ws = sheet();
    ws.core.cell('A1').value = 1;
    ws.core.cell('C4').value = 1;
    expect([ws.rowCount, ws.columnCount]).toEqual([4, 3]);
    // Through the cell alone: `getCell` would count the row as handed out.
    ws.findCell('C4')!.value = null;
    expect([ws.rowCount, ws.columnCount, ws.actualRowCount]).toEqual([1, 1, 1]);
  });
});

describe('the cost of a merge', () => {
  it('does not grow with the merges there are', () => {
    const ws = sheet();
    const start = cpuMillis();
    for (let row = 1; row <= 10_000; row++) {
      ws.addRow([row, 'a', 'b']);
      ws.mergeCells(row, 2, row, 3);
    }
    expect([ws.rowCount, ws.columnCount]).toEqual([10_000, 3]);
    // CPU milliseconds (`cpuMillis`). Reading every merge again for each
    // row is 10,000 × 10,000 of them.
    expect(cpuMillis() - start).toBeLessThan(3000);
  });
});

describe('the cost of a null', () => {
  // CPU milliseconds (`cpuMillis`). Reading the sheet over for every row
  // is 10,000 × 10,000 rows, which takes tens of seconds.
  it('is that of its cell when rows are added', () => {
    const ws = sheet();
    const start = cpuMillis();
    for (let row = 1; row <= 10_000; row++)
      ws.addRow([row, null, 'a', null, null]);
    expect(ws.rowCount).toBe(10_000);
    expect(cpuMillis() - start).toBeLessThan(3000);
  });

  it('is that of its cell when a wide row is emptied from its end', () => {
    const ws = sheet();
    ws.addRow(Array<number>(16_000).fill(1));
    expect(ws.columnCount).toBe(16_000);
    const start = cpuMillis();
    for (let col = 16_000; col > 1; col--) ws.getCell(1, col).value = null;
    expect([ws.columnCount, ws.getRow(1).cellCount]).toEqual([1, 1]);
    // CPU milliseconds (`cpuMillis`). Going through what is left of the row
    // for each cell is 16,000 × 8,000 of them.
    expect(cpuMillis() - start).toBeLessThan(1000);
  });

  it('is that of its cell when rows are written over', () => {
    const ws = sheet();
    for (let row = 1; row <= 10_000; row++) ws.addRow([row, 'a', 'b']);
    const start = cpuMillis();
    for (let row = 1; row <= 10_000; row++)
      ws.getRow(row).values = ['x', null, 2];
    expect(ws.actualRowCount).toBe(10_000);
    expect(cpuMillis() - start).toBeLessThan(3000);
  });
});

describe('the cost of a format put on a row', () => {
  it('is that of its cells when rows are added', () => {
    const ws = sheet();
    const start = cpuMillis();
    for (let row = 1; row <= 10_000; row++) {
      const added = ws.addRow([row, null, 'a']);
      added.font = { bold: true };
      added.alignment = { horizontal: 'center' };
    }
    expect([ws.rowCount, ws.columnCount]).toEqual([10_000, 3]);
    expect(ws.getCell('C10000').font).toEqual({ bold: true });
    // CPU milliseconds (`cpuMillis`), as for a null.
    expect(cpuMillis() - start).toBeLessThan(3000);
  });
});

describe('where a shared formula is written', () => {
  it('is known without a walk of the sheet for every cell sharing it', () => {
    const ws = sheet();
    ws.getCell('B1').value = { formula: 'A1*2' };
    const start = cpuMillis();
    for (let row = 2; row <= 5000; row++) {
      ws.getCell(row, 2).value = { sharedFormula: 'B1' };
      expect(ws.getCell(row, 2).value).toEqual({ sharedFormula: 'B1' });
    }
    // CPU milliseconds (`cpuMillis`), as for a null.
    expect(cpuMillis() - start).toBeLessThan(3000);
  });

  it('is forgotten once a streaming writer has written its row out', () => {
    const stream = new PassThrough();
    stream.resume();
    const ws = new ExcelJS.stream.xlsx.WorkbookWriter({ stream }).addWorksheet(
      'S',
    );
    ws.getCell('A1').value = { formula: 'C1' };
    ws.getCell('A2').value = { sharedFormula: 'A1' };
    expect(ws.getCell('A2').formulaType).toBe(ExcelJS.FormulaType.Shared);
    ws.getRow(1).commit();
    // The cell holding the text is not in the sheet any more.
    expect(ws.getCell('A2').formulaType).toBe(ExcelJS.FormulaType.None);
  });

  it('is what a walk of the sheet says, whatever was written', () => {
    const cells = ['A1', 'A2', 'A3', 'A4', 'B1', 'B2', 'B3', 'B4'];
    /** What each cell says it holds. */
    const read = (ws: Worksheet) =>
      cells.map((cell) => [ws.getCell(cell).value, ws.getCell(cell).formula]);
    for (let seed = 1; seed <= 60; seed++) {
      const next = numbers(seed);
      const ws = sheet();
      const done: string[] = [];
      for (let step = 0; step < 30; step++) {
        const cell = cells[next(cells.length)]!;
        const other = cells[next(cells.length)]!;
        const what = next(6);
        done.push(`${what}@${cell},${other}`);
        const value = [
          { formula: `C${step + 1}` },
          { sharedFormula: other },
          { sharedFormula: other },
          { sharedFormula: other },
          step,
          null,
        ][what]!;
        try {
          ws.getCell(cell).value = value;
        } catch {
          // A cell that holds no formula cannot be shared from; the write
          // is refused and the sheet stays as it was.
        }
        // Several writes between two reads, so that a formula can move to
        // another cell of its group and the first cell join it again.
        if (next(3) > 0) continue;
        const kept = read(ws);
        (ws as unknown as { forget(): void }).forget();
        expect(kept, `${seed}: ${done.join(' ')}`).toEqual(read(ws));
        read(ws); // so that the next write has a map to go stale
      }
    }
  });
});
