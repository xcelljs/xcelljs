/**
 * What a sheet says of its cells is worked out once and then kept in step
 * with what is written. These tests hold what is kept against what a walk
 * of the whole sheet says, and hold the cost of keeping it down.
 */
import type { Worksheet } from './worksheet';

import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { cpuMillis } from './testing/cpu';

function sheet(): Worksheet {
  return new Workbook().addWorksheet('S');
}

/** Everything the sheet answers from what it keeps. */
function answers(ws: Worksheet): unknown {
  const rows: unknown[] = [];
  ws.eachRow((row, number) => {
    const cells: number[] = [];
    row.eachCell((_cell, col) => cells.push(col));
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
      ws.getRow(8); // as far as the rows below go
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
