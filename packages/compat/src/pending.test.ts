import { describe, expect, it } from 'vitest';

import { Cell, PENDING_CELL } from './cell';
import { Column, PENDING_COLUMN } from './column';
import { PENDING_ROW, Row } from './row';
import {
  PENDING_STREAM_WORKBOOK,
  PENDING_STREAM_WORKSHEET,
  WorkbookWriter,
  WorksheetWriter,
} from './stream';
import {
  PENDING_STREAM_READ_WORKBOOK,
  PENDING_STREAM_READ_WORKSHEET,
  WorkbookReader,
  WorksheetReader,
} from './stream-reader';
import { PENDING_TABLE } from './table';
import { PENDING_WORKBOOK, Workbook } from './workbook';
import { PENDING_WORKSHEET, Worksheet } from './worksheet';

type Loose = Record<string, unknown>;

describe('what compat does not carry yet', () => {
  it('refuses every pending member, on reading and on writing', () => {
    const workbook = new Workbook();
    const sheet = workbook.addWorksheet('S');
    const holders: [object, readonly string[]][] = [
      [workbook, PENDING_WORKBOOK],
      [sheet, PENDING_WORKSHEET],
      [sheet.getRow(1), PENDING_ROW],
      [sheet.getColumn(1), PENDING_COLUMN],
      [sheet.getCell('A1'), PENDING_CELL],
      [
        sheet.addTable({
          name: 'T',
          ref: 'D1',
          columns: [{ name: 'a' }],
          rows: [[1]],
        }),
        PENDING_TABLE,
      ],
    ];
    const writer = new WorkbookWriter();
    holders.push([writer, PENDING_STREAM_WORKBOOK]);
    holders.push([writer.addWorksheet('S'), PENDING_STREAM_WORKSHEET]);
    holders.push([
      new WorkbookReader(new Uint8Array(0)),
      PENDING_STREAM_READ_WORKBOOK,
    ]);
    holders.push([WorksheetReader.prototype, PENDING_STREAM_READ_WORKSHEET]);
    for (const [holder, names] of holders)
      for (const name of names) {
        const says = new RegExp(`\`${name}\`.*xcelljs/migration`);
        expect(() => (holder as Loose)[name]).toThrow(says);
        expect(() => {
          (holder as Loose)[name] = 1;
        }).toThrow(says);
      }
  });

  it('refuses what it would otherwise drop on the floor', () => {
    const workbook = new Workbook();
    // ExcelJS lets a sheet be added hidden; the core cannot hide one yet.
    expect(() =>
      workbook.addWorksheet('S', { state: 'hidden' } as never),
    ).toThrow(/addWorksheet options/);
    const sheet = workbook.addWorksheet('S');
    // README: `addRow(rowValues, 'i')` — take the style of the row above.
    expect(() => sheet.addRow(['a'], 'i')).toThrow(/row style "i"/);
    expect(() => sheet.addRows([['a']], 'i')).toThrow(/row style "i"/);
    expect(sheet.addRow(['a'], 'n').number).toBe(1);
    // A column definition carrying something compat does not know would
    // otherwise be dropped without a word.
    expect(() => {
      sheet.columns = [{ key: 'd', values: [1, 2] }] as never;
    }).toThrow(/`values` in a column definition/);
    expect(() => {
      sheet.state = 'hidden';
    }).toThrow(/visibility/);
  });

  it('puts every pending name on its own class', () => {
    const classes = [
      Workbook,
      Worksheet,
      Row,
      Column,
      Cell,
      WorkbookWriter,
      WorksheetWriter,
      WorkbookReader,
      WorksheetReader,
    ];
    const lists = [
      PENDING_WORKBOOK,
      PENDING_WORKSHEET,
      PENDING_ROW,
      PENDING_COLUMN,
      PENDING_CELL,
      PENDING_STREAM_WORKBOOK,
      PENDING_STREAM_WORKSHEET,
      PENDING_STREAM_READ_WORKBOOK,
      PENDING_STREAM_READ_WORKSHEET,
    ];
    lists.forEach((names, index) => {
      const own = new Set(
        Object.getOwnPropertyNames(classes[index]!.prototype),
      );
      for (const name of names)
        expect([name, own.has(name)]).toEqual([name, true]);
    });
  });
});
