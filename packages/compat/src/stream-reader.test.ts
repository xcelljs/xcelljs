import { describe, expect, it } from 'vitest';

import {
  PENDING_STREAM_READ_WORKBOOK,
  PENDING_STREAM_READ_WORKSHEET,
  WorkbookReader,
  WorksheetReader,
} from './stream-reader';

/** What a streamed read carries, as ExcelJS 4.4.0 has it (measured). */
const CARRIED_WORKBOOK = ['constructor', 'parse', 'read'];
/** The helpers of the two classes; only `private` keeps them out of reach. */
const INSIDE = ['sheets', 'take'];
const CARRIED_WORKSHEET = [
  'columns',
  'constructor',
  'deleteColumnKey',
  'dimensions',
  'eachColumnKey',
  'getColumn',
  'getColumnKey',
  'id',
  'name',
  'parse',
  'read',
  'setColumnKey',
  'state',
  'workbook',
];

describe('the streaming reader surface', () => {
  it('is the one ExcelJS streams, and says so for the rest', () => {
    const members = (prototype: object) =>
      Object.getOwnPropertyNames(prototype).filter(
        (name) => name !== Symbol.asyncIterator.toString(),
      );
    expect(
      members(WorkbookReader.prototype).filter(
        (name) =>
          !CARRIED_WORKBOOK.includes(name) &&
          !INSIDE.includes(name) &&
          !(PENDING_STREAM_READ_WORKBOOK as readonly string[]).includes(name),
      ),
    ).toEqual([]);
    expect(
      members(WorksheetReader.prototype).filter(
        (name) =>
          !CARRIED_WORKSHEET.includes(name) &&
          !INSIDE.includes(name) &&
          !(PENDING_STREAM_READ_WORKSHEET as readonly string[]).includes(name),
      ),
    ).toEqual([]);
  });

  it('says what it cannot be told to do', () => {
    const bytes = new Uint8Array(0);
    // ExcelJS reads a file by name; compat does not reach for Node.
    expect(() => new WorkbookReader('./file.xlsx')).toThrow(/by name/);
    expect(() => new WorkbookReader(bytes, { cache: true } as never)).toThrow(
      /`cache`/,
    );
    // The text of a cell is the text here, never an index into a table.
    expect(() => new WorkbookReader(bytes, { sharedStrings: 'emit' })).toThrow(
      /sharedStrings: 'emit'/,
    );
    // `'emit'` puts them on the events instead, which nothing here
    // listens to: the rows are the ones `'ignore'` gives, as they are in
    // ExcelJS, so the option bag everyone copies is taken as it stands.
    expect(
      () => new WorkbookReader(bytes, { hyperlinks: 'emit', entries: 'emit' }),
    ).not.toThrow();
    expect(
      () => new WorkbookReader(bytes, { styles: 'emit' } as never),
    ).toThrow(/styles: 'emit'/);
    expect(
      () =>
        new WorkbookReader(bytes, {
          worksheets: 'emit',
          sharedStrings: 'cache',
          hyperlinks: 'cache',
          styles: 'cache',
          entries: 'ignore',
        }),
    ).not.toThrow();
  });
});
