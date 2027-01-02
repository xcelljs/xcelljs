import { describe, expect, it } from 'vitest';

import {
  PENDING_STREAM_WORKBOOK,
  PENDING_STREAM_WORKSHEET,
  WorkbookWriter,
  WorksheetWriter,
  stream,
} from './stream';

/** What a streamed sheet carries, as ExcelJS 4.4.0 has it (measured). */
const CARRIED_SHEET = [
  'addBackgroundImage',
  'getBackgroundImageId',
  'addConditionalFormatting',
  'addRow',
  'autoFilter',
  'columns',
  'conditionalFormatting',
  'dataValidations',
  'dimensions',
  'commit',
  'commitTo',
  'committed',
  'deleteColumnKey',
  'done',
  'eachColumnKey',
  'eachRow',
  'ended',
  'finish',
  'getCell',
  'getColumn',
  'getColumnKey',
  'getRow',
  'findRow',
  'findCell',
  'headerFooter',
  'lastRow',
  'mergeCells',
  'name',
  'pageSetup',
  'pour',
  'properties',
  'protect',
  'removeConditionalFormatting',
  'rowBreaks',
  'setColumnKey',
  'sheetProtection',
  'state',
  'unprotect',
  'views',
  'workbook',
];

/** The helpers of the two classes; only `private` keeps them out of reach. */
const INSIDE = [
  'imageBytes',
  'partOfImage',
  'noteImagePart',
  'open',
  'rowValues',
  'rowOptions',
  'extras',
  'ahead',
  'held',
  'pour',
  'seal',
  'step',
  'beforeCommit',
];

const CARRIED_WORKBOOK = [
  'creator',
  'lastModifiedBy',
  'title',
  'subject',
  'keywords',
  'category',
  'description',
  'language',
  'revision',
  'contentStatus',
  'company',
  'manager',
  'created',
  'modified',
  'lastPrinted',
  'views',
  'addImage',
  'getImage',
  'addWorksheet',
  'advance',
  'check',
  'commit',
  'definedNames',
  'failed',
  'getWorksheet',
  'media',
  'mine',
  'nextId',
];

describe('the streaming surface', () => {
  it('is the one ExcelJS streams, and says so for the rest', () => {
    // Nothing reaches the file by being inherited from the document
    // classes: every member is either carried or refused by name.
    const members = (prototype: object) =>
      Object.getOwnPropertyNames(prototype).filter(
        (name) => name !== 'constructor' && !name.startsWith('#'),
      );
    expect(
      members(WorksheetWriter.prototype).filter(
        (name) =>
          !CARRIED_SHEET.includes(name) &&
          !INSIDE.includes(name) &&
          !(PENDING_STREAM_WORKSHEET as readonly string[]).includes(name),
      ),
    ).toEqual([]);
    expect(
      members(WorkbookWriter.prototype).filter(
        (name) =>
          !CARRIED_WORKBOOK.includes(name) &&
          !INSIDE.includes(name) &&
          !(PENDING_STREAM_WORKBOOK as readonly string[]).includes(name),
      ),
    ).toEqual([]);
  });

  it('says which options it cannot take', () => {
    expect(() => new WorkbookWriter({ path: 'out.xlsx' } as never)).toThrow(
      /`path`/,
    );
    expect(
      () => new WorkbookWriter({ zip: { comment: 'x' } } as never),
    ).toThrow(/`zip.comment`/);
    // What it takes, needed or not: how hard to compress changes nothing.
    expect(
      () =>
        new WorkbookWriter({
          useSharedStrings: true,
          useStyles: false,
          zip: { forceZip64: true, store: false, zlib: { level: 9 } },
        }),
    ).not.toThrow();
  });

  it('is reached the way ExcelJS reaches it', () => {
    expect(stream.xlsx.WorkbookWriter).toBe(WorkbookWriter);
    const wb = new stream.xlsx.WorkbookWriter();
    expect(wb.nextId).toBe(1);
    const ws = wb.addWorksheet();
    expect(ws.id).toBe(1);
    expect(ws.name).toBe('sheet1');
    expect(ws.state).toBe('visible');
    expect(ws.workbook).toBe(wb);
    expect(wb.getWorksheet()).toBe(ws);
    expect(wb.getWorksheet(1)).toBe(ws);
    expect(wb.getWorksheet('sheet1')).toBe(ws);
    expect(wb.getWorksheet('nope')).toBeUndefined();
    expect(wb.nextId).toBe(2);
  });
});
