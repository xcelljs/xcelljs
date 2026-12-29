/**
 * The members of ExcelJS that take a file's path, as its README uses them
 * (4.4.0, MIT licence — see NOTICE).
 */
import { mkdtemp, readFile, rm, stat, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  afterAll,
  afterEach,
  beforeAll,
  describe,
  expect,
  it,
  vi,
} from 'vitest';

import ExcelJS from './index';

let dir: string;
beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'xcelljs-compat-'));
});
afterAll(() => rm(dir, { recursive: true, maxRetries: 5 }));
afterEach(() => vi.unstubAllGlobals());

const png = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48,
  0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89,
]);

function book() {
  const workbook = new ExcelJS.Workbook();
  workbook.addWorksheet('Data').addRows([
    ['Ada', 36],
    ['Lin', 41],
  ]);
  return workbook;
}

describe('workbook.xlsx', () => {
  it('writes a file and reads it into the same workbook', async () => {
    const filename = join(dir, '한글 name.xlsx');
    expect(await book().xlsx.writeFile(filename)).toBeUndefined();
    const workbook = new ExcelJS.Workbook();
    expect(await workbook.xlsx.readFile(filename)).toBe(workbook);
    expect(workbook.getWorksheet('Data')!.getCell('B2').value).toBe(41);
  });

  it('leaves both as they were where one cannot be used', async () => {
    const filename = join(dir, 'bad.xlsx');
    await writeFile(filename, 'not a workbook');
    const workbook = book();
    await expect(workbook.xlsx.readFile(filename)).rejects.toThrow();
    await expect(workbook.xlsx.readFile(join(dir, 'no'))).rejects.toThrow(
      `File not found: ${join(dir, 'no')}`,
    );
    expect(workbook.getWorksheet('Data')!.getCell('A1').value).toBe('Ada');
    // A workbook with no sheet is not one Excel opens.
    await expect(
      new ExcelJS.Workbook().xlsx.writeFile(filename),
    ).rejects.toThrow();
    expect(await readFile(filename, 'utf8')).toBe('not a workbook');
  });

  it('passes the options on', async () => {
    const filename = join(dir, 'empty.xlsx');
    const workbook = book();
    const write = vi.spyOn(workbook.xlsx, 'writeBuffer');
    await workbook.xlsx.writeFile(filename, { check: 'off' });
    expect(write).toHaveBeenCalledWith({ check: 'off' });
  });
});

describe('workbook.csv', () => {
  it('writes a file and reads it into a sheet', async () => {
    const filename = join(dir, 'data.csv');
    await book().csv.writeFile(filename, {
      sheetName: 'Data',
      encoding: 'utf8',
      formatterOptions: { delimiter: ';' },
    });
    expect(await readFile(filename, 'utf8')).toBe('\uFEFFAda;36\r\nLin;41\r\n');
    const workbook = new ExcelJS.Workbook();
    const worksheet = await workbook.csv.readFile(filename, {
      sheetName: 'Read',
      parserOptions: { delimiter: ';' },
    });
    expect(worksheet).toBe(workbook.getWorksheet('Read'));
    expect(worksheet.getRow(2).values).toEqual([undefined, 'Lin', 41]);
  });

  it('adds no sheet for a file with a quote left open', async () => {
    const filename = join(dir, 'open.csv');
    await writeFile(filename, 'n,e\n"B,b@x\nC,c@x');
    const workbook = new ExcelJS.Workbook();
    await expect(workbook.csv.readFile(filename)).rejects.toThrow(
      'the quote that opens row 2, field 1 of the CSV is never closed',
    );
    expect(workbook.worksheets).toHaveLength(0);
  });

  it('writes no file for options it cannot take', async () => {
    const filename = join(dir, 'none.csv');
    await expect(
      book().csv.writeFile(filename, { encoding: 'utf16le' }),
    ).rejects.toThrow(/as UTF-8/);
    await expect(stat(filename)).rejects.toMatchObject({ code: 'ENOENT' });
  });
});

describe('workbook.addImage', () => {
  it('reads the file named, before any buffer', async () => {
    const filename = join(dir, 'dot.png');
    await writeFile(filename, png);
    const workbook = book();
    const id = workbook.addImage({
      filename,
      buffer: new Uint8Array(1),
      extension: 'png',
    });
    expect(new Uint8Array(workbook.getImage(id).buffer)).toEqual(png);
  });
});

describe('the streaming writer and reader', () => {
  it('write a file by its name and read it by its name', async () => {
    const filename = join(dir, 'streamed-workbook.xlsx');
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({ filename });
    expect(writer.stream).toBeUndefined();
    const sheet = writer.addWorksheet('My Sheet');
    for (let i = 1; i <= 100; i++) sheet.addRow([i, `row ${i}`]).commit();
    sheet.commit();
    await writer.commit();

    const reader = new ExcelJS.stream.xlsx.WorkbookReader(filename);
    const seen: unknown[] = [];
    for await (const worksheet of reader)
      for await (const row of worksheet) seen.push(row.getCell(2).value);
    expect(seen).toHaveLength(100);
    expect(seen[99]).toBe('row 100');

    // And a name given to the call, as ExcelJS takes one there too.
    const names: string[] = [];
    for await (const { value } of new ExcelJS.stream.xlsx.WorkbookReader(
      join(dir, 'gone.xlsx'),
    ).parse(filename))
      names.push(value.name);
    expect(names).toEqual(['My Sheet']);
  });

  it('writes to the stream where both are given', async () => {
    const filename = join(dir, 'unused.xlsx');
    const chunks: Uint8Array[] = [];
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({
      filename,
      stream: { write: (chunk) => chunks.push(chunk) > 0, end() {} },
    });
    writer.addWorksheet('S').addRow([1]);
    await writer.commit();
    expect(chunks.length).toBeGreaterThan(0);
    await expect(stat(filename)).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('throws at the commit where the file cannot be written', async () => {
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({
      filename: join(dir, 'no such folder', 'a.xlsx'),
    });
    writer.addWorksheet('S').addRow([1]);
    await expect(writer.commit()).rejects.toMatchObject({ code: 'ENOENT' });
  });

  it('closes a file it could not finish', async () => {
    const filename = join(dir, 'unfinished.xlsx');
    const fs = process.getBuiltinModule('node:fs');
    const open = vi.spyOn(fs, 'createWriteStream');
    const writer = new ExcelJS.stream.xlsx.WorkbookWriter({ filename });
    const file = open.mock.results[0]!.value as { destroyed: boolean };
    open.mockRestore();
    // A workbook with no sheet cannot be written.
    await expect(writer.commit()).rejects.toThrow();
    expect(file.destroyed).toBe(true);
  });

  it('says a file is not there, as the reader says any failure', async () => {
    const filename = join(dir, 'gone.xlsx');
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(filename);
    const heard = vi.fn();
    reader.on('error', heard);
    await reader.read();
    expect(heard).toHaveBeenCalledWith(
      expect.objectContaining({ message: `File not found: ${filename}` }),
    );
  });
});

describe('in a browser', () => {
  it('says what to use instead', async () => {
    const workbook = book();
    const { WorkbookReader, WorkbookWriter } = ExcelJS.stream.xlsx;
    const calls: [() => unknown, RegExp][] = [
      [() => workbook.xlsx.readFile('a'), /`xlsx.load`/],
      [() => workbook.xlsx.writeFile('a'), /`xlsx.writeBuffer`/],
      [() => workbook.csv.readFile('a'), /`csv.read`/],
      [() => workbook.csv.writeFile('a'), /`csv.writeBuffer`/],
      [() => workbook.addImage({ filename: 'a', extension: 'png' }), /buffer/],
      [() => new WorkbookWriter({ filename: 'a' }), /`stream`/],
      [() => new WorkbookReader('a'), /bytes or a stream/],
    ];
    vi.stubGlobal('process', undefined);
    const said: string[] = [];
    for (const [call] of calls)
      said.push(await (async () => call())().then(() => 'nothing', String));
    vi.unstubAllGlobals();
    for (const [i, [, instead]] of calls.entries()) {
      expect(said[i]).toMatch(/needs a file system/);
      expect(said[i]).toMatch(instead);
    }
  });
});
