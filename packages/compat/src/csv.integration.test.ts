/**
 * `workbook.csv` through the compat surface, against what ExcelJS 4.4.0
 * gave for the same code (measured 2026-11-27).
 */
import { readFile } from 'node:fs/promises';
import { Readable } from 'node:stream';
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

const text = (bytes: Uint8Array): string =>
  new TextDecoder('utf-8', { ignoreBOM: true }).decode(bytes);

describe('reading a csv', () => {
  it('reads a stream into a sheet of the workbook it is asked', async () => {
    const wb = new Workbook();
    const ws = await wb.csv.read(
      Readable.from(['a,b,c\n1,2', '.50,007\n"x,y",,last\n']),
    );
    // ExcelJS names it as `addWorksheet` does, in lower case.
    expect(ws.name).toBe('sheet1');
    expect(wb.worksheets).toHaveLength(1);
    expect(wb.getWorksheet('sheet1')).toBe(ws);
    expect(ws.getRow(1).values).toEqual([undefined, 'a', 'b', 'c']);
    expect(ws.getRow(3).values).toEqual([undefined, 'x,y', undefined, 'last']);
  });

  it('names the sheet after the ones already there', async () => {
    // ExcelJS adds the sheet the same way `addWorksheet` does, so a
    // second read is `sheet3`, not a clash with `sheet2` (measured
    // 4.4.0, 2026-11-27: `Existing, sheet2, sheet3`).
    const wb = new Workbook();
    wb.addWorksheet('Existing');
    expect((await wb.csv.read('x\n')).name).toBe('sheet2');
    expect((await wb.csv.read('y\n')).name).toBe('sheet3');
  });

  it('reads a word that looks like something else as the word', async () => {
    // ExcelJS reads `true` as a boolean (but `TRUE` and `FALSE` as text)
    // and `#N/A` as an error value (measured 4.4.0, 2026-11-27). Writing
    // those back gives `TRUE` and `#N/A`, so the file says something
    // else than it did; compat keeps the words.
    const wb = new Workbook();
    const ws = await wb.csv.read('true,FALSE,#N/A,#DIV/0!\n');
    expect(ws.getRow(1).values).toEqual([
      undefined,
      'true',
      'FALSE',
      '#N/A',
      '#DIV/0!',
    ]);
  });

  it('leaves a field the text it was', async () => {
    // ExcelJS reads `2.50` as 2.5 and `007` as 7, and writes those back:
    // the file comes out saying something else (measured 4.4.0,
    // 2026-11-27). compat reads a number only where the text is the one
    // that number writes, as the core does.
    const wb = new Workbook();
    const ws = await wb.csv.read('1,2.50,007,1e3\n');
    expect(ws.getRow(1).values).toEqual([undefined, 1, '2.50', '007', '1e3']);
  });

  it('leaves a date and a formula alone', async () => {
    // ExcelJS reads `2026-11-27` as a JS Date in the reader's own time
    // zone and `=1+1` as the string it is (measured 4.4.0, 2026-11-27).
    // compat keeps the date as text: the file said no more than that.
    const wb = new Workbook();
    const ws = await wb.csv.read('2026-11-27,=1+1\n');
    expect(ws.getCell('A1').value).toBe('2026-11-27');
    expect(ws.getCell('B1').value).toBe('=1+1');
  });

  it('takes text, bytes and the name to give the sheet', async () => {
    const wb = new Workbook();
    const ws = await wb.csv.read(new TextEncoder().encode('한,글\n'), {
      sheetName: 'Named',
    });
    expect(ws.name).toBe('Named');
    expect(ws.getRow(1).values).toEqual([undefined, '한', '글']);
  });

  it('hands each field to `map`, blanks and all', async () => {
    const wb = new Workbook();
    const asked: unknown[] = [];
    const ws = await wb.csv.read('a,,1\n\n"x ""y""",2\n', {
      sheetName: 'M',
      map: (value, index) => {
        asked.push([value, index]);
        return value === '' ? undefined : index === 0 ? value : Number(value);
      },
      // As in ExcelJS, `map` is asked in place of this.
      dateFormats: ['DD/MM/YYYY'],
    });
    // What ExcelJS 4.4.0 asked (2026-12-22): nothing for a blank line.
    expect(asked).toEqual([
      ['a', 0],
      ['', 1],
      ['1', 2],
      ['x "y"', 0],
      ['2', 1],
    ]);
    expect(ws.name).toBe('M');
    expect(ws.getRow(1).values).toEqual([undefined, 'a', undefined, 1]);
    expect(ws.getRow(3).values).toEqual([undefined, 'x "y"', 2]);
  });

  it('asks `map` about a line of `""` and not about a blank one', async () => {
    // As ExcelJS 4.4.0 did (2026-12-22).
    const asked: unknown[] = [];
    await new Workbook().csv.read('a\n""\n\n""', {
      map: (value, index) => asked.push([value, index]),
    });
    expect(asked).toEqual([
      ['a', 0],
      ['', 0],
      ['', 0],
    ]);
  });

  it('adds no sheet for a value no cell takes', async () => {
    const wb = new Workbook();
    const reading = wb.csv.read('a,b\n', {
      map: (_, i) => (i === 1 ? { formula: '' } : 'x'),
    });
    await expect(reading).rejects.toThrow('a formula cannot be empty text');
    expect(wb.worksheets).toHaveLength(0);
    expect((await wb.csv.read('a\n')).name).toBe('sheet1');
  });

  it.each([
    ['n,e\nA,a@x\n"B,b@x\nC,c@x', 'row 3, field 1'],
    ['n,e\nA,a@x\n"B,b@x\n"C",c@x', 'row 3, field 1'],
    ['"A","a@x"\n"B,"b@x"\n"C","c@x"', 'row 2, field 1'],
    ['"A"x,a@x', 'row 1, field 1'],
    ['A, "a" x', 'row 1, field 2'],
    ['A, "a', 'row 1, field 2'],
  ])(
    'refuses a quote not closed properly, adding no sheet: %j',
    async (csv, where) => {
      // ExcelJS 4.4.0 refused each of them (2026-12-29).
      const wb = new Workbook();
      for (const options of [{}, { map: (value: unknown) => value }])
        for (const input of [csv, Readable.from([...csv])])
          await expect(wb.csv.read(input, options)).rejects.toThrow(
            `the quote that opens ${where} of the CSV`,
          );
      expect(wb.worksheets).toHaveLength(0);
    },
  );

  it.each([
    ['"A" ,a@x', ['A', 'a@x']],
    [' "A", "a,x"', ['A', 'a,x']],
    ['A, "a\nx" , b', ['A', 'a\nx', ' b']],
    ['5" pipe,a@x', ['5" pipe', 'a@x']],
    ['5"x10",a@x', ['5"x10"', 'a@x']],
  ])('reads what ExcelJS reads: %j', async (csv, fields) => {
    // 4.4.0, 2026-12-29.
    for (const options of [{}, { map: (value: unknown) => value }]) {
      const ws = await new Workbook().csv.read(csv, options);
      expect(ws.getRow(1).values).toEqual([undefined, ...fields]);
    }
  });

  it('reads tabs and UTF-16 for `map` as it does without one', async () => {
    const wide = new Uint8Array([0xff, 0xfe, 0x61, 0, 9, 0, 0x62, 0]);
    const plain = await new Workbook().csv.read(wide);
    const asked = await new Workbook().csv.read(wide, { map: (v) => v });
    expect(plain.getRow(1).values).toEqual([undefined, 'a', 'b']);
    expect(asked.getRow(1).values).toEqual([undefined, 'a', 'b']);
  });

  it('keeps to the delimiter it is given, and to no quotes', async () => {
    const wb = new Workbook();
    const ws = await wb.csv.read('sep=,\na;"b"\n', {
      parserOptions: { delimiter: ';', quote: null },
    });
    expect(ws.getRow(1).values).toEqual([undefined, 'a', '"b"']);
  });
});

/** Serial 60 as the core holds it. */
const LEAP = {
  kind: 'date',
  value: {
    year: 1900,
    month: 2,
    day: 29,
    hour: 0,
    minute: 0,
    second: 0,
    millisecond: 0,
  },
} as const;

describe('writing a csv as the options say', () => {
  /** What `apps/bench`'s ExcelJS 4.4.0 was given on 2026-12-22. */
  const book = (): Workbook => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A2').value = 'a,"b"';
    ws.getCell('B2').value = new Date(Date.UTC(2026, 10, 27, 1, 2, 3));
    ws.getCell('C2').value = {
      formula: 'B2',
      result: new Date(Date.UTC(2026, 0, 2)),
    };
    ws.getCell('E2').value = true;
    ws.getCell('B5').value = { text: 't', hyperlink: 'http://x.y/' };
    ws.getCell('A6').font = { bold: true };
    ws.mergeCells('C6:D6');
    return wb;
  };
  const write = async (options: object): Promise<string> =>
    text(await book().csv.writeBuffer(options));

  it('spells dates as `dateFormat` says, results too', async () => {
    const dateFormat = 'DD/MM/YYYY HH:mm:ss';
    const said = '27/11/2026 01:02:03,02/01/2026 00:00:00';
    expect(await write({ dateFormat })).toContain(said);
    expect(await write({ dateFormat, dateUTC: true })).toContain(said);
  });

  it("writes this machine's clock for `dateUTC: false`", async () => {
    const at = new Date(Date.UTC(2026, 10, 27, 1, 2, 3));
    const p = (n: number): string => String(n).padStart(2, '0');
    const day = `${at.getFullYear()}-${p(at.getMonth() + 1)}-${p(at.getDate())}`;
    const time = `${p(at.getHours())}:${p(at.getMinutes())}:03`;
    expect(await write({ dateUTC: false })).toContain(`,${day} ${time},`);
    expect(
      await write({ dateUTC: false, dateFormat: 'YYYY-MM-DDTHH:mm:ss' }),
    ).toContain(`,${day}T${time},`);
  });

  it('keeps the day only Excel has', async () => {
    // Serial 60: a JS `Date` has no 29 February 1900 and makes it 1 March.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.core.cell('A1').value = LEAP;
    ws.core.cell('B1').value = { kind: 'formula', formula: 'A1', result: LEAP };
    const say = async (options: object): Promise<string> =>
      text(await wb.csv.writeBuffer(options))
        .slice(1)
        .trimEnd();
    const both = '1900-02-29,1900-02-29';
    expect(await say({})).toBe(both);
    expect(await say({ dateFormat: 'YYYY-MM-DD' })).toBe(both);
    expect(await say({ dateUTC: false })).toBe(both);
    expect(await say({ dateUTC: false, dateFormat: 'YYYY-MM-DD' })).toBe(both);
    expect(await say({ map: (value: unknown) => value })).toBe(both);
    expect(
      await say({
        map: (value: { result?: unknown }) => value.result ?? value,
        dateFormat: 'YYYY-MM-DD',
      }),
    ).toBe(both);
    // Another date is what the map says it is.
    expect(await say({ map: () => new Date(Date.UTC(1900, 0, 2)) })).toBe(
      '1900-01-02,1900-01-02',
    );
  });

  it.each([NaN, Infinity, -Infinity])(
    'refuses %s from `map`, which no cell holds',
    async (value) => {
      await expect(write({ map: () => value })).rejects.toThrow(
        `gave ${value}, which no cell holds`,
      );
      await expect(
        write({ map: () => ({ formula: '1', result: value }) }),
      ).rejects.toThrow('no cell holds');
      const wb = new Workbook();
      await expect(wb.csv.read('a\n', { map: () => value })).rejects.toThrow();
      expect(wb.worksheets).toHaveLength(0);
    },
  );

  it('leaves out the rows with nothing in them', async () => {
    expect(await write({ includeEmptyRows: false })).toBe(
      '\uFEFF"a,""b""",2026-11-27 01:02:03,2026-01-02,,TRUE\r\n,http://x.y/\r\n,,,\r\n',
    );
    expect(await write({ includeEmptyRows: true })).toContain('\uFEFF\r\n"a');
  });

  it('asks `map` about each cell, and writes what it gives', async () => {
    const asked: unknown[] = [];
    const wb = book();
    const before = await wb.xlsx.writeBuffer();
    const out = await wb.csv.writeBuffer({
      map: (value, index) => {
        asked.push([index, value]);
        return value === null ? 'none' : value;
      },
    });
    // The cells ExcelJS asked about: no gap, and a merge's empty cells.
    expect(asked).toEqual([
      [0, 'a,"b"'],
      [1, new Date(Date.UTC(2026, 10, 27, 1, 2, 3))],
      [2, { formula: 'B2', result: new Date(Date.UTC(2026, 0, 2)) }],
      [4, true],
      [1, { text: 't', hyperlink: 'http://x.y/' }],
      [2, null],
      [3, null],
    ]);
    expect(text(out)).toBe(
      '\uFEFF\r\n"a,""b""",2026-11-27 01:02:03,2026-01-02,,TRUE\r\n\r\n\r\n,http://x.y/\r\n,,none,none\r\n',
    );
    expect(await wb.xlsx.writeBuffer()).toEqual(before);
  });

  it('writes a formula with no result as nothing, `map` or not', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = { formula: '1+1' };
    for (const options of [{}, { map: (value: unknown) => value }])
      expect(text(await wb.csv.writeBuffer(options))).toBe('\uFEFF\r\n');
  });

  it('takes the row end, the mark and the last row end', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').addRows([['a'], ['b']]);
    const say = async (formatterOptions: object): Promise<string> =>
      text(await wb.csv.writeBuffer({ formatterOptions }));
    expect(await say({ rowDelimiter: '\n', writeBOM: false })).toBe('a\nb\n');
    expect(
      await say({
        rowDelimiter: '\n',
        writeBOM: false,
        includeEndRowDelimiter: false,
      }),
    ).toBe('a\nb');
    expect(await say({ includeEndRowDelimiter: false })).toBe('\uFEFFa\r\nb');
    const none = new Workbook();
    none.addWorksheet('S');
    expect(
      text(
        await none.csv.writeBuffer({
          formatterOptions: { includeEndRowDelimiter: false },
        }),
      ),
    ).toBe('\uFEFF');
  });

  it('writes no quotes when told, and refuses a field that needs them', async () => {
    const formatterOptions = { delimiter: '\t', quote: false };
    expect(await write({ formatterOptions })).toContain('\na,"b"\t2026');
    await expect(write({ formatterOptions: { quote: false } })).rejects.toThrow(
      'row 2, field 1 cannot be written without quotes',
    );
  });
});

describe('writing a csv', () => {
  it('writes one sheet, the first unless told otherwise', async () => {
    // ExcelJS writes a single sheet too: the first, or the one
    // `sheetName` or `sheetId` names (measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    wb.addWorksheet('One').addRow(['a', 1]);
    wb.addWorksheet('Two').addRow(['b', 2]);
    expect(text(await wb.csv.writeBuffer())).toBe('\uFEFFa,1\r\n');
    expect(text(await wb.csv.writeBuffer({ sheetName: 'Two' }))).toBe(
      '\uFEFFb,2\r\n',
    );
    expect(text(await wb.csv.writeBuffer({ sheetId: 2 }))).toBe(
      '\uFEFFb,2\r\n',
    );
  });

  it('writes nothing for a workbook with no sheets', async () => {
    // What ExcelJS gives, to the byte (measured 4.4.0, 2026-11-27).
    expect(await new Workbook().csv.writeBuffer()).toEqual(Buffer.alloc(0));
  });

  it('writes the rows as Excel reads them back', async () => {
    // ExcelJS writes `\n`, no byte-order mark, and a date as an ISO
    // stamp with the writing machine's own offset
    // (`2026-11-27T00:00:00+09:00`, measured 4.4.0, 2026-11-27). compat
    // writes what the core does: `\r\n`, a mark, and a date spelled the
    // way Excel reads back as a date (apps/docs/migration.md).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'A2+1', result: 7 };
    ws.getCell('B1').value = new Date(Date.UTC(2026, 10, 27));
    ws.getCell('C1').value = { error: '#DIV/0!' };
    ws.getCell('D1').value = true;
    const bytes = await wb.csv.writeBuffer();
    expect([...bytes.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
    expect(text(bytes)).toBe('﻿7,2026-11-27,#DIV/0!,TRUE\r\n');
  });

  it('writes each row where it is', async () => {
    // ExcelJS eats one empty line at the top: a sheet holding only A3
    // came out as `\nthird` — two rows, not three — so a round trip
    // moves every row up one. A gap in the middle is right there
    // (`one\n\n\nfour` for A1 and A4, measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A3').value = 'third';
    expect(text(await wb.csv.writeBuffer())).toBe('\uFEFF\r\n\r\nthird\r\n');
  });

  it('goes out and comes back as it was', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.addRow(['한글', 'x,y', '007']);
    const read = new Workbook();
    const back = await read.csv.read(await wb.csv.writeBuffer());
    expect(back.getRow(1).values).toEqual([undefined, '한글', 'x,y', '007']);
  });

  it('writes a merged block in every cell it covers', async () => {
    // ExcelJS keeps a merged block's value on every cell of the block and
    // writes them all: `B1:C1` holding `Merged` came out as `,Merged,Merged`
    // and `B1:B3` as `,M\n,M\n,M` — the block ends the file, not the
    // stored cell (measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('B1').value = 'M';
    ws.mergeCells('B1:B3');
    expect(text(await wb.csv.writeBuffer())).toBe('\uFEFF,M\r\n,M\r\n,M\r\n');

    const empty = new Workbook();
    const sheet = empty.addWorksheet('S');
    sheet.getCell('A1').value = 'a';
    sheet.mergeCells('B1:C2');
    // A block holding nothing still has its cells: ExcelJS wrote `a,,`
    // and `,,` for this sheet.
    expect(text(await empty.csv.writeBuffer())).toBe('\uFEFFa,,\r\n,,\r\n');
  });

  it('writes a link as where it points', async () => {
    // A field holds one thing, and ExcelJS writes the address: the text
    // beside it is what a reader can see anyway, and the address is the
    // part no one could work back out (`https://example.com/item` and
    // `#Sheet2!A1`, measured 4.4.0, 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = {
      text: 'Open',
      hyperlink: 'https://example.com/item',
    };
    ws.getCell('B1').value = { text: 'go', hyperlink: '#Sheet2!A1' };
    expect(text(await wb.csv.writeBuffer())).toBe(
      '\uFEFFhttps://example.com/item,#Sheet2!A1\r\n',
    );
  });

  it('makes each row as wide as its own last field', async () => {
    // ExcelJS writes a row out to its own last cell, not to the sheet's
    // last column: `A1` and `C3` came out as `a\n\n,,c` (measured 4.4.0,
    // 2026-11-27). A sheet holding `A1` and `XFD1000` was 17,384 bytes
    // there; writing every row that wide was 16,385,005 here.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('C3').value = 'c';
    expect(text(await wb.csv.writeBuffer())).toBe('\uFEFFa\r\n\r\n,,c\r\n');

    const wide = new Workbook();
    const sheet = wide.addWorksheet('S');
    sheet.getCell('A1').value = 'a';
    sheet.getCell('XFD1000').value = 'z';
    // The mark, `\r` on every line and a last row end over ExcelJS's
    // 17,384 bytes — not a thousand rows of 16,384 fields.
    expect((await wide.csv.writeBuffer()).length).toBe(18_388);
  });

  it('writes nothing for a cell stored only for its style', async () => {
    // ExcelJS writes `a` alone for this sheet: a cell carrying a font and
    // no value widens no row and ends no file (measured 4.4.0,
    // 2026-11-27).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.getCell('C1').font = { bold: true };
    ws.getCell('A3').font = { bold: true };
    expect(text(await wb.csv.writeBuffer())).toBe('\uFEFFa\r\n');
  });

  it('writes a link on a cell that holds nothing else', async () => {
    // The core keeps a link beside the cell, so a cell holding nothing but
    // a link is on no row of its own — and compat still reads it as
    // `{text: '', hyperlink}`, so the address goes out. (ExcelJS cannot
    // make this cell: a link there is part of the value.)
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 'a';
    ws.core.cell('B1').hyperlink = 'https://example.com/x';
    // Through a file, which is where one of these comes from.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('S')!.getCell('B1').value).toEqual({
      text: '',
      hyperlink: 'https://example.com/x',
    });
    expect(text(await back.csv.writeBuffer())).toBe(
      '\uFEFFa,https://example.com/x\r\n',
    );
  });

  it('writes a link the range carries in every cell of the range', async () => {
    // A file may keep one link on a range rather than on each cell, and
    // `getCell` reads every cell of that range as carrying it.
    const wb = new Workbook();
    await wb.xlsx.load(
      await readFile(
        new URL(
          '../../../fixtures/xlsx/synthetic-ranges.xlsx',
          import.meta.url,
        ),
      ),
    );
    const ws = wb.worksheets[0]!;
    expect(ws.core.hyperlinks[0]).toEqual({
      ref: 'A1:C1',
      url: 'https://example.com',
    });
    const first = text(await wb.csv.writeBuffer()).split('\r\n')[0]!;
    expect(first.split(',').slice(0, 3)).toEqual([
      '\uFEFFhttps://example.com',
      'https://example.com',
      'https://example.com',
    ]);
  });

  it('writes a cached result and rich text as what they say', async () => {
    // Not a change of this round: a divergence the core already had, pinned
    // here. ExcelJS wrote `,,,[object Object]` for the first three of these
    // — a result of `0` or `false` is dropped and an error result is
    // stringified — and `{"richText":[{"text":"ri"},{"text":"ch"}]}` as a
    // JSON field for the fourth (measured 4.4.0, 2026-11-27). compat
    // writes what the cell says, which reads back as data.
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { formula: 'X', result: 0 };
    ws.getCell('B1').value = { formula: 'X', result: false };
    ws.getCell('C1').value = { formula: 'X', result: { error: '#N/A' } };
    ws.getCell('D1').value = { richText: [{ text: 'ri' }, { text: 'ch' }] };
    expect(text(await wb.csv.writeBuffer())).toBe(
      '\uFEFF0,FALSE,#N/A,rich\r\n',
    );
  });
});
