/**
 * Reading a workbook row by row, against what ExcelJS 4.4.0 reads from
 * the same file (measured 2026-11-30).
 */
import type { Row } from './row';
import type { HyperlinkReader, WorksheetReader } from './stream-reader';

import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { stream } from './stream';
import { cpuMillis } from './testing/cpu';
import { partOf, repack } from './testing/package';

/** A workbook whose only sheet holds the rows this markup gives. */
async function rows(body: string): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('Sales Q1');
  ws.getCell('A1').value = 1;
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  const part = 'xl/worksheets/sheet1.xml';
  const was = partOf(bytes, part)!;
  const made = was.replace(
    /<sheetData>.*<\/sheetData>/,
    `<sheetData>${body}</sheetData>`,
  );
  expect(made).not.toBe(was);
  return repack(bytes, { [part]: () => new TextEncoder().encode(made) });
}

/**
 * A value as a streaming read gives it: it has not seen the cells that read
 * a shared formula yet, and like ExcelJS's own says nothing of them.
 */
function own(value: unknown): unknown {
  const held = value as { shareType?: string } | null | undefined;
  if (held?.shareType !== 'shared') return value;
  const { shareType: _, ref: __, ...rest } = held as Record<string, unknown>;
  return rest;
}

/** Every row of every sheet, read as a file and read as a stream. */
async function both(
  bytes: Uint8Array,
): Promise<{ loaded: string[]; streamed: string[] }> {
  const say = (sheet: string, row: Row, values: unknown): string =>
    `${sheet} ${row.number} ${JSON.stringify(values)}`;
  const streamed: string[] = [];
  for await (const sheet of new stream.xlsx.WorkbookReader(bytes, {
    hyperlinks: 'cache',
  }))
    for await (const row of sheet)
      streamed.push(say(sheet.name, row, row.values));
  const loaded: string[] = [];
  const wb = new Workbook();
  await wb.xlsx.load(bytes);
  for (const sheet of wb.worksheets)
    sheet.eachRow((row) =>
      loaded.push(say(sheet.name, row, (row.values as unknown[]).map(own))),
    );
  return { loaded, streamed };
}

/** A workbook to read back, as bytes. */
async function written(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.columns = [
    { header: 'Id', key: 'id', width: 8 },
    { header: 'Name', key: 'name' },
    { header: 'When', key: 'when' },
  ];
  ws.getRow(1).font = { bold: true };
  ws.addRow({ id: 1, name: 'a', when: new Date(Date.UTC(2026, 0, 2)) });
  ws.addRow({ id: 2, name: 'b' });
  ws.getRow(3).height = 30;
  ws.getCell('B3').value = { text: 'site', hyperlink: 'https://example.com/' };
  ws.getCell('D3').value = { formula: 'SUM(A2:A3)', result: 3 };
  ws.getCell('A4').value = 'hidden and grouped';
  ws.getRow(4).hidden = true;
  ws.getRow(4).outlineLevel = 1;
  wb.addWorksheet('T').getCell('A1').value = 'other';
  // A sheet with nothing in it is read as a sheet with no rows.
  wb.addWorksheet('U');
  return new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
}

/** Every row of every sheet, as `[sheet, row number, values]`. */
async function readAll(
  bytes: Uint8Array,
  options?: ConstructorParameters<typeof stream.xlsx.WorkbookReader>[1],
): Promise<[string, number, unknown[]][]> {
  const seen: [string, number, unknown[]][] = [];
  for await (const sheet of new stream.xlsx.WorkbookReader(bytes, options))
    for await (const row of sheet)
      seen.push([sheet.name, row.number, row.values]);
  return seen;
}

describe('reading a workbook row by row', () => {
  it('gives every sheet and every row it holds', async () => {
    const bytes = await written();
    expect(await readAll(bytes)).toEqual([
      ['S', 1, [undefined, 'Id', 'Name', 'When']],
      ['S', 2, [undefined, 1, 'a', new Date(Date.UTC(2026, 0, 2))]],
      [
        'S',
        3,
        [undefined, 2, 'site', undefined, { formula: 'SUM(A2:A3)', result: 3 }],
      ],
      ['S', 4, [undefined, 'hidden and grouped']],
      ['T', 1, [undefined, 'other']],
    ]);
  });

  it('says the block of cells the sheet uses, once it is read', async () => {
    const bytes = await written();
    const seen: string[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes)) {
      // Before a row is read the sheet has not been looked at, and it
      // says the empty range — as ExcelJS does (4.4.0 measured,
      // 2026-12-01). Once a row has come it says what the file says.
      seen.push(`${sheet.name} ${String(sheet.dimensions)}`);
      let first = true;
      for await (const row of sheet) {
        if (!first) continue;
        first = false;
        seen.push(
          `${sheet.name} ${String(sheet.dimensions)} ${sheet.dimensions.count}`,
        );
        void row;
      }
      seen.push(`${sheet.name} end ${String(sheet.dimensions)}`);
    }
    expect(seen).toEqual([
      'S A1:A1',
      'S A1:D4 16',
      'S end A1:D4',
      'T A1:A1',
      'T A1:A1 1',
      'T end A1:A1',
      // A sheet with no row of its own is never looked at.
      'U A1:A1',
      'U end A1:A1',
    ]);

    // A file that does not say what its sheet uses says nothing here.
    const without = repack(bytes, {
      'xl/worksheets/sheet1.xml': (part) =>
        new TextEncoder().encode(
          new TextDecoder().decode(part).replace(/<dimension[^>]*\/>/, ''),
        ),
    });
    const quiet: string[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(without)) {
      for await (const row of sheet) void row;
      quiet.push(`${sheet.name} ${String(sheet.dimensions)}`);
    }
    expect(quiet[0]).toBe('S A1:A1');
  });

  it('says the columns the rows it has read reach, as ExcelJS does', async () => {
    const bytes = await written();
    const said: string[] = [];
    const say = (column: {
      number: number;
      letter: string;
      width?: number | undefined;
    }) => `${column.letter}${column.number}:${String(column.width)}`;
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes)) {
      // Nothing at all until a row has been read, and a column asked
      // for before that is a column all the same (4.4.0 measured,
      // 2026-12-01). Nothing is said of a column's width: ExcelJS reads
      // `<cols>` and then loses it (4.4.0 calls `Column.fromModel(cols)`
      // with one argument of the two it takes, so it reads `null`), and
      // the core's streaming read does not look at `<cols>` at all.
      said.push(`${sheet.name} ${sheet.columns === null ? 'null' : '?'}`);
      said.push(say(sheet.getColumn(1)));
      for await (const row of sheet) void row;
      said.push(`${sheet.name} ${(sheet.columns ?? []).map(say).join(',')}`);
      // Asking for a column the rows never reached makes it one, and
      // keeps it: where the file has a `<cols>`, ExcelJS throws away
      // every column asked for before the first row (the same
      // one-argument call), so the same read gives it 4 columns here
      // rather than 6 (4.4.0 measured, 2026-12-01).
      sheet.getColumn('F');
      said.push(`${sheet.name} ${sheet.columns?.length}`);
    }
    expect(said).toEqual([
      'S null',
      'A1:undefined',
      'S A1:undefined,B2:undefined,C3:undefined,D4:undefined',
      'S 6',
      'T null',
      'A1:undefined',
      'T A1:undefined',
      'T 6',
      'U null',
      'A1:undefined',
      // A sheet with no row of its own is never looked at, so it says
      // nothing at all — ExcelJS's reader does not even hand such a
      // sheet over (4.4.0 measured, 2026-12-01).
      'U ',
      'U undefined',
    ]);
  });

  it('lets a column of a streamed sheet go by a key', async () => {
    const bytes = await written();
    const said: string[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes)) {
      if (sheet.name !== 'S') continue;
      // A key may be given before the reading starts, as ExcelJS takes
      // it: `setColumnKey(key, column)` (4.4.0 measured, 2026-12-01).
      sheet.setColumnKey('name', sheet.getColumn(2));
      sheet.getColumn(4).key = 'when';
      for await (const row of sheet) void row;
      said.push(`${sheet.getColumnKey('name')?.number}`);
      // A key is a way of asking for the column, as it is in ExcelJS.
      said.push(sheet.getColumn('name').letter);
      const keyed: string[] = [];
      // In the order the keys were given, as `Object.keys` walks
      // ExcelJS's own bag of them.
      sheet.eachColumnKey((column, key) =>
        keyed.push(`${key}=${column.letter}`),
      );
      said.push(keyed.join(','));
      sheet.deleteColumnKey('name');
      said.push(`${sheet.getColumnKey('name')}`);
      // Nothing answers to the key any more, so it is read as a column
      // letter — which it is not. ExcelJS says `Out of bounds. Excel
      // supports columns from 1 to 16384` for the same read.
      expect(() => sheet.getColumn('name')).toThrow(/invalid column: name/);
      // The column no longer says the key either; ExcelJS leaves it
      // saying a key the sheet has forgotten (4.4.0 measured).
      said.push(`${sheet.getColumn(2).key}`);
    }
    expect(said).toEqual(['2', 'B', 'name=B,when=D', 'undefined', 'undefined']);
  });

  it('gives what a row and a sheet say of themselves', async () => {
    const bytes = await written();
    const reader = new stream.xlsx.WorkbookReader(bytes);
    const rows: [number, number | undefined, boolean, number][] = [];
    let names: [string, string, boolean] | undefined;
    const ids: [number, string][] = [];
    for await (const sheet of reader) {
      names ??= [sheet.name, sheet.state, sheet.workbook === reader];
      ids.push([sheet.id, sheet.name]);
      for await (const row of sheet) {
        // A row that is being read is not being written: committing one
        // does nothing, as it does on a workbook held in memory.
        await row.commit();
        // The sheet a row says it is of is the sheet being read, name
        // and all, not the one it is being held in.
        expect(row.worksheet.name).toBe(sheet.name);
        rows.push([row.number, row.height, row.hidden, row.outlineLevel]);
      }
    }
    expect(names).toEqual(['S', 'visible', true]);
    // The sheets come in tab order, each with the id the file gives it.
    expect(ids).toEqual([
      [1, 'S'],
      [2, 'T'],
      [3, 'U'],
    ]);
    expect(rows).toEqual([
      [1, undefined, false, 0],
      [2, undefined, false, 0],
      [3, 30, false, 0],
      [4, undefined, true, 1],
      [1, undefined, false, 0],
    ]);
    expect(names).toEqual(['S', 'visible', true]);
  });

  it('gives the formats and the links where it is told to', async () => {
    const bytes = await written();
    const read = async (
      options?: ConstructorParameters<typeof stream.xlsx.WorkbookReader>[1],
    ): Promise<{ bold: unknown; linked: unknown }> => {
      let bold: unknown;
      let linked: unknown;
      for await (const sheet of new stream.xlsx.WorkbookReader(
        bytes,
        options,
      )) {
        for await (const row of sheet) {
          if (row.number === 1) bold = row.getCell(1).font;
          if (row.number === 3) linked = row.getCell(2).value;
        }
        break;
      }
      return { bold, linked };
    };
    // ExcelJS leaves both out unless it is asked for them (4.4.0
    // measured) — though a date is still a date here, since the core
    // reads the formats to tell one (apps/docs/migration.md).
    expect(await read()).toEqual({ bold: undefined, linked: 'site' });
    expect(await read({ styles: 'cache', hyperlinks: 'cache' })).toEqual({
      bold: expect.objectContaining({ bold: true }),
      linked: { text: 'site', hyperlink: 'https://example.com/' },
    });
  });

  it('reads a gradient fill where it is asked for styles', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const fill = {
      type: 'gradient',
      gradient: 'path',
      center: { left: 0.2, top: 0.3, right: 0.8, bottom: 0.9 },
      stops: [
        { position: 0, color: { argb: 'FFFF0000' } },
        { position: 1, color: { argb: 'FF0000FF' } },
      ],
    } as const;
    ws.getCell('A1').value = 'x';
    ws.getCell('A1').fill = fill;
    const bytes = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    let read: unknown;
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes, {
      styles: 'cache',
    })) {
      for await (const row of sheet) read = row.getCell(1).fill;
      break;
    }
    expect(read).toEqual(fill);
  });

  it('reads nothing where it is told to read no sheets', async () => {
    expect(await readAll(await written(), { worksheets: 'ignore' })).toEqual(
      [],
    );
  });

  it('takes the bytes however they are given', async () => {
    const bytes = await written();
    const first = async (input: Parameters<typeof readOne>[0]) =>
      (await readOne(input))[0];
    const readOne = async (
      input: ConstructorParameters<typeof stream.xlsx.WorkbookReader>[0],
    ): Promise<unknown[]> => {
      for await (const sheet of new stream.xlsx.WorkbookReader(input))
        for await (const row of sheet) return row.values as unknown[];
      return [];
    };
    const held = [undefined, 'Id', 'Name', 'When'];
    expect(await readOne(bytes)).toEqual(held);
    expect(await readOne(bytes.slice().buffer)).toEqual(held);
    expect(await readOne(new Blob([bytes as BlobPart]))).toEqual(held);
    expect(
      await readOne(
        new ReadableStream<Uint8Array>({
          start(controller) {
            controller.enqueue(bytes);
            controller.close();
          },
        }),
      ),
    ).toEqual(held);
    // Anything handing over chunks, as a Node stream does.
    expect(
      await readOne({
        async *[Symbol.asyncIterator]() {
          yield bytes.subarray(0, 100);
          yield bytes.subarray(100);
        },
      }),
    ).toEqual(held);
    expect(await readOne([bytes.subarray(0, 50), bytes.subarray(50)])).toEqual(
      held,
    );
    void first;
  });

  it('reads the files of the corpus as loading them reads them', async () => {
    const { readdir, readFile } = await import('node:fs/promises');
    const dir = new URL('../../../fixtures/xlsx/', import.meta.url);
    const names = (await readdir(dir)).filter((name) =>
      /\.xlsx?m?$/.test(name),
    );
    expect(names.length).toBeGreaterThan(5);
    for (const name of names) {
      const bytes = new Uint8Array(await readFile(new URL(name, dir)));
      // Trailing nothing is nothing: a row stops where its last cell is.
      const say = (
        sheet: string,
        number: number,
        values: unknown[],
      ): string => {
        const held = [...values];
        const nothing = (value: unknown): boolean =>
          value === null || value === undefined;
        while (held.length > 0 && nothing(held[held.length - 1])) held.pop();
        return `${sheet} ${number} ${JSON.stringify(held)}`;
      };
      const streamed: string[] = [];
      for await (const sheet of new stream.xlsx.WorkbookReader(bytes, {
        styles: 'cache',
        hyperlinks: 'cache',
      }))
        for await (const row of sheet)
          streamed.push(say(sheet.name, row.number, row.values as unknown[]));
      const loaded: string[] = [];
      const wb = new Workbook();
      await wb.xlsx.load(bytes);
      for (const sheet of wb.worksheets)
        sheet.eachRow((row, number) => {
          // A merge is written after the rows, so a streaming read does
          // not know to spread the master's value over the cells it
          // covers (ExcelJS cannot either) — the rest must match.
          const values = (row.values as unknown[]).map((value, col) => {
            if (col === 0) return value;
            const cell = sheet.getCell(number, col);
            return cell.isMerged && cell.master !== cell ? null : own(value);
          });
          loaded.push(say(sheet.name, number, values));
        });
      expect([name, streamed]).toEqual([name, loaded]);
    }
  });

  it('tells the listeners as it reads, the way ExcelJS tells them', async () => {
    const bytes = await written();
    const said: string[] = [];
    const reader = new stream.xlsx.WorkbookReader(bytes);
    reader.on('worksheet', (sheet: WorksheetReader) => {
      said.push(`worksheet ${sheet.name} ${sheet.id} ${sheet.state}`);
      sheet.on('row', (row: Row) =>
        said.push(`row ${sheet.name} ${row.number}`),
      );
      sheet.once('finished', () => said.push(`sheet done ${sheet.name}`));
    });
    reader.on('end', () => said.push('end'));
    reader.on('finished', () => said.push('finished'));
    const reading = reader.read();
    expect(reading).toBeInstanceOf(Promise);
    await reading;
    // The events ExcelJS gives, in that order, apart from the `entry`
    // ones it gives for each part of the zip. ExcelJS says nothing of
    // a streamed sheet's `state` (`null`), and does not always get as
    // far as every sheet: reading this same file three times gave
    // `S, T, U` once, `Sheet1, Sheet2, Sheet3` once and `Sheet1` alone
    // once, since it puts a sheet in a temporary file when the names
    // have not been read yet (4.4.0 measured, 2026-12-01). compat
    // reads the workbook first, so it says the same thing every time.
    expect(said).toEqual([
      'worksheet S 1 visible',
      'row S 1',
      'row S 2',
      'row S 3',
      'row S 4',
      'sheet done S',
      'worksheet T 2 visible',
      'row T 1',
      'sheet done T',
      'worksheet U 3 visible',
      'sheet done U',
      'end',
      'finished',
    ]);
  });

  it('gives the rows and the sheets as events to walk over', async () => {
    const bytes = await written();
    const said: string[] = [];
    const reader = new stream.xlsx.WorkbookReader(bytes);
    for await (const event of reader.parse()) {
      said.push(`${event.eventType} ${event.value.name}`);
      // A sheet gives a **list** of events each time, as ExcelJS does;
      // compat holds one row, so each list holds one.
      for await (const rows of event.value.parse())
        said.push(
          rows.map((row) => `${row.eventType} ${row.value.number}`).join(','),
        );
    }
    expect(said.slice(0, 4)).toEqual([
      'worksheet S',
      'row 1',
      'row 2',
      'row 3',
    ]);
    // The bytes and the options may come with the call instead.
    const later = new stream.xlsx.WorkbookReader(new Uint8Array(0));
    const names: string[] = [];
    later.on('worksheet', (sheet: WorksheetReader) => names.push(sheet.name));
    await later.read(bytes, { worksheets: 'emit' });
    expect(names).toEqual(['S', 'T', 'U']);
    // Reading nothing at all reads no sheet, as the iterator does.
    const quiet = new stream.xlsx.WorkbookReader(bytes, {
      worksheets: 'ignore',
    });
    let count = 0;
    quiet.on('worksheet', () => count++);
    await quiet.read();
    expect(count).toBe(0);
  });

  it('reads what each call gives it', async () => {
    const first = await written();
    const second = await rows('<row r="1"><c r="A1"><v>7</v></c></row>');
    const reader = new stream.xlsx.WorkbookReader(first);
    const names: string[] = [];
    reader.on('worksheet', (sheet: WorksheetReader) => names.push(sheet.name));
    // Bytes given to a call are that call's only: the next read with
    // none of its own goes back to the ones the reader was made with,
    // as ExcelJS does (4.4.0 measured, 2026-12-01).
    await reader.read(second);
    expect(names).toEqual(['Sales Q1']);
    await reader.read();
    expect(names).toEqual(['Sales Q1', 'S', 'T', 'U']);
  });

  it('keeps the options a read started with while it runs', async () => {
    // Two reads of one reader at once keep the options they started
    // with: a read that begins in the middle of another, asking for
    // no styles, does not take the styles from the one running.
    const made = new Workbook();
    for (const name of ['One', 'Two']) {
      const sheet = made.addWorksheet(name);
      sheet.getCell('A1').value = name;
      sheet.getRow(1).font = { bold: true };
    }
    const both = new Uint8Array(
      (await made.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const styled = new stream.xlsx.WorkbookReader(both, { styles: 'cache' });
    const bold: (boolean | undefined)[] = [];
    for await (const { value: sheet } of styled.parse()) {
      for await (const batch of sheet.parse())
        for (const { value: row } of batch)
          bold.push(row.getCell(1).font?.bold);
      // A read of the same reader, asking for no styles at all.
      if (sheet.name === 'One') await styled.read(both, { styles: 'ignore' });
    }
    expect(bold).toEqual([true, true]);
  });

  it('tells the links and the parts of the file as events', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = { text: 'in', hyperlink: "#'T'!A1" };
    ws.getCell('A2').value = { text: 'out', hyperlink: 'https://a.example/' };
    wb.addWorksheet('T').getCell('A1').value = 1;
    const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
    const target = {
      type: 7,
      rId: 'rId1',
      target: 'https://a.example/',
      targetMode: 'External',
    };
    const options = { hyperlinks: 'emit', entries: 'emit' } as const;

    const told: unknown[] = [];
    const reader = new stream.xlsx.WorkbookReader(bytes, options);
    reader.on('entry', (entry) => told.push(entry));
    reader.on('worksheet', (sheet: WorksheetReader) => {
      sheet.on('row', (row: Row) => told.push(row.number));
      sheet.on('hyperlink', (link) => told.push(link));
    });
    reader.on('hyperlinks', (links: HyperlinkReader) => {
      expect(links.workbook).toBe(reader);
      links.on('hyperlink', (link: object) => told.push([links.id, link]));
      links.on('finished', () => told.push('read'));
      void links.read();
    });
    await reader.read();
    await new Promise((done) => setTimeout(done));
    expect(told.filter((one) => !Array.isArray(one) && one !== 'read')).toEqual(
      [
        { type: 'workbook' },
        { type: 'shared-strings' },
        { type: 'styles' },
        { type: 'worksheet', id: '1' },
        1,
        2,
        { ref: 'A1', rId: undefined },
        { ref: 'A2', rId: 'rId1' },
        { type: 'hyperlinks', id: '1' },
        { type: 'worksheet', id: '2' },
        1,
      ],
    );
    expect(told).toContainEqual([1, target]);
    expect(told).toContain('read');

    // One by one, with the links alone, and by the sheets alone.
    const kinds = async (more: object) => {
      const seen: string[] = [];
      const parsing = new stream.xlsx.WorkbookReader(bytes, more);
      for await (const { eventType, value } of parsing.parse())
        seen.push(`${eventType} ${value.id}`);
      return seen;
    };
    expect(await kinds({ hyperlinks: 'emit' })).toEqual([
      'worksheet 1',
      'hyperlinks 1',
      'worksheet 2',
    ]);
    expect(await kinds({ ...options, worksheets: 'ignore' })).toEqual([
      'hyperlinks 1',
    ]);
    const rows: unknown[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes, options))
      for await (const row of sheet) rows.push(row.getCell(1).value);
    // The cells are left without their links, as in ExcelJS.
    expect(rows).toEqual(['in', 'out', 1]);
  });

  it('tells what went wrong', async () => {
    const bytes = await written();
    // A sheet that cannot be read through says so on the sheet, and
    // the workbook hears it because nothing else is listening there.
    const torn = repack(bytes, {
      'xl/worksheets/sheet1.xml': () =>
        new TextEncoder().encode(
          '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
            '<sheetData><row r="1"><c r="A1"><v>1</v>',
        ),
    });
    const torn_said: string[] = [];
    const tearing = new stream.xlsx.WorkbookReader(torn);
    tearing.on('worksheet', (sheet: WorksheetReader) => {
      sheet.on('error', (error: Error) => torn_said.push(error.message));
    });
    tearing.on('error', (error: Error) =>
      torn_said.push(`workbook ${error.message}`),
    );
    await tearing.read();
    expect(torn_said.length).toBeGreaterThan(0);
    // What the read throws is told as `error`, and thrown where
    // nothing is listening for it — as Node's emitter throws it.
    const broken = new stream.xlsx.WorkbookReader(new Uint8Array([1, 2, 3]));
    let caught: unknown;
    broken.on('error', (error: Error) => (caught = error.message));
    await broken.read();
    expect(caught).toEqual(expect.any(String));
    await expect(
      new stream.xlsx.WorkbookReader(new Uint8Array([1, 2, 3])).read(),
    ).rejects.toThrow();
  });

  it('says so for a row the reading has passed', async () => {
    const bytes = await written();
    let first: Row | undefined;
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes))
      for await (const row of sheet) {
        first ??= row;
        if (row.number === 2) break;
      }
    // ExcelJS keeps every row it hands out; compat keeps the one being
    // read, so the one before says so rather than reading as empty.
    expect(() => first!.values).toThrow(/not here any more/);
  });
});

describe('what a streamed row holds that a row of its own does not', () => {
  it('keeps the cells an array formula spreads over', async () => {
    // The results of an array formula are cached in the cells it covers,
    // in its own row and in the rows below it. The core lets nothing be
    // written into a cell an array formula covers, so a buffer filled in
    // the order the file gives would turn its own file down.
    const bytes = await rows(
      '<row r="1"><c r="A1"><f t="array" ref="A1:B2">B4:B5*2</f><v>1</v></c>' +
        '<c r="B1"><v>2</v></c></row>' +
        '<row r="2"><c r="A2"><v>3</v></c><c r="B2"><v>4</v></c></row>',
    );
    const { loaded, streamed } = await both(bytes);
    expect(streamed).toEqual(loaded);
    expect(streamed[0]).toContain('"shareType":"array"');
    expect(streamed[1]).toBe('Sales Q1 2 [null,3,4]');
  });

  it('gives a cell that holds nothing but a link', async () => {
    // A link is the sheet's, not the cell's: a cell may hold a link and
    // no value at all, and one link may cover a whole range of them.
    const wb = new Workbook();
    const ws = wb.addWorksheet('Sales Q1');
    ws.getCell('A1').value = 'a';
    ws.getCell('B1').value = { text: 'x', hyperlink: 'https://one.example/' };
    ws.getCell('A2').value = 'b';
    ws.getCell('C2').value = { text: 'y', hyperlink: 'https://two.example/' };
    const part = 'xl/worksheets/sheet1.xml';
    const bytes = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        [part]: (held) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(held)
              // The cells keep their links and lose their values, and
              // one of the links comes to cover two cells.
              .replace(/<c r="B1".*?<\/c>/, '')
              .replace(/<c r="C2".*?<\/c>/, '')
              .replace('ref="C2"', 'ref="C2:D2"'),
          ),
      },
    );
    const linked: unknown[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes, {
      hyperlinks: 'cache',
    }))
      for await (const row of sheet)
        linked.push([row.getCell(2).value, row.getCell(4).value]);
    const held = (url: string) => ({ text: '', hyperlink: url });
    expect(linked).toEqual([
      [held('https://one.example/'), null],
      [null, held('https://two.example/')],
    ]);
    // A cell with nothing but a link is no more one of the row's values
    // than it is when the whole file is read.
    const { loaded, streamed } = await both(bytes);
    expect(streamed).toEqual(loaded);
  });

  it('reads a row that holds nothing but a shared formula', async () => {
    // Letting go of a row is what tells the sheet its cells have moved
    // on, and a row whose every cell is kept would leave it reading the
    // row before.
    const bytes = await rows(
      '<row r="1"><c r="C1"><f t="shared" ref="C1:C3" si="0">A1+1</f>' +
        '<v>1</v></c></row>' +
        '<row r="2"><c r="A2"><v>2</v></c>' +
        '<c r="C2"><f t="shared" si="0"/><v>3</v></c></row>' +
        '<row r="3"><c r="C3"><f t="shared" si="0"/><v>4</v></c></row>',
    );
    const { loaded, streamed } = await both(bytes);
    expect(streamed).toEqual(loaded);
    expect(streamed[1]).toBe(
      'Sales Q1 2 [null,2,null,{"sharedFormula":"C1","result":3}]',
    );
  });

  it('says what a shared formula reads where the cell is, row by row', async () => {
    const bytes = await rows(
      '<row r="1"><c r="C1"><f t="shared" ref="C1:C3" si="0">A1+1</f>' +
        '<v>1</v></c></row>' +
        '<row r="2"><c r="C2"><f t="shared" si="0"/><v>3</v></c></row>' +
        '<row r="3"><c r="C3"><f t="shared" si="0"/><v>4</v></c></row>',
    );
    // The cell holding the text is let go of with its row, so the sheet
    // is told where it was and what it said; otherwise the cells below
    // it read as nothing at all. ExcelJS reads these cells as
    // `{formula: '', result}` and its `cell.formula` is `undefined`
    // (4.4.0 measured, 2026-12-12), so this says more than it does.
    const seen: (string | undefined)[] = [];
    for await (const sheet of new stream.xlsx.WorkbookReader(bytes))
      for await (const row of sheet) seen.push(row.getCell(3).formula);
    expect(seen).toEqual(['A1+1', 'A2+1', 'A3+1']);
    // The same cells read from the whole file say the same.
    const wb = new Workbook();
    await wb.xlsx.load(bytes);
    const ws = wb.getWorksheet('Sales Q1')!;
    expect([1, 2, 3].map((row) => ws.getCell(row, 3).formula)).toEqual(seen);
  });

  it("lets go of a shared formula's own cell with its row", async () => {
    // The cell a group is written in terms of is handed over as the
    // formula it holds and let go of with its row; where it was is
    // remembered until the group's last row has been read, so a file of
    // groups is read in the time its rows take and no more.
    const filled = async (count: number): Promise<Uint8Array> => {
      const body: string[] = [];
      for (let row = 1; row <= count; row++) {
        const si = Math.floor((row - 1) / 2);
        const formula =
          row % 2 === 1
            ? `<f t="shared" ref="B${row}:B${row + 1}" si="${si}">A${row}+1</f>`
            : `<f t="shared" si="${si}"/>`;
        body.push(
          `<row r="${row}"><c r="A${row}"><v>${row}</v></c>` +
            `<c r="B${row}">${formula}<v>${row + 1}</v></c></row>`,
        );
      }
      return rows(body.join(''));
    };
    const read = async (bytes: Uint8Array): Promise<number> => {
      let seen = 0;
      for await (const sheet of new stream.xlsx.WorkbookReader(bytes))
        for await (const row of sheet) {
          void row.values;
          seen++;
        }
      return seen;
    };
    const small = await filled(1_024);
    const big = await filled(4_096);
    await read(small);
    const apart = cpuMillis();
    for (let time = 0; time < 4; time++) expect(await read(small)).toBe(1_024);
    const taken = cpuMillis() - apart;
    const together = cpuMillis();
    expect(await read(big)).toBe(4_096);
    // The same 4,096 rows either way, so the same work, give or take.
    // Keeping every group's cell to the end put the big file at about 3.6
    // times the four small ones (measured 2026-11-30: 1,402ms against four
    // times 98ms, now 111ms against four times 30ms), since every read of a
    // row walked the cells still held. One small file is too quick to
    // measure by: Windows counts CPU time in steps of about 16ms, and it
    // came to a single one.
    expect(cpuMillis() - together).toBeLessThan(taken * 2);
  });
});
