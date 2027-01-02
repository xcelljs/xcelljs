import { describe, expect, it } from 'vitest';

import { partOf } from './testing/package';
import { Workbook } from './workbook';

describe('Workbook', () => {
  it('adds, names and finds sheets', () => {
    const wb = new Workbook();
    const first = wb.addWorksheet('First');
    const second = wb.addWorksheet();
    expect([first.name, second.name]).toEqual(['First', 'sheet2']);
    expect(wb.worksheets.map((s) => s.name)).toEqual(['First', 'sheet2']);
    expect(wb.getWorksheet('First')).toBe(first);
    expect(wb.getWorksheet()).toBe(first);
    expect(wb.getWorksheet('Nope')).toBeUndefined();
    // By id, not by position — the id is the file's own (ExcelJS README).
    expect(wb.getWorksheet(2)).toBe(second);
    expect(wb.getWorksheet(9)).toBeUndefined();
    const seen: [string, number][] = [];
    wb.eachSheet((sheet, id) => seen.push([sheet.name, id]));
    expect(seen).toEqual([
      ['First', 1],
      ['sheet2', 2],
    ]);
  });

  it('hands back the same sheet handle, so its column keys stay', () => {
    const wb = new Workbook();
    wb.addWorksheet('S').columns = [{ key: 'id' }];
    expect(wb.getWorksheet('S')?.getColumnKey('id')?.number).toBe(1);
  });

  it('writes a workbook and loads it back into the same instance', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('Data');
    ws.columns = [
      { header: 'Id', key: 'id', width: 10 },
      { header: 'Name', key: 'name' },
    ];
    ws.addRow({ id: 1, name: '한글' });
    const bytes = await wb.xlsx.writeBuffer();
    expect(bytes).toBeInstanceOf(Uint8Array);

    const read = new Workbook();
    expect(await read.xlsx.load(bytes)).toBe(read);
    const sheet = read.getWorksheet(1);
    expect(sheet?.name).toBe('Data');
    expect(sheet?.getRow(1).values).toEqual([undefined, 'Id', 'Name']);
    expect(sheet?.getRow(2).values).toEqual([undefined, 1, '한글']);
    expect(sheet?.getColumn(1).width).toBe(10);
    // The keys were ExcelJS's own building aid; the file does not hold them.
    expect(sheet?.getColumnKey('id')).toBeUndefined();
  });

  it('carries every value shape through the bytes', async () => {
    // Each expectation is what ExcelJS 4.4.0 read back from its own file
    // for the same value (2026-11-26).
    const date = new Date(Date.UTC(2026, 10, 26, 13, 45));
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = date;
    ws.getCell('A2').value = { formula: 'B1+1', result: 7 };
    ws.getCell('A3').value = {
      richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    };
    ws.getCell('A4').value = {
      text: 'site',
      hyperlink: 'https://example.com',
      tooltip: 'tip',
    };
    ws.getCell('A5').value = { error: '#N/A' };
    ws.getCell('A6').value = true;
    ws.getCell('A7').value = { text: 'here', hyperlink: 'S!D3' };

    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const back = read.getWorksheet('S')!;
    expect(back.getCell('A1').value).toEqual(date);
    expect(back.getCell('A2').value).toEqual({ formula: 'B1+1', result: 7 });
    expect(back.getCell('A3').value).toEqual({
      richText: [{ text: 'a', font: { bold: true } }, { text: 'b' }],
    });
    // ExcelJS 4.4.0 loses the tooltip here; compat keeps it.
    expect(back.getCell('A4').value).toEqual({
      text: 'site',
      hyperlink: 'https://example.com',
      tooltip: 'tip',
    });
    expect(back.getCell('A5').value).toEqual({ error: '#N/A' });
    expect(back.getCell('A6').value).toBe(true);
    expect(back.getCell('A7').value).toEqual({
      text: 'here',
      hyperlink: 'S!D3',
    });
  });

  it('loads an ArrayBuffer too, as a browser hands one over', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 'x';
    const bytes = await wb.xlsx.writeBuffer();
    const buffer = bytes.buffer.slice(
      bytes.byteOffset,
      bytes.byteOffset + bytes.byteLength,
    ) as ArrayBuffer;
    const read = new Workbook();
    await read.xlsx.load(buffer);
    expect(read.getWorksheet('S')?.getCell('A1').value).toBe('x');
  });

  it('gives the core workbook to code that wants the native API', () => {
    const wb = new Workbook();
    wb.addWorksheet('S');
    expect(wb.xcelljs.sheet('S')?.name).toBe('S');
  });

  it('takes a sheet out by id or by name, and lets one that is not there be', async () => {
    const wb = new Workbook();
    wb.addWorksheet('One').getCell('A1').value = 1;
    const gone = wb.addWorksheet('Gone');
    wb.addWorksheet('Three');
    // ExcelJS takes either and does nothing for one it has not got
    // (4.4.0 measured, 2026-12-01).
    wb.removeWorksheet(99);
    wb.removeWorksheet('Nope');
    wb.removeWorksheet();
    expect(wb.worksheets.map((s) => s.name)).toEqual(['Gone', 'Three']);
    wb.removeWorksheet(gone.id);
    expect(wb.worksheets.map((s) => s.name)).toEqual(['Three']);
    // A sheet takes itself out too, as ExcelJS's `destroy` does; one
    // that is gone has nothing left to take out, not even the sheet
    // that was given its id next.
    const four = wb.addWorksheet('Four');
    four.destroy();
    const five = wb.addWorksheet('Five');
    four.destroy();
    expect(wb.worksheets.map((s) => s.name)).toEqual(['Three', 'Five']);
    five.destroy();
    expect(wb.worksheets.map((s) => s.name)).toEqual(['Three']);
    // ExcelJS empties a workbook of every sheet; one with none is no
    // workbook (apps/docs/migration.md).
    expect(() => wb.removeWorksheet('Three')).toThrow(
      /a workbook needs at least one sheet/,
    );
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.worksheets.map((s) => s.name)).toEqual(['Three']);
  });

  it('takes a sheet out by which sheet it is', () => {
    const wb = new Workbook();
    const one = wb.addWorksheet('One');
    const two = wb.addWorksheet('Two');
    const other = new Workbook();
    const foreign = other.addWorksheet('Foreign');
    // ExcelJS reads the id off what it is handed, so this very call
    // takes `One` out of the first workbook (4.4.0 measured,
    // 2026-12-11): the sheet handed over is another workbook's, and
    // its id is 1. Here it is nothing to take out.
    wb.removeWorksheetEx(foreign);
    expect(wb.worksheets.map((s) => s.name)).toEqual(['One', 'Two']);
    expect(other.worksheets.map((s) => s.name)).toEqual(['Foreign']);
    // And a bare id is not a sheet, which ExcelJS takes as one.
    expect(() => wb.removeWorksheetEx({ id: 1 } as never)).toThrow(
      /takes the worksheet itself/,
    );
    expect(() => wb.removeWorksheetEx(undefined as never)).toThrow(
      /takes the worksheet itself/,
    );
    wb.removeWorksheetEx(two);
    expect(wb.worksheets.map((s) => s.name)).toEqual(['One']);
    // Taking out a sheet that is gone is nothing to do, as it is for
    // `destroy` and `removeWorksheet`.
    wb.removeWorksheetEx(two);
    expect(wb.worksheets.map((s) => s.name)).toEqual(['One']);
    expect(one.name).toBe('One');
  });

  it('says which id the next sheet gets', async () => {
    const wb = new Workbook();
    expect(wb.nextId).toBe(1);
    wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    wb.addWorksheet('C');
    expect(wb.nextId).toBe(4);
    wb.removeWorksheetEx(b);
    // ExcelJS would say 2 here and give the next sheet that id, since
    // it keeps its sheets in an array indexed by id (4.4.0 measured,
    // 2026-12-11). The core counts on past the highest, and this says
    // what this workbook really does.
    expect(wb.nextId).toBe(4);
    expect(wb.addWorksheet('D').id).toBe(4);
    expect(wb.nextId).toBe(5);
    // A file's own ids are the ones counted from.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.worksheets.map((s) => s.id)).toEqual([1, 3, 4]);
    expect(back.nextId).toBe(5);
  });

  it('leaves what pointed at a sheet it took out reading nothing', async () => {
    const wb = new Workbook();
    wb.addWorksheet('Data').getCell('A1').value = 1;
    const other = wb.addWorksheet('Other');
    other.getCell('A1').value = { formula: 'Data!A1+1', result: 2 };
    wb.definedNames.add('Data!$A$1', 'rate');
    wb.removeWorksheet('Data');
    // ExcelJS leaves both naming a sheet that is not there any more
    // (4.4.0 measured); Excel writes `#REF!`, and so does this.
    expect(other.getCell('A1').value).toEqual({
      formula: '#REF!+1',
      result: undefined,
    });
    // A name reading nothing is no range at all, so ExcelJS's list
    // leaves it out — reading the same file, ExcelJS gives `[]` too
    // (4.4.0 measured, 2026-12-01). The core still says it is there.
    expect(wb.definedNames.model).toEqual([]);
    expect(wb.xcelljs.names).toEqual([
      { name: 'rate', formula: '#REF!', sheet: undefined, hidden: false },
    ]);
    // The name stays in the file, saying what Excel writes there.
    const xml = partOf(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      'xl/workbook.xml',
    )!;
    expect(xml).toContain('<definedName name="rate">#REF!</definedName>');
  });
});

describe('the format of a date that has none', () => {
  it('is the day, with a time of day or without, as in ExcelJS', async () => {
    // ExcelJS 4.4.0 gives `mm-dd-yy` to both (2027-01-02).
    const formats = async (wb: Workbook) => {
      const ws = wb.addWorksheet('Dates');
      ws.addRow([new Date(Date.UTC(2024, 0, 15, 10, 30))]);
      ws.addRow([new Date(Date.UTC(2024, 0, 15))]);
      ws.getCell('B1').value = {
        formula: 'NOW()',
        result: new Date(Date.UTC(2024, 0, 15, 10, 30)),
      };
      ws.getCell('B2').value = new Date(Date.UTC(2024, 0, 15, 10, 30));
      ws.getCell('B2').numFmt = 'yyyy-mm-dd hh:mm';
      const back = new Workbook();
      await back.xlsx.load(await wb.xlsx.writeBuffer());
      return ['A1', 'A2', 'B1', 'B2'].map(
        (at) => back.getWorksheet('Dates')!.getCell(at).numFmt,
      );
    };
    const wanted = ['mm-dd-yy', 'mm-dd-yy', 'mm-dd-yy', 'yyyy-mm-dd hh:mm'];
    expect(await formats(new Workbook())).toEqual(wanted);
    // And in a workbook that was read.
    const first = new Workbook();
    first.addWorksheet('First');
    const read = new Workbook();
    await read.xlsx.load(await first.xlsx.writeBuffer());
    expect(await formats(read)).toEqual(wanted);
  });
});

describe('a sheet added with the colour of its tab', () => {
  it('takes it the way the first versions of ExcelJS did', () => {
    const wb = new Workbook();
    const added = [
      wb.addWorksheet('a', 'FFC00000' as never),
      wb.addWorksheet('b', { argb: 'FFC00000' } as never),
      wb.addWorksheet('c', { theme: 4 } as never),
      wb.addWorksheet('d', { indexed: 5 } as never),
      wb.addWorksheet('e', '' as never),
      wb.addWorksheet('f', null as never),
    ];
    expect(added.map((ws) => ws.properties.tabColor)).toEqual([
      { argb: 'FFC00000' },
      { argb: 'FFC00000' },
      { theme: 4 },
      { indexed: 5 },
      undefined,
      undefined,
    ]);
  });
});

describe('the windows a workbook opens in', () => {
  it('names none to begin with, and keeps what it is given', () => {
    const wb = new Workbook();
    wb.addWorksheet('A');
    wb.addWorksheet('B');
    // ExcelJS's own starts with none (measured 4.4.0, 2026-12-01).
    expect(wb.views).toEqual([]);
    wb.views = [{ activeTab: 1 }];
    // Given back as it was handed over, as ExcelJS gives it back.
    expect(wb.views).toEqual([{ activeTab: 1 }]);
    expect(wb.xcelljs.views[0]).toEqual(
      expect.objectContaining({
        x: 0,
        y: 0,
        width: 12000,
        height: 24000,
        activeTab: 1,
      }),
    );
  });

  it('refuses what is not a list of windows', () => {
    const wb = new Workbook();
    expect(() => (wb.views = 'wide' as never)).toThrow(
      /workbook views must be an array/,
    );
    expect(() => (wb.views = [{ height: -1 }])).toThrow(/height/);
    // Nothing of a turned-down list reaches the workbook.
    expect(wb.views).toEqual([]);
  });

  it('asks a window what it says once', () => {
    const wb = new Workbook();
    let reads = 0;
    wb.views = [
      {
        x: 0,
        y: 0,
        height: 100,
        get width() {
          reads += 1;
          return reads === 1 ? 200 : 300;
        },
      },
    ];
    expect(reads).toBe(1);
    // The reading and the file cannot disagree: both say what the
    // window said the one time it was asked.
    expect(wb.views).toEqual([{ x: 0, y: 0, width: 200, height: 100 }]);
    expect(wb.xcelljs.views[0]!.width).toBe(200);
  });

  it('gives back what a window says through its class', () => {
    class Window {
      x = 0;
      y = 0;
      height = 100;
      get width(): number {
        return 777;
      }
    }
    const wb = new Workbook();
    wb.views = [new Window()];
    // Read where the class says it, and given back plainly — the file
    // and the reading say the same thing.
    expect(wb.views).toEqual([{ x: 0, y: 0, width: 777, height: 100 }]);
    expect(wb.xcelljs.views[0]!.width).toBe(777);
  });

  it('still refuses by name what a window of its own says too much', () => {
    class Window {
      x = 0;
      get middle(): number {
        return 1;
      }
    }
    const wb = new Workbook();
    // What a class says of its own is not a key of the window, so a
    // window carrying one is taken, as the document sheet takes one.
    expect(() => (wb.views = [new Window()])).not.toThrow();
    expect(() => (wb.views = [{ x: 0, middle: 1 } as never])).toThrow(
      /`middle`/,
    );
  });

  it('takes the window’s own word over its class’s', () => {
    const said = {
      get width() {
        return 777;
      },
    };
    const view = Object.create(said) as Record<string, unknown>;
    Object.defineProperty(view, 'width', { value: 5, enumerable: true });
    const wb = new Workbook();
    wb.views = [view as never];
    // A key of the window's own is what the window says; the class's
    // getter of that name is not asked for a second answer.
    expect(wb.views).toEqual([{ width: 5 }]);
    expect(wb.xcelljs.views[0]!.width).toBe(5);
  });

  it('gives back what a window says through what it is made from', () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    const view = Object.create({ width: 777 }) as Record<string, unknown>;
    view['x'] = 0;
    wb.views = [view as never];
    // Said by what the window is made from, not by the window: ExcelJS
    // keeps the object, so it says 777 in both places, and so do we.
    expect(wb.views).toEqual([{ x: 0, width: 777 }]);
    expect(wb.xcelljs.views[0]!.width).toBe(777);
  });

  it('refuses by name what is not a window at all', () => {
    const wb = new Workbook();
    expect(() => (wb.views = [null as never])).toThrow(
      /a workbook view must be an object: view 0/,
    );
    expect(() => (wb.views = [{ x: 0 }, 'wide' as never])).toThrow(
      /a workbook view must be an object: view 1/,
    );
    expect(wb.views).toEqual([]);
  });

  it('leaves the workbook as it was where a window is turned down', () => {
    const wb = new Workbook();
    wb.views = [{ x: 10 }];
    expect(() => (wb.views = [{ x: 10 }, { height: -1 }])).toThrow(/height/);
    expect(wb.views).toEqual([{ x: 10 }]);
    expect(wb.xcelljs.views).toHaveLength(1);
  });
});

describe('windows changed through the core', () => {
  it('answers with what the core says, not with a stale copy', () => {
    const wb = new Workbook();
    wb.addWorksheet('a');
    wb.views = [{ x: 10 }];
    expect(wb.views).toEqual([{ x: 10 }]);
    // The core is the file: a window changed through it is the answer,
    // as it is for the properties.
    wb.xcelljs.views = [{ ...wb.xcelljs.views[0]!, x: 99 }];
    expect(wb.views).toEqual([
      { x: 99, y: 0, width: 12000, height: 24000, visibility: 'visible' },
    ]);
    // And taking the windows off through the core says so too.
    wb.xcelljs.views = [];
    expect(wb.views).toBeUndefined();
  });
});

describe('the pictures a workbook holds', () => {
  const PNG = Buffer.from([1, 2, 3]);

  it('says nothing until it is given a picture', () => {
    const wb = new Workbook();
    // ExcelJS starts with an empty array and pushes as it is given
    // pictures (4.4.0 measured, 2026-12-08).
    expect(wb.media).toEqual([]);
  });

  it('gives a picture it was handed back in the shape it came in', () => {
    const wb = new Workbook();
    const id = wb.addImage({ buffer: PNG, extension: 'png' });
    // ExcelJS keeps the object it was given with `type` added, so a
    // picture nobody read out of a file has no name and no index
    // (4.4.0 measured, 2026-12-08).
    expect(wb.media.map((image) => Object.keys(image))).toEqual([
      ['buffer', 'extension', 'type'],
    ]);
    expect(wb.media[0]).toEqual({
      buffer: PNG,
      extension: 'png',
      type: 'image',
    });
    // `getImage` hands back what the list holds, as it does there.
    expect(wb.getImage(id)).toEqual(wb.media[0]);
    // Base64 is read into bytes on the way in, so it comes back as a
    // buffer — ExcelJS keeps the `base64` it was given instead.
    const other = new Workbook();
    other.addImage({ base64: 'AQID', extension: 'png' });
    expect(other.media[0]).toEqual({
      buffer: PNG,
      extension: 'png',
      type: 'image',
    });
  });

  it('is a list to read, not one to push a picture onto', () => {
    const wb = new Workbook();
    wb.addImage({ buffer: PNG, extension: 'png' });
    const list = wb.media;
    expect(() =>
      (list as unknown as { push: (image: unknown) => void }).push({
        type: 'image',
      }),
    ).toThrow(TypeError);
    expect(() => {
      (wb.media[0] as unknown as { extension: string }).extension = 'gif';
    }).toThrow(TypeError);
    // ExcelJS's `media.push` is an `addImage` in disguise, so taking a
    // whole list says what to do instead of losing the pictures.
    expect(() => {
      (wb as { media: unknown }).media = [];
    }).toThrow(/`workbook.addImage`/);
    expect(wb.media).toHaveLength(1);
  });
});
