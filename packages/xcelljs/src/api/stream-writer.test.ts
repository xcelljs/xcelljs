import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { collectStream, utf8Decode } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { ZipReader } from '../zip';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

const date = {
  year: 2026,
  month: 11,
  day: 5,
  hour: 9,
  minute: 30,
  second: 0,
  millisecond: 0,
};

/** Runs `produce` while consuming the output, as callers must. */
async function stream(
  produce: (writer: WorkbookWriter) => Promise<void>,
  options?: ConstructorParameters<typeof WorkbookWriter>[0],
): Promise<Uint8Array> {
  const writer = new WorkbookWriter(options);
  const [bytes] = await Promise.all([
    collectStream(writer.readable),
    produce(writer),
  ]);
  return bytes;
}

async function sample(writer: WorkbookWriter): Promise<void> {
  const ws = writer.addSheet('Data');
  ws.column('A').width = 20;
  ws.column('C').style = { numberFormat: '0.00' };
  await ws.addRow([
    { value: 'name', style: { font: { bold: true } } },
    'qty',
    'price',
  ]);
  await ws.addRow(['apple', 3, 1.5], { height: 20 });
  await ws.addRow([
    { kind: 'richText', runs: [{ text: 'rich', font: { italic: true } }] },
    true,
    { kind: 'date', value: date },
    {
      kind: 'formula',
      formula: 'B2*C2',
      result: { kind: 'number', value: 4.5 },
    },
    { kind: 'error', code: '#N/A' },
  ]);
  await ws.addRow([undefined, 'gap'], { row: 10 });
  await ws.commit();
  const second = writer.addSheet('Second');
  await second.addRow(['only']);
  await writer.close();
}

describe('WorkbookWriter', () => {
  it('writes a valid package that the in-memory reader reads back', async () => {
    const bytes = await stream(sample);
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.check()).toEqual([]);
    const wb = await Workbook.read(bytes);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Second']);
    const ws = wb.sheet('Data')!;
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: 'name' });
    expect(ws.cell('A1').style.font.bold).toBe(true);
    expect(ws.cell('B2').value).toEqual({ kind: 'number', value: 3 });
    expect(ws.cell('C2').style.numberFormat).toBe('0.00'); // inherited from column C
    expect(ws.cell('A3').text).toBe('rich');
    expect(ws.cell('B3').value).toEqual({ kind: 'boolean', value: true });
    expect(ws.cell('C3').value).toEqual({ kind: 'date', value: date });
    expect(ws.cell('D3').formula).toBe('B2*C2');
    expect(ws.cell('E3').value).toEqual({ kind: 'error', code: '#N/A' });
    expect(ws.cell('B10').text).toBe('gap');
    expect(ws.row(2).height).toBe(20);
    expect(ws.column('A').width).toBe(20);
    expect(wb.sheet('Second')!.cell('A1').text).toBe('only');
  });

  it('sets a streamed column in characters, at the writer’s digit width', async () => {
    const bytes = await stream(async (writer) => {
      writer.digitWidth = 6;
      const ws = writer.addSheet('Data');
      ws.column('C').characters = 8;
      expect(ws.column('C').characters).toBe(8);
      await ws.addRow(['x']);
      await ws.commit();
      await writer.close();
    });
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[0]!.column('C').width).toBe(8.83203125);
  });

  it('writes inline strings, no dimension, and [Content_Types].xml last', async () => {
    const zip = await ZipReader.open(await stream(sample));
    const names = zip.entries.map((e) => e.name);
    expect(names.at(-1)).toBe('[Content_Types].xml');
    expect(names).not.toContain('xl/sharedStrings.xml');
    const sheet = utf8Decode(
      await zip.get('xl/worksheets/sheet1.xml')!.bytes(),
    );
    expect(sheet).toContain('<c r="B1" t="inlineStr"><is><t>qty</t></is></c>');
    expect(sheet).not.toContain('<dimension');
    expect(sheet).toContain(
      '<cols><col min="1" max="1" width="20" customWidth="1"/>',
    );
    // The workbook has a formula, so Excel recalculates on open.
    expect(utf8Decode(await zip.get('xl/workbook.xml')!.bytes())).toContain(
      'fullCalcOnLoad="1"',
    );
  });

  it('is deterministic', async () => {
    expect(await stream(sample)).toEqual(await stream(sample));
  });

  it('can use a shared string table', async () => {
    const bytes = await stream(
      async (writer) => {
        const ws = writer.addSheet('S');
        await ws.addRow(['a', 'b', 'a', 1]);
        await ws.addRow([
          {
            kind: 'formula',
            formula: '"x"',
            result: { kind: 'string', value: 'x' },
          },
        ]);
        await writer.close();
      },
      { sharedStrings: true },
    );
    const zip = await ZipReader.open(bytes);
    const sst = utf8Decode(await zip.get('xl/sharedStrings.xml')!.bytes());
    expect(sst).toContain('count="3" uniqueCount="2"');
    expect((await Workbook.read(bytes)).sheets[0]!.cell('C1').text).toBe('a');
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
  });

  it('writes the same cell markup as the in-memory writer', async () => {
    const rows: Parameters<
      ReturnType<WorkbookWriter['addSheet']>['addRow']
    >[0][] = [
      ['text', 1.25, false],
      [
        { kind: 'date', value: date },
        {
          kind: 'formula',
          formula: 'A1',
          result: { kind: 'number', value: 1 },
        },
      ],
    ];
    // Shared strings on both sides: a new in-memory workbook uses a table too.
    const streamed = await stream(
      async (writer) => {
        const ws = writer.addSheet('S');
        for (const row of rows) await ws.addRow(row);
        await writer.close();
      },
      { sharedStrings: true },
    );
    const memory = new Workbook();
    const ws = memory.addSheet('S');
    rows.forEach((row, r) =>
      row.forEach((value, c) => (ws.cell(r + 1, c + 1).value = value as never)),
    );
    const data = async (bytes: Uint8Array) => {
      const xml = utf8Decode(
        await (
          await ZipReader.open(bytes)
        )
          .get('xl/worksheets/sheet1.xml')!
          .bytes(),
      );
      return xml.slice(xml.indexOf('<sheetData>'), xml.indexOf('</sheetData>'));
    };
    expect(await data(streamed)).toBe(await data(await memory.write()));
  });
});

describe('WorkbookWriter names', () => {
  it('writes the names it was given, with their sheet and hiding', async () => {
    const bytes = await stream(async (writer) => {
      // A name may be given before the sheet it belongs to is there.
      writer.setName('later', 'Second!$A$1', { sheet: 'Second' });
      const ws = writer.addSheet('Data');
      await ws.addRow([1]);
      // The `=` Excel's box shows is not part of the formula.
      writer.setName('one', '=Data!$A$1');
      writer.setName('shy', '0.07', { hidden: true });
      // The same name at the same place is that name said again.
      writer.setName('ONE', 'Data!$A$1:$A$2');
      await ws.commit();
      const second = writer.addSheet('Second');
      await second.addRow(['only']);
      await writer.close();
    });
    expect((await Workbook.read(bytes)).names).toEqual([
      { name: 'later', formula: 'Second!$A$1', sheet: 'Second', hidden: false },
      {
        name: 'ONE',
        formula: 'Data!$A$1:$A$2',
        sheet: undefined,
        hidden: false,
      },
      { name: 'shy', formula: '0.07', sheet: undefined, hidden: true },
    ]);
  });

  it('refuses a name Excel would not take, and one of no sheet of its own', async () => {
    const writer = new WorkbookWriter();
    const kept = collectStream(writer.readable);
    const ws = writer.addSheet('Data');
    ws.addTable({
      name: 'Sales',
      ref: 'A1:A2',
      columns: [{ name: 'a' }],
    });
    expect(() => writer.setName('A1', 'Data!$A$1')).toThrow(
      /reads as a cell reference/,
    );
    expect(() => writer.setName('_xlnm.Print_Area', 'Data!$A$1')).toThrow(
      /_xlnm/,
    );
    expect(() => writer.setName('Sales', 'Data!$A$1')).toThrow(
      /is a table's name/,
    );
    expect(() => writer.setName('blank', '  ')).toThrow(/needs a formula/);
    expect(() => writer.setName('open', "'Data!$A$1")).toThrow(
      /unclosed quoted name/,
    );
    expect(() => writer.setName('bad', 'Data!$A$1\u0000')).toThrow(/U\+0000/);
    writer.setName('nowhere', 'Gone!$A$1', { sheet: 'Gone' });
    await ws.addRow([1]);
    await ws.commit();
    await expect(writer.close()).rejects.toThrow(
      /belongs to sheet "Gone", which the workbook has not got/,
    );
    await expect(kept).rejects.toThrow();
  });

  it('will not take a name once the workbook is written', async () => {
    let closed: WorkbookWriter | undefined;
    await stream(async (writer) => {
      const ws = writer.addSheet('Data');
      await ws.addRow([1]);
      await writer.close();
      closed = writer;
    });
    expect(() => closed!.setName('late', 'Data!$A$1')).toThrow(WriteError);
  });
});

describe('WorkbookWriter rules', () => {
  it('refuses rows out of order and keeps going after a rejected row', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow(['a'], { row: 5 });
      await expect(ws.addRow(['b'], { row: 5 })).rejects.toThrow(
        /rows must increase/,
      );
      await expect(ws.addRow(['b'], { row: 1.5 })).rejects.toThrow(WriteError);
      await expect(ws.addRow([Number.NaN])).rejects.toThrow(XcellError);
      await expect(ws.addRow(['x'], { height: -1 })).rejects.toThrow(
        /row height/,
      );
      await expect(ws.addRow(['x'], { outlineLevel: 8 })).rejects.toThrow(
        /outline level/,
      );
      await ws.addRow(['c']);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.cell('A5').text).toBe('a');
    expect(ws.cell('A6').text).toBe('c');
    expect(ws.row(6).height).toBeUndefined();
  });

  it('takes columns, defaults and outline levels only before the first row', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.defaultRowHeight = 18;
      ws.defaultColumnWidth = 12;
      ws.outlineLevelRow = 2;
      ws.rowDescent = 0.3;
      ws.rowPageBreaks = [2];
      await ws.addRow(['a'], {
        outlineLevel: 2,
        hidden: true,
        style: { font: { bold: true } },
      });
      expect(() => (ws.column('B').width = 5)).toThrow(/before the first row/);
      expect(() => (ws.defaultRowHeight = 20)).toThrow(/before the first row/);
      expect(() => (ws.rowDescent = 0.4)).toThrow(/before the first row/);
      // `<rowBreaks>` is written after the rows, so it may be said
      // until the sheet is committed.
      ws.rowPageBreaks = [2, 5];
      expect(() => (ws.rowDescent = -1)).toThrow(/invalid row descent/);
      expect(() => (ws.outlineLevelRow = 3)).toThrow(/before the first row/);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.defaultRowHeight).toBe(18);
    expect(ws.defaultColumnWidth).toBe(12);
    expect(ws.rowDescent).toBe(0.3);
    expect(ws.rowPageBreaks.map((brk) => brk.after)).toEqual([2, 5]);
    expect(ws.row(1)).toMatchObject({ outlineLevel: 2, hidden: true });
    expect(ws.row(1).style.font.bold).toBe(true);
  });

  it('validates sheets and enforces one open sheet', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('A');
      expect(() => writer.addSheet('B')).toThrow(/commit sheet "A"/);
      await ws.commit();
      await ws.commit(); // idempotent
      await expect(ws.addRow(['x'])).rejects.toThrow(/already committed/);
      expect(() => writer.addSheet('a')).toThrow(/already exists/);
      expect(() => writer.addSheet('bad/name')).toThrow(WriteError);
      writer.defaultFont = { name: 'Arial' };
      expect(writer.defaultFont.name).toBe('Arial');
      expect(writer.digitWidth).toBe(7);
      writer.digitWidth = 6;
      expect(writer.digitWidth).toBe(6);
      expect(() => (writer.digitWidth = 0)).toThrow(/digit width/);
      await writer.close(); // an empty committed sheet is fine
      await expect(writer.close()).rejects.toThrow(/closed/);
      expect(() => writer.addSheet('C')).toThrow(/closed/);
    });
    const empty = new WorkbookWriter();
    void collectStream(empty.readable).catch(() => undefined);
    await expect(empty.close()).rejects.toThrow(/at least one sheet/);
    await empty.abort();
  });

  it('commits the open sheet on close and supports letters for columns', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      expect(() => ws.column('1A')).toThrow(/invalid column/);
      ws.column(2).width = 9;
      await ws.addRow(['a']);
      await writer.close();
    });
    expect((await Workbook.read(bytes)).sheets[0]!.column('B').width).toBe(9);
  });
});

describe('WorkbookWriter streaming behaviour', () => {
  it('applies backpressure: rows stall while nobody reads the output', async () => {
    const writer = new WorkbookWriter();
    const ws = writer.addSheet('S');
    const row = ['x'.repeat(1000), 'y'.repeat(1000), 'z'.repeat(1000)];
    let written = 0;
    const stalled = await (async () => {
      for (let i = 0; i < 5000; i++) {
        const next = ws.addRow(row);
        const result = await Promise.race([
          next.then(() => 'ok'),
          new Promise((resolve) => setTimeout(() => resolve('stalled'), 50)),
        ]);
        if (result === 'stalled') return true;
        written++;
      }
      return false;
    })();
    expect(stalled).toBe(true);
    expect(written).toBeLessThan(5000);
    // Reading the output lets it finish.
    const done = collectStream(writer.readable);
    await ws.commit();
    await writer.close();
    expect((await done).byteLength).toBeGreaterThan(0);
  });

  it('wakes every row waiting on the output, not just the last', async () => {
    const writer = new WorkbookWriter();
    const ws = writer.addSheet('S');
    const big = 'x'.repeat(20_000);
    // Both rows fill the buffer and wait for the consumer; neither may
    // be left waiting once it takes them.
    const rows = [ws.addRow([big, big]), ws.addRow([big, big])];
    const settled = await Promise.race([
      Promise.all(rows).then(() => 'both'),
      new Promise((resolve) => setTimeout(() => resolve('stalled'), 50)),
    ]);
    expect(settled).toBe('stalled');
    const done = collectStream(writer.readable);
    await Promise.all(rows);
    await ws.commit();
    await writer.close();
    const wb = await Workbook.read(await done);
    expect(wb.sheets[0]!.cell('A2').text).toBe(big);
  });

  it('lets go of a row still waiting when the sheet is committed', async () => {
    const writer = new WorkbookWriter();
    const ws = writer.addSheet('S');
    const big = 'x'.repeat(20_000);
    // It waits for room; the commit writes the footer and closes the
    // entry, which pulls nothing more.
    const row = ws.addRow([big, big]);
    const committing = ws.commit();
    const done = collectStream(writer.readable);
    await committing;
    await writer.close();
    expect(
      await Promise.race([
        row.then(() => 'settled'),
        new Promise((resolve) => setTimeout(() => resolve('waiting'), 100)),
      ]),
    ).toBe('settled');
    const wb = await Workbook.read(await done);
    expect(wb.sheets[0]!.cell('A1').text).toBe(big);
  });

  it('aborts so the consumer sees an error, not a truncated file', async () => {
    const writer = new WorkbookWriter();
    const output = collectStream(writer.readable);
    const ws = writer.addSheet('S');
    await ws.addRow(['a']);
    await writer.abort(new Error('stop'));
    await expect(output).rejects.toThrow('stop');
    await expect(ws.addRow(['b'])).rejects.toThrow(/failed and was aborted/);
    await writer.abort(); // no-op
  });

  it('aborts when the output fails mid-sheet', async () => {
    const writer = new WorkbookWriter();
    const reader = writer.readable.getReader();
    const ws = writer.addSheet('S');
    await ws.addRow(['a']);
    await reader.cancel(new Error('disk full'));
    const big = ['x'.repeat(30_000)];
    await expect(
      (async () => {
        for (let i = 0; i < 100; i++) await ws.addRow(big);
        await ws.commit();
      })(),
    ).rejects.toThrow();
    // The writer is now aborted for good.
    await expect(writer.close()).rejects.toThrow(/failed and was aborted/);
  });
});

describe('WorkbookWriter whose reader has gone', () => {
  // A row this short would wait for more before anything is sent, so every
  // call used to go through until the close.
  const gone = async (reason?: Error) => {
    const writer = new WorkbookWriter();
    const ws = writer.addSheet('S');
    await ws.addRow(['a']);
    await writer.readable.cancel(reason);
    return { writer, ws };
  };

  it('refuses the next call that writes, saying why', async () => {
    const calls: ((made: Awaited<ReturnType<typeof gone>>) => Promise<void>)[] =
      [
        ({ ws }) => ws.addRow(['b']),
        ({ ws }) => ws.commit(),
        ({ writer }) => writer.close(),
      ];
    for (const call of calls) {
      const made = await gone(new Error('disk full'));
      await expect(call(made)).rejects.toThrow('disk full');
      // And the writer is done for from then on.
      await expect(made.ws.addRow(['c'])).rejects.toThrow(
        /failed and was aborted/,
      );
    }
  });

  it('refuses it while the reader is still leaving', async () => {
    // `cancel()` was called and not waited for: a short row used to be
    // taken in that gap, where a commit was refused.
    const reason = new Error('disk full');
    for (const call of ['addRow', 'commit', 'close'] as const) {
      const writer = new WorkbookWriter();
      const ws = writer.addSheet('S');
      await ws.addRow(['a']);
      const cancelling = writer.readable.cancel(reason);
      const calling =
        call === 'addRow'
          ? ws.addRow(['b'])
          : call === 'commit'
            ? ws.commit()
            : writer.close();
      await expect(calling, call).rejects.toBe(reason);
      await cancelling;
    }
  });

  it('wakes a row that was waiting for room', async () => {
    const writer = new WorkbookWriter();
    const ws = writer.addSheet('S');
    // Nothing reads, so one of these waits; the reader then leaves.
    const adding = (async () => {
      for (let i = 0; i < 100; i++) await ws.addRow(['x'.repeat(32_000)]);
    })();
    const refused = expect(adding).rejects.toThrow('disk full');
    await new Promise((resolve) => setTimeout(resolve, 20));
    await writer.readable.cancel(new Error('disk full'));
    await refused;
    await expect(writer.close()).rejects.toThrow(/failed and was aborted/);
  });

  it('says so where the reader gave no reason', async () => {
    const { ws } = await gone();
    await expect(ws.addRow(['b'])).rejects.toThrow(
      'the workbook stream was cancelled by its reader',
    );
  });
});

describe('WorkbookWriter dates', () => {
  it('takes the format of a date that has none', async () => {
    const formats: (string | undefined)[] = [];
    for (const id of [undefined, 14]) {
      const bytes = await stream(async (writer) => {
        if (id !== undefined) writer.dateTimeFormat = id;
        await writer.addSheet('S').addRow([{ kind: 'date', value: date }]);
        await writer.close();
      });
      const wb = await Workbook.read(bytes);
      formats.push(wb.sheet('S')!.cell('A1').style.numberFormat);
    }
    expect(formats).toEqual(['m/d/yy h:mm', 'mm-dd-yy']);
  });
});

describe('WorkbookWriter details', () => {
  it('reuses one interned style for a style object used on many rows', async () => {
    const bold = { font: { bold: true } };
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.outlineLevelRow = 1;
      ws.outlineLevelRow = 0; // back to none
      for (let i = 0; i < 3; i++)
        await ws.addRow([{ value: i, style: bold }, { style: bold }]);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.cell('A1').style.font.bold).toBe(true);
    expect(ws.cell('B3').value).toEqual({ kind: 'empty' });
    expect(ws.cell('B3').style.font.bold).toBe(true);
    const zip = await ZipReader.open(bytes);
    expect(utf8Decode(await zip.get('xl/styles.xml')!.bytes())).toContain(
      '<cellXfs count="2">',
    );
    expect(
      utf8Decode(await zip.get('xl/worksheets/sheet1.xml')!.bytes()),
    ).not.toContain('outlineLevelRow');
  });
});

describe('WorkbookWriter validation shared with the in-memory writer', () => {
  it('leaves the shared string table intact after a rejected string', async () => {
    const bytes = await stream(
      async (writer) => {
        const ws = writer.addSheet('S');
        await expect(ws.addRow(['\ud800'])).rejects.toThrow(XcellError);
        await ws.addRow(['good']);
        await writer.close();
      },
      { sharedStrings: true },
    );
    expect((await Workbook.read(bytes)).sheets[0]!.cell('A1').text).toBe(
      'good',
    );
  });

  it('refuses cells edited through a column handle', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      expect(() => ws.column('A').cell(2)).toThrow(/through addRow only/);
      await ws.addRow(['a']);
      await writer.close();
    });
  });

  it('checks array formula ranges and column limits', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await expect(
        ws.addRow([{ kind: 'formula', formula: '1', array: { ref: 'bad' } }]),
      ).rejects.toThrow('invalid array formula range: bad');
      await expect(
        ws.addRow([...Array<number>(16_384).fill(1), 1]),
      ).rejects.toThrow(/column out of range/);
      await ws.addRow([
        { kind: 'formula', formula: '1', array: { ref: 'A1' } },
      ]);
      await writer.close();
    });
    expect((await Workbook.read(bytes)).sheets[0]!.cell('A1').formula).toBe(
      '1',
    );
  });

  it('writes consecutive grouped rows under the declared outline level', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.outlineLevelRow = 2;
      await ws.addRow(['a'], { outlineLevel: 1 });
      await ws.addRow(['b'], { outlineLevel: 1 });
      await ws.addRow(['c'], { outlineLevel: 2 });
      await writer.close();
    });
    const zip = await ZipReader.open(bytes);
    expect(
      utf8Decode(await zip.get('xl/worksheets/sheet1.xml')!.bytes()),
    ).toContain('outlineLevelRow="2"');
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect([1, 2, 3].map((r) => ws.row(r).outlineLevel)).toEqual([1, 1, 2]);
  });

  it('writes rich text as it was when its row was added', async () => {
    const runs = [{ text: 'before', font: { italic: true } }];
    const bytes = await stream(
      async (writer) => {
        const ws = writer.addSheet('S');
        await ws.addRow([{ kind: 'richText', runs }]);
        await ws.commit();
        runs[0]!.text = 'after';
        await writer.addSheet('T').addRow([{ kind: 'richText', runs }]);
        await writer.close();
      },
      { sharedStrings: true },
    );
    const wb = await Workbook.read(bytes);
    expect(wb.sheet('S')!.cell('A1').text).toBe('before');
    expect(wb.sheet('T')!.cell('A1').text).toBe('after');
  });

  it('sees changes to a reused style object', async () => {
    const style = { font: { bold: true } };
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      await ws.addRow([{ value: 'a', style }]);
      style.font.bold = false;
      await ws.addRow([{ value: 'b', style }]);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.cell('A1').style.font.bold).toBe(true);
    expect(ws.cell('A2').style.font.bold).toBeUndefined();
  });

  it('tells a field removed with undefined from a field left out', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.column('A').style = { font: { bold: true }, numberFormat: '0.0' };
      await ws.addRow([{ value: 1, style: { font: {} } }]);
      await ws.addRow([{ value: 2, style: { font: { bold: undefined } } }]);
      await expect(
        ws.addRow([{ value: 4, style: { font: { bold: null } } } as never]),
      ).rejects.toThrow(/font.bold/);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.cell('A1').style.font.bold).toBe(true);
    expect(ws.cell('A2').style.font.bold).toBeUndefined();
    expect(ws.cell('A2').style.numberFormat).toBe('0.0');
  });
});

describe('WorkbookWriter merges', () => {
  it('takes merges until the sheet is committed', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.merge('A1:B1'); // before any row
      await ws.addRow(['title']);
      await ws.addRow(['a', 'b']);
      ws.merge('A3:B4'); // after rows: merges are written after them
      expect(() => ws.merge('B4:C5')).toThrow(/overlaps/);
      await ws.commit();
      expect(() => ws.merge('D1:E1')).toThrow(/already committed/);
      await writer.close();
      expect(() => ws.merge('D1:E1')).toThrow(/closed/);
    });
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.merges).toEqual(['A1:B1', 'A3:B4']);
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
  });
});

describe('WorkbookWriter sheet properties', () => {
  it('takes the tab colour and the group depths before the first row', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.tabColor = { rgb: 'FF00FF00' };
      ws.rowOutlineLevel = 2;
      ws.columnOutlineLevel = 1;
      await ws.addRow(['a']);
      expect(() => (ws.tabColor = undefined)).toThrow(/before the first row/);
      expect(() => (ws.rowOutlineLevel = 1)).toThrow(/before the first row/);
      expect(() => (ws.columnOutlineLevel = 1)).toThrow(/before the first row/);
      await ws.commit();
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheet('S')!;
    expect(ws.tabColor).toEqual({ rgb: 'FF00FF00' });
    expect(ws.rowOutlineLevel).toBe(2);
    expect(ws.columnOutlineLevel).toBe(1);
  });

  it('refuses a depth and a colour the file could not carry', async () => {
    await stream(async (writer) => {
      const ws = writer.addSheet('S');
      expect(() => (ws.rowOutlineLevel = 8)).toThrow(/outline level/);
      expect(() => (ws.columnOutlineLevel = 1.5)).toThrow(/outline level/);
      expect(() => (ws.tabColor = { rgb: 'nope' })).toThrow(/invalid color/);
      await ws.addRow(['a']);
      await ws.commit();
      await writer.close();
    });
  });
});

describe('WorkbookWriter sheet settings and hyperlinks', () => {
  it('takes panes and summaries before the first row, filters and links until commit', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      // Nothing frozen to unfreeze: nothing is written at all.
      ws.frozen = undefined;
      ws.frozen = { rows: 1 };
      ws.views = [
        { zoom: 150, pane: { frozen: true, y: 1, active: 'bottomLeft' } },
      ];
      ws.summaryRowsBelow = false;
      ws.summaryColumnsRight = false;
      await ws.addRow(['name', 'link']);
      expect(() => (ws.frozen = { rows: 2 })).toThrow(/frozen panes/);
      expect(() => (ws.views = [{}])).toThrow(/before the first row/);
      expect(() => (ws.summaryRowsBelow = true)).toThrow(
        /before the first row/,
      );
      await ws.addRow(['a', 'site']);
      ws.autoFilter = 'A1:B2';
      ws.hyperlink('B2', 'https://example.com/');
      ws.hyperlink('A2', { location: 'S!A1' });
      expect(() => ws.hyperlink('nope', 'x')).toThrow(/invalid cell address/);
      await ws.commit();
      expect(() => ws.hyperlink('A1', 'x')).toThrow(/already committed/);
      expect(() => (ws.autoFilter = 'A1:B1')).toThrow(/already committed/);
      const plain = writer.addSheet('Plain'); // no links: no relationships part
      await plain.addRow([1]);
      await writer.close();
    });
    const wb = await Workbook.read(bytes);
    const ws = wb.sheet('S')!;
    expect(ws.frozen).toEqual({ rows: 1, columns: 0 });
    expect(ws.views).toMatchObject([
      { zoom: 150, pane: { frozen: true, y: 1 } },
    ]);
    expect([ws.summaryRowsBelow, ws.summaryColumnsRight]).toEqual([
      false,
      false,
    ]);
    expect(ws.autoFilter).toBe('A1:B2');
    expect(ws.cell('B2').hyperlink).toEqual({ url: 'https://example.com/' });
    expect(ws.cell('A2').hyperlink).toEqual({ location: 'S!A1' });
    const zip = await ZipReader.open(bytes);
    expect(zip.get('xl/worksheets/_rels/sheet1.xml.rels')).toBeDefined();
    expect(zip.get('xl/worksheets/_rels/sheet2.xml.rels')).toBeUndefined();
    expect(utf8Decode(await zip.get('xl/workbook.xml')!.bytes())).toContain(
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S!$A$1:$B$2</definedName>',
    );
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
  });
});

describe('WorkbookWriter print settings', () => {
  it('writes page setup, print names and headers', async () => {
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('Report 1');
      ws.setPageSetup({ fitToPage: true, fitToHeight: 0 });
      await ws.addRow(['a']);
      expect(() => ws.setPageSetup({ fitToPage: false })).toThrow(
        /fit-to-page must be set before the first row/,
      );
      ws.setPageSetup({ fitToPage: true }); // already so: no change
      ws.setPageSetup({
        orientation: 'landscape',
        printArea: 'A1:C9',
        printTitles: { rows: '1' },
      });
      ws.autoFilter = 'A1:C9';
      ws.autoFilter = undefined;
      ws.setHeaderFooter({ oddFooter: '&P' });
      ws.protect({ autoFilter: true });
      await ws.commit();
      expect(() => ws.protect()).toThrow(/already committed/);
      expect(() => ws.setPageSetup({ scale: 50 })).toThrow(/already committed/);
      expect(() => ws.setHeaderFooter({})).toThrow(/already committed/);
      await writer.close();
    });
    const ws = (await Workbook.read(bytes)).sheet('Report 1')!;
    expect(ws.pageSetup).toMatchObject({
      orientation: 'landscape',
      fitToPage: true,
      fitToHeight: 0,
      printArea: 'A1:C9',
      printTitles: { rows: '1:1' },
    });
    expect(ws.autoFilter).toBeUndefined();
    expect(ws.headerFooter.oddFooter).toBe('&P');
    expect(ws.protection).toMatchObject({
      autoFilter: true,
      hasPassword: false,
    });
    const workbook = utf8Decode(
      await (await ZipReader.open(bytes)).get('xl/workbook.xml')!.bytes(),
    );
    expect(workbook).not.toContain('_FilterDatabase');
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
  });
});

describe('WorkbookWriter failures at commit', () => {
  it('aborts the output when the sheet footer cannot be written', async () => {
    const writer = new WorkbookWriter();
    const output = collectStream(writer.readable);
    const ws = writer.addSheet('S');
    await ws.addRow(['a']);
    (ws as unknown as { skeleton: () => never }).skeleton = () => {
      throw new Error('footer failed');
    };
    await expect(ws.commit()).rejects.toThrow('footer failed');
    await expect(output).rejects.toThrow('footer failed');
    expect(() => writer.addSheet('T')).toThrow(/failed and was aborted/);
  });
});

describe('WorkbookWriter hyperlinks at scale', () => {
  it('links every row quickly', async () => {
    const start = cpuMillis();
    const bytes = await stream(async (writer) => {
      const ws = writer.addSheet('S');
      ws.autoFilter = undefined; // nothing to remove
      for (let row = 1; row <= 20_000; row++) {
        await ws.addRow([`row ${row}`]);
        ws.hyperlink(`A${row}`, `https://example.com/${row}`);
      }
      await writer.close();
    });
    // CPU milliseconds (`cpuMillis`). A link looked up among the links
    // already written would make this quadratic in the row count.
    expect(cpuMillis() - start).toBeLessThan(5000);
    const ws = (await Workbook.read(bytes)).sheets[0]!;
    expect(ws.cell('A19999').hyperlink).toEqual({
      url: 'https://example.com/19999',
    });
  });

  it('writes what the workbook says about itself', async () => {
    const made = new Date(Date.UTC(2020, 0, 2, 3, 4, 5));
    const bytes = await stream(async (writer) => {
      writer.properties = {
        creator: 'Me',
        title: 'T',
        revision: '7',
        created: made,
      };
      expect(writer.properties).toEqual({
        creator: 'Me',
        title: 'T',
        revision: '7',
        created: made,
      });
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
    const wb = await Workbook.read(bytes);
    expect(wb.properties).toEqual({
      creator: 'Me',
      title: 'T',
      revision: '7',
      created: made,
    });
  });

  it('writes no properties part where it was told nothing', async () => {
    const bytes = await stream(async (writer) => {
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.check()).toEqual([]);
    // As `Workbook.write` does: the part is there only where the
    // workbook was told something about itself.
    expect(await pkg.has('/docProps/core.xml')).toBe(false);
    expect(await pkg.has('/docProps/app.xml')).toBe(false);
    expect((await Workbook.read(bytes)).properties).toEqual({});
  });

  it('writes the company and the manager in a part of their own', async () => {
    const bytes = await stream(async (writer) => {
      writer.properties = { company: 'Acme', manager: '홍길동', title: 'T' };
      expect(writer.properties).toEqual({
        company: 'Acme',
        manager: '홍길동',
        title: 'T',
      });
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.check()).toEqual([]);
    expect(await pkg.has('/docProps/app.xml')).toBe(true);
    const back = await Workbook.read(bytes);
    expect(back.properties).toMatchObject({
      company: 'Acme',
      manager: '홍길동',
      title: 'T',
    });
  });

  it('takes nothing more once the closing has begun', async () => {
    const writer = new WorkbookWriter();
    const chunks: Uint8Array[] = [];
    let release = (): void => {};
    const held = new Promise<void>((resolve) => {
      release = resolve;
    });
    let holding = false;
    // A reader that stops where the test tells it to, so the writer is
    // still handing the last parts over while the test says more.
    const reading = (async () => {
      const reader = writer.readable.getReader();
      for (;;) {
        const { done, value } = await reader.read();
        if (done) break;
        chunks.push(value);
        if (holding) await held;
      }
    })();
    writer.properties = { company: 'Old', title: 'T' };
    const sheet = writer.addSheet('S');
    await sheet.addRow([1]);
    await sheet.commit();
    holding = true;
    const closing = writer.close();
    // One turn is all it takes to reach the parts; the reader is not
    // letting go, so the closing cannot run past them.
    await new Promise((resolve) => setTimeout(resolve, 0));
    // The parts are made and going out: what is said now would not be
    // written, so it is turned down rather than taken.
    expect(() => {
      writer.properties = { company: 'New', manager: 'Kim' };
    }).toThrow(/is closing/);
    expect(() => {
      writer.views = [{ x: 0, y: 0, width: 100, height: 100 }];
    }).toThrow(/is closing/);
    expect(writer.properties).toEqual({ company: 'Old', title: 'T' });
    release();
    await closing;
    await reading;
    const bytes = new Uint8Array(
      chunks.reduce<number[]>((all, chunk) => [...all, ...chunk], []),
    );
    expect((await Workbook.read(bytes)).properties).toEqual({
      company: 'Old',
      title: 'T',
    });
  });

  it('takes nothing once the closing is asked for, open sheet or not', async () => {
    const writer = new WorkbookWriter();
    const collected = collectStream(writer.readable);
    writer.properties = { company: 'Old' };
    const sheet = writer.addSheet('S');
    await sheet.addRow([1]);
    // The sheet is still open, so the closing commits it first — but a
    // caller that does not wait for the closing is already out.
    const closing = writer.close();
    expect(() => {
      writer.properties = { company: 'New', manager: 'Kim' };
    }).toThrow(/is closing/);
    await expect(sheet.addRow([2])).rejects.toThrow(/is closing/);
    await closing;
    expect((await Workbook.read(await collected)).properties).toEqual({
      company: 'Old',
    });
  });

  it('starts no sheet once the closing is asked for', async () => {
    const writer = new WorkbookWriter();
    const collected = collectStream(writer.readable);
    const sheet = writer.addSheet('S');
    await sheet.addRow([1]);
    await sheet.commit();
    const closing = writer.close();
    // With no sheet open there is nothing for the closing to wait for.
    // A sheet started here was named in `workbook.xml`, its
    // relationships and its content types with no part of its own, and
    // the closing went on to say the file was finished (measured on
    // 79777fb); a row written into it broke the closing on the zip.
    expect(() => writer.addSheet('Other')).toThrow(/is closing/);
    expect(() => {
      writer.properties = { company: 'Late' };
    }).toThrow(/is closing/);
    await closing;
    const back = await Workbook.read(await collected);
    expect(back.sheets.map((s) => s.name)).toEqual(['S']);
    expect(back.properties).toEqual({});
  });

  it('asks a patch what it says once', async () => {
    const bytes = await stream(async (writer) => {
      writer.properties = { company: 'Old' };
      let reads = 0;
      writer.properties = {
        get company(): string | undefined {
          reads += 1;
          return reads === 1 ? 'New' : undefined;
        },
      };
      expect(reads).toBe(1);
      expect(writer.properties).toEqual({ company: 'New' });
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    // The reading and the file say what the patch said the once.
    expect((await Workbook.read(bytes)).properties).toEqual({
      company: 'New',
    });
  });

  it('writes no core part where only the company is said', async () => {
    const bytes = await stream(async (writer) => {
      writer.properties = { company: 'Acme' };
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.has('/docProps/core.xml')).toBe(false);
    expect(await pkg.has('/docProps/app.xml')).toBe(true);
  });

  it('keeps the parts it has when it is told something more', async () => {
    const bytes = await stream(async (writer) => {
      writer.properties = { title: 'T', company: 'Acme' };
      writer.properties = { creator: 'Me', manager: '홍길동' };
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
    // The second word goes into the parts the first made, not into new
    // ones that would lose it.
    expect((await Workbook.read(bytes)).properties).toMatchObject({
      title: 'T',
      creator: 'Me',
      company: 'Acme',
      manager: '홍길동',
    });
  });

  it('leaves both parts alone where one word is refused', async () => {
    await stream(async (writer) => {
      expect(() => {
        writer.properties = {
          company: 'Acme',
          created: new Date(Number.NaN),
        };
      }).toThrow(/created must be a valid Date/);
      // Read whole before either part is written, so nothing was said.
      expect(writer.properties).toEqual({});
      await writer.addSheet('S').addRow([1]);
      await writer.close();
    });
  });

  it('counts the windows it would open in when it turns one down', async () => {
    await stream(async (writer) => {
      writer.views = [
        { x: 0, y: 0, width: 100, height: 100 },
        { x: 0, y: 0, width: 100, height: 100 },
        { x: 0, y: 0, width: 100, height: 100 },
      ];
      const ws = writer.addSheet('S');
      ws.views = [{ workbookView: 2 }];
      await ws.addRow([1]);
      expect(() => {
        writer.views = [
          { x: 0, y: 0, width: 100, height: 100 },
          { x: 0, y: 0, width: 100, height: 100 },
        ];
      }).toThrow(/open in 2 windows/);
      await writer.close();
    });
  });

  it('keeps no window for a view it turned down', async () => {
    const bytes = await stream(async (writer) => {
      writer.views = [
        { x: 0, y: 0, width: 100, height: 100 },
        { x: 0, y: 0, width: 200, height: 200 },
      ];
      const ws = writer.addSheet('S');
      // A view the sheet cannot take names no window: it must not hold
      // open a window the workbook is then not allowed to close.
      expect(() => {
        ws.views = [{ workbookView: Number.NaN }];
      }).toThrow();
      expect(() => {
        ws.views = [{ workbookView: 5 }];
      }).toThrow();
      await ws.addRow([1]);
      writer.views = [{ x: 0, y: 0, width: 100, height: 100 }];
      await writer.close();
    });
    const wb = await Workbook.read(bytes);
    expect(wb.views).toHaveLength(1);
    expect(wb.sheets[0]!.views[0]?.workbookView ?? 0).toBe(0);
  });

  it('opens in the windows it is told, and keeps one a sheet names', async () => {
    const bytes = await stream(async (writer) => {
      writer.views = [
        { x: 10, y: 20, width: 1000, height: 2000, activeTab: 0 },
        { x: 30, y: 40, width: 500, height: 600 },
      ];
      expect(writer.views).toMatchObject([
        { x: 10, y: 20, width: 1000, height: 2000 },
        { x: 30, y: 40, width: 500, height: 600 },
      ]);
      const ws = writer.addSheet('S');
      ws.views = [{ workbookView: 1 }];
      await ws.addRow([1]);

      // The sheet is a view of the second window, so the workbook
      // cannot go back to opening in one.
      expect(() => {
        writer.views = [{ x: 0, y: 0, width: 100, height: 100 }];
      }).toThrow(/window 1/);
      await writer.close();
    });
    const wb = await Workbook.read(bytes);
    expect(wb.views).toMatchObject([
      { x: 10, y: 20, width: 1000, height: 2000 },
      { x: 30, y: 40, width: 500, height: 600 },
    ]);
    expect(wb.sheets[0]!.views[0]!.workbookView).toBe(1);
  });

  it('closes a window the sheet being written no longer names', async () => {
    const bytes = await stream(async (writer) => {
      writer.views = [
        { x: 0, y: 0, width: 100, height: 100 },
        { x: 0, y: 0, width: 200, height: 200 },
      ];
      const ws = writer.addSheet('S');
      ws.views = [{ workbookView: 1 }];
      // Written over before the first row: the second window is named
      // by nothing any more, so the workbook may close it.
      ws.views = [{ workbookView: 0 }];
      writer.views = [{ x: 0, y: 0, width: 100, height: 100 }];
      await ws.addRow([1]);
      await writer.close();
    });
    const wb = await Workbook.read(bytes);
    expect(wb.views).toHaveLength(1);
    expect(wb.sheets[0]!.views[0]?.workbookView ?? 0).toBe(0);
  });

  it('keeps a window the sheet it has written named', async () => {
    await stream(async (writer) => {
      writer.views = [
        { x: 0, y: 0, width: 100, height: 100 },
        { x: 0, y: 0, width: 200, height: 200 },
      ];
      const one = writer.addSheet('one');
      one.views = [{ workbookView: 1 }];
      await one.addRow([1]);
      await one.commit();
      const two = writer.addSheet('two');
      two.views = [{ workbookView: 0 }];
      await two.addRow([1]);
      // A sheet already written says what it was written with, whatever
      // the sheet being written now names.
      expect(() => {
        writer.views = [{ x: 0, y: 0, width: 100, height: 100 }];
      }).toThrow(/window 1/);
      await writer.close();
    });
  });
});

describe('a formula with a reference against #REF!', () => {
  it('is refused at the row, where nothing later can be', async () => {
    // Bytes leave sheet by sheet, so there is no moment before the
    // first one at which the whole workbook could be looked over.
    // Measured 2026-12-22: this wrote such a file without a word, and
    // Excel 16.118 then gave back the cached number instead of the
    // formula.
    const writer = new WorkbookWriter();
    const drain = (async () => {
      for await (const _piece of writer.readable);
    })().catch(() => undefined);
    const sheet = writer.addSheet('S');
    await expect(
      sheet.addRow([{ kind: 'formula', formula: '#REF!A1+1' }]),
    ).rejects.toThrow(WriteError);
    await expect(
      sheet.addRow([{ value: { kind: 'formula', formula: 'SUM(#REF!1:1)' } }]),
    ).rejects.toThrow('#REF!');
    // The error on its own is what a deleted sheet properly leaves,
    // and Excel kept that formula, so it goes through.
    await sheet.addRow([{ kind: 'formula', formula: '#REF!+1' }]);
    await sheet.commit();
    await writer.close();
    await drain;
  });
});

describe('a totals formula that keeps a reference against #REF!', () => {
  it('is refused where the table is given', async () => {
    // A totals formula is written from the table part, not from a row,
    // so it never passes the check a cell's formula gets. Measured
    // 2026-12-22: `#REF!A1+1` went into the totals row with nothing
    // said, and Excel answers such a cell with the cached number alone.
    await expect(
      stream(async (writer) => {
        const sheet = writer.addSheet('S');
        sheet.addTable({
          name: 'T',
          ref: 'A1:A3',
          totalsRow: true,
          columns: [{ name: 'a', totalsFormula: '#REF!A1+1' }],
        });
        await sheet.addRow(['a']);
        await sheet.addRow([1]);
        await sheet.commit();
        await writer.close();
      }),
    ).rejects.toThrow(WriteError);
  });

  it('leaves a totals formula with nothing against the error alone', async () => {
    const bytes = await stream(async (writer) => {
      const sheet = writer.addSheet('S');
      sheet.addTable({
        name: 'T',
        ref: 'A1:A3',
        totalsRow: true,
        columns: [{ name: 'a', totalsFormula: 'SUM(A2:A2)' }],
      });
      await sheet.addRow(['a']);
      await sheet.addRow([1]);
      await sheet.commit();
      await writer.close();
    });
    expect(bytes.length).toBeGreaterThan(0);
  });
});

describe('WorkbookWriter hidden sheets', () => {
  it('writes a sheet hidden, its tab picked nowhere', async () => {
    const writer = new WorkbookWriter();
    const bytes = collectStream(writer.readable);
    const lists = writer.addSheet('Lists', { state: 'hidden' });
    expect(lists.state).toBe('hidden');
    lists.views = [{ selected: true }];
    await lists.addRow([1]);
    await lists.commit();
    await expect(writer.close()).rejects.toThrow(/a sheet that is not hidden/);
    // Nothing was closed: the sheet that is shown may still be added.
    const data = writer.addSheet('Data');
    expect(data.state).toBe('visible');
    await data.commit();
    await writer.close();
    const back = await Workbook.read(await bytes);
    expect(back.sheets.map((sheet) => sheet.state)).toEqual([
      'hidden',
      'visible',
    ]);
    expect(back.sheets[0]!.views[0]!.selected).toBe(false);
    expect(back.views[0]!.activeTab).toBe(1);
  });

  it('refuses a word Excel has no meaning for, adding no sheet', () => {
    const writer = new WorkbookWriter();
    expect(() => writer.addSheet('S', { state: 'gone' as never })).toThrow(
      /not "gone"/,
    );
    expect(() => writer.addSheet('S')).not.toThrow();
  });
});
