import type { CsvReadOptions, CsvWriteOptions } from '../csv';
import type { CellValue } from '../model/value';
import type { CsvStreamInput } from './csv-stream';

import { describe, expect, it } from 'vitest';

import { encodeCsv, readCsvRows, writeCsvBytes } from '../csv';
import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { CsvWriter, readCsvStream } from './csv-stream';
import { WorkbookReader } from './stream-reader';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

type Rows = (readonly CellValue[])[];

async function read(
  input: CsvStreamInput,
  options?: CsvReadOptions,
): Promise<Rows> {
  const rows: Rows = [];
  for await (const row of readCsvStream(input, options)) rows.push(row);
  return rows;
}

function whole(input: string | Uint8Array, options: CsvReadOptions = {}): Rows {
  const rows: Rows = [];
  readCsvRows(input, options, (row) => rows.push(row));
  return rows;
}

async function* each<T>(...chunks: T[]): AsyncGenerator<T> {
  yield* chunks;
}

const text = (rows: Rows) =>
  rows.map((row) => row.map((v) => ('value' in v ? v.value : null)));

const strings = (...values: string[]): CellValue[] =>
  values.map((value) => ({ kind: 'string', value }));

/** UTF-16BE, which xcelljs reads and does not write. */
function bigEndian(source: string): Uint8Array {
  const bytes = encodeCsv(source, 'utf-16le');
  for (let i = 0; i < bytes.length; i += 2)
    [bytes[i], bytes[i + 1]] = [bytes[i + 1]!, bytes[i]!];
  return bytes;
}

const CSV = '이름,값\r\n"가,""나""\r\n다",007\n\n😀,12\r,,\r\n갂힣,-3';

describe('readCsvStream', () => {
  const files: [string, Uint8Array, CsvReadOptions?][] = [
    ['UTF-8 with a mark', encodeCsv(CSV, 'utf-8')],
    ['UTF-8 without one', encodeCsv(CSV, 'utf-8', false)],
    ['UTF-16LE', encodeCsv(CSV.replaceAll(',', '\t'), 'utf-16le')],
    ['UTF-16BE', bigEndian(CSV.replaceAll(',', '\t'))],
    ['UTF-16LE, told', encodeCsv(CSV, 'utf-16le'), { delimiter: ',' }],
    [
      'CP949 with extension syllables',
      encodeCsv(CSV.replace('😀', '펲'), 'cp949'),
      { encoding: 'cp949' },
    ],
    ['a sep= line', encodeCsv('sep=;\r\n가;나\r\n', 'utf-8')],
    [
      'a delimiter of two units',
      encodeCsv('가😀나\n1😀2', 'utf-16le'),
      { delimiter: '😀' },
    ],
    ['text only', encodeCsv('1,2\n', 'utf-8'), { values: 'text' }],
    ['two bytes', utf8Encode('a\n')],
    ['a mark and nothing else', encodeCsv('', 'utf-8')],
    ['nothing', new Uint8Array(0)],
  ];

  it.each(files)(
    'gives the same rows wherever the file is cut: %s',
    async (_, bytes, options) => {
      const rows = whole(bytes, options);
      expect(await read(bytes, options)).toEqual(rows);
      expect(
        await read(each(...[...bytes].map((b) => Uint8Array.of(b))), options),
      ).toEqual(rows);
      for (let at = 0; at <= bytes.length; at++)
        expect(
          await read(each(bytes.slice(0, at), bytes.slice(at)), options),
          `cut at ${at}`,
        ).toEqual(rows);
    },
  );

  it('reads what the files above say', async () => {
    // The comparison above would hold for two readers wrong alike.
    const [, bytes, options] = files.find(([name]) => /CP949/u.test(name))!;
    expect(text(await read(bytes, options))).toEqual([
      ['이름', '값'],
      ['가,"나"\r\n다', '007'],
      [null],
      ['펲', 12],
      [null, null, null],
      ['갂힣', -3],
    ]);
  });

  it('takes text cut anywhere, a surrogate pair included', async () => {
    const rows = whole(CSV);
    expect(await read(CSV)).toEqual(rows);
    for (let at = 0; at <= CSV.length; at++)
      expect(await read(each(CSV.slice(0, at), CSV.slice(at)))).toEqual(rows);
    expect(await read('')).toEqual([]);
  });

  it('takes a file however it is handed over', async () => {
    const bytes = encodeCsv(CSV, 'utf-8');
    const rows = whole(bytes);
    const blob = new Blob([bytes as Uint8Array<ArrayBuffer>]);
    expect(await read(blob)).toEqual(rows);
    expect(await read(blob.stream())).toEqual(rows);
    expect(await read(new Uint8Array(bytes).buffer)).toEqual(rows);
  });

  it.each(['utf-8', 'cp949'])(
    'reads a buffer the source fills again: %s',
    async (encoding) => {
      // Three bytes at a time cut both the mark and a character in two.
      const bytes = encodeCsv('a가,나\n다,라\n', encoding);
      async function* reused(size: number) {
        const buffer = new Uint8Array(size);
        for (let at = 0; at < bytes.length; at += size) {
          const part = bytes.subarray(at, at + size);
          buffer.set(part);
          yield buffer.subarray(0, part.length);
          buffer.fill(0x2c);
        }
      }
      for (const size of [1, 2, 3])
        expect(text(await read(reused(size), { encoding }))).toEqual([
          ['a가', '나'],
          ['다', '라'],
        ]);
    },
  );

  it('hands rows over before the file has ended', async () => {
    let asked = 0;
    async function* source() {
      for (;;) {
        asked++;
        yield 'a,b\n';
      }
    }
    for await (const row of readCsvStream(source())) {
      expect(row).toEqual(strings('a', 'b'));
      break;
    }
    expect(asked).toBe(1);
  });

  it('hands over the rows of one large chunk a piece at a time', async () => {
    // The bad byte is past the first piece, so its rows are out by then.
    const bytes = utf8Encode('a,b\n'.repeat(40_000));
    bytes[159_998] = 0xff;
    let rows = 0;
    await expect(async () => {
      for await (const row of readCsvStream(bytes)) rows += row.length / 2;
    }).rejects.toThrow('this CSV is not UTF-8');
    expect(rows).toBeGreaterThan(16_000);
    expect(rows).toBeLessThan(40_000);
  });

  it('stops the source when the loop is left', async () => {
    let reason: unknown = 'not cancelled';
    const stream = new ReadableStream<string>({
      pull: (controller) => controller.enqueue('a\n'),
      cancel: (why) => {
        reason = why;
      },
    });
    for await (const _ of readCsvStream(stream)) break;
    expect(reason).toBeUndefined();
  });

  it('does not wait for the other branch of a tee', async () => {
    const [one] = new Blob(['a\nb\n']).stream().tee();
    for await (const _ of readCsvStream(one)) break;
  });

  it('passes on what broke the source', async () => {
    const stream = new ReadableStream<string>({
      pull: (controller) => controller.error(new Error('gone')),
    });
    await expect(read(stream)).rejects.toThrow('gone');
  });

  it('refuses options at the call, not at the first row', () => {
    expect(() => readCsvStream('a', { delimiter: ';;' })).toThrow(
      'a CSV delimiter is one character',
    );
    expect(() => readCsvStream('a', { encoding: 'klingon' })).toThrow(
      'this runtime cannot decode "klingon"',
    );
  });

  it('refuses chunks it cannot put together', async () => {
    await expect(read(each<string | Uint8Array>('a', Uint8Array.of(97))))
      .rejects // prettier-ignore
      .toThrow('not some of each');
    await expect(read(each(1) as never)).rejects.toThrow(
      'must hand over bytes or text',
    );
  });

  it('refuses a character the end of the file cuts off', async () => {
    const utf8 = utf8Encode('a,가').slice(0, -1);
    await expect(read(utf8)).rejects.toThrow('this CSV is not UTF-8');
    const cp949 = encodeCsv('a,가', 'cp949').slice(0, -1);
    await expect(read(cp949, { encoding: 'cp949' })).rejects.toThrow('CP949');
  });

  it('refuses 80 in CP949 wherever the file is cut', async () => {
    // Node's own decoder gives U+0080 for it, so a chunk with no extension
    // pair was read where the whole file was refused (2026-12-23).
    for (const bytes of [
      Uint8Array.of(0x80, 0x2c, 0x81, 0x41, 0x0a),
      Uint8Array.of(0x61, 0x2c, 0x80),
    ])
      for (let at = 0; at <= bytes.length; at++)
        await expect(
          read(each(bytes.slice(0, at), bytes.slice(at)), {
            encoding: 'cp949',
          }),
        ).rejects.toThrow(
          `these bytes are not CP949: 80 at byte ${bytes.indexOf(0x80)}`,
        );
  });

  it.each([
    ['n,e\nA,1\n"B,b@x\nC,c@x', 'row 3, field 1 of the CSV is never closed'],
    ['n,e\nA,1\n"B,b@x\n"C",c@x', 'row 3, field 1 of the CSV closes before'],
  ])(
    'gives the rows before a quote not closed, wherever the file is cut: %j',
    async (file, said) => {
      const reading = async (input: CsvStreamInput) => {
        const rows: Rows = [];
        const wait = (async () => {
          for await (const row of readCsvStream(input)) rows.push(row);
        })();
        await expect(wait).rejects.toThrow(said);
        return text(rows);
      };
      const before = [
        ['n', 'e'],
        ['A', 1],
      ];
      const bytes = utf8Encode(file);
      expect(await reading(file)).toEqual(before);
      expect(await reading(bytes)).toEqual(before);
      expect(await reading(each(...file))).toEqual(before);
      for (let at = 0; at <= bytes.length; at++)
        expect(
          await reading(each(bytes.slice(0, at), bytes.slice(at))),
        ).toEqual(before);
    },
  );

  it('gives the stream back when it is done with it', async () => {
    const ended = new Blob(['a\n']).stream();
    await read(ended);
    expect(ended.locked).toBe(false);
    const left = new Blob(['a\nb\n']).stream();
    for await (const _ of readCsvStream(left)) break;
    expect(left.locked).toBe(false);
    const broken = new ReadableStream<string>({
      pull: (controller) => controller.error(new Error('gone')),
    });
    await expect(read(broken)).rejects.toThrow('gone');
    expect(broken.locked).toBe(false);
  });

  it('keeps the options it was called with', async () => {
    const options = { delimiter: ';', values: 'text' as 'text' | 'typed' };
    const rows = readCsvStream('1;2\n', options);
    options.delimiter = ',';
    options.values = 'typed';
    expect((await rows.next()).value).toEqual(strings('1', '2'));
  });

  it('says where in the file bytes that are not CP949 are', async () => {
    // 81 41 is an extension pair, so the table reads the chunk it is in;
    // 81 20 is no pair at all.
    const chunks = each(
      utf8Encode('abcde'),
      Uint8Array.of(0x81, 0x41, 0x81, 0x20),
    );
    await expect(read(chunks, { encoding: 'cp949' })).rejects.toThrow(
      'these bytes are not CP949: 81 20 at byte 7',
    );
  });

  it('fills a sheet as reading the whole file does', async () => {
    const writer = new WorkbookWriter();
    const bytes = collectStream(writer.readable);
    const sheet = writer.addSheet('Sheet1');
    for await (const row of readCsvStream(CSV)) await sheet.addRow(row);
    await writer.close();
    const streamed = await Workbook.read(await bytes);
    const cells = (wb: Workbook) =>
      [...wb.sheets[0]!.cells()]
        .filter((cell) => cell.value.kind !== 'empty')
        .map((cell) => [cell.address, cell.value]);
    expect(cells(streamed)).toEqual(cells(Workbook.readCsv(CSV)));
  });
});

async function written(
  rows: Rows,
  options?: CsvWriteOptions,
): Promise<Uint8Array> {
  const writer = new CsvWriter(options);
  const bytes = collectStream(writer.readable);
  for (const row of rows) await writer.addRow(row);
  await writer.close();
  return bytes;
}

describe('CsvWriter', () => {
  it('refuses the row a guard makes too long, and goes on', async () => {
    const options = { escapeFormulas: true };
    const long = '\uFF0B' + 'a'.repeat(32_766);
    const wrong = 'row 1, field 2 is 32768 characters';
    const writer = new CsvWriter(options);
    const read = collectStream(writer.readable);
    await expect(writer.addRow(['a', long])).rejects.toThrow(wrong);
    await writer.addRow([long.slice(1)]);
    await writer.close();
    expect(Workbook.readCsv(await read).sheets[0]!.cell('A1').value).toEqual({
      kind: 'string',
      value: long.slice(1),
    });
    const sheet = new Workbook().addSheet('S');
    sheet.cell('B1').value = long;
    expect(() => sheet.toCsv(options)).toThrow(wrong);
  });

  it('writes text cut inside a character so that it reads back', async () => {
    const row = strings('a\uD83D', '\uDC00b', '😀');
    const back = [...strings('a\uFFFD', '\uFFFDb', '😀')];
    for (const encoding of ['utf-8', 'utf-16le'] as const) {
      const writer = new CsvWriter({ encoding });
      const read = collectStream(writer.readable);
      await writer.addRow(row);
      await writer.close();
      for (const bytes of [await read, writeCsvBytes([row], { encoding })]) {
        const sheet = Workbook.readCsv(bytes, { encoding }).sheets[0]!;
        expect([1, 2, 3].map((col) => sheet.cell(1, col).value)).toEqual(back);
      }
    }
  });

  it('writes text cut inside a character as toCsv does', async () => {
    const writer = new CsvWriter();
    const read = collectStream(writer.readable);
    await expect(
      writer.addRow([{ kind: 'string', value: 5 as never }]),
    ).rejects.toThrow('a string value needs text');
    await writer.addRow(['a\uD83D', { kind: 'string', value: '\uDC00b' }]);
    await writer.close();
    expect(utf8Decode(await read)).toContain('a\uFFFD,\uFFFDb');
  });

  const rows: Rows = [
    [...strings('이름', 'a,b', 'say "hi"', '=1+1'), { kind: 'empty' }],
    [],
    [
      { kind: 'number', value: -3 },
      { kind: 'boolean', value: true },
      { kind: 'formula', formula: 'A1', result: { kind: 'number', value: 7 } },
    ],
    strings('sep=;'),
  ];
  const options: CsvWriteOptions[] = [
    {},
    { bom: false },
    { encoding: 'utf-16le' },
    { encoding: 'cp949' },
    { delimiter: ';', newline: '\n' },
    { separatorLine: true },
    { escapeFormulas: true },
  ];

  it.each(options)(
    'writes the bytes the whole file is written as: %j',
    async (told) => {
      expect(await written(rows, told)).toEqual(writeCsvBytes(rows, told));
      expect(await written([], told)).toEqual(writeCsvBytes([], told));
      // The first line is the one that has to be quoted.
      const first = [strings('sep=;'), ...rows];
      expect(await written(first, told)).toEqual(writeCsvBytes(first, told));
    },
  );

  it('takes plain values', async () => {
    const writer = new CsvWriter({ bom: false });
    const bytes = collectStream(writer.readable);
    await writer.addRow(['a', 1.5, true, null, undefined, 'b']);
    await writer.close();
    expect(utf8Decode(await bytes)).toBe('a,1.5,TRUE,,,b\r\n');
  });

  it('keeps the order of rows nobody waited for', async () => {
    const many = Array.from({ length: 30_000 }, (_, i) =>
      strings(`row ${i}`, 'something'),
    );
    const writer = new CsvWriter();
    const bytes = collectStream(writer.readable);
    const adding = many.map((row) => writer.addRow(row));
    const closing = writer.close();
    await expect(writer.addRow(['late'])).rejects.toThrow('is closing');
    await Promise.all([...adding, closing]);
    expect(await bytes).toEqual(writeCsvBytes(many));
    await expect(writer.addRow(['late'])).rejects.toThrow('is closed');
    await writer.abort(); // nothing is left to stop
  });

  it('writes what a file holds and a cell would not take', async () => {
    const odd: Rows = [
      [
        { kind: 'error', code: '#LATER!' as never },
        {
          kind: 'formula',
          formula: 'A1',
          result: { kind: 'error', code: '#LATER!' as never },
        },
        { kind: 'formula', formula: 'A1' },
        { kind: 'richText', runs: [{ text: 'a', font: { size: -1 } }] },
      ],
    ];
    expect(await written(odd, { bom: false })).toEqual(
      utf8Encode('#LATER!,#LATER!,,a\r\n'),
    );
    expect(await written(odd)).toEqual(writeCsvBytes(odd));
  });

  it('refuses the text a cell would, which the reader gives', async () => {
    const long = 'x'.repeat(32_768);
    const [row] = await read(long);
    expect(row).toEqual(strings(long));
    expect(() => Workbook.readCsv(long)).toThrow('Excel allows 32767');
    const writer = new CsvWriter();
    await expect(writer.addRow(row!)).rejects.toThrow('Excel allows 32767');
    // The runs of rich text make one field between them.
    const runs = [{ text: long.slice(1) }, { text: 'x' }];
    const rich = { kind: 'richText' as const, runs };
    await expect(writer.addRow([rich])).rejects.toThrow('Excel allows 32767');
    await expect(
      writer.addRow([{ kind: 'formula', formula: 'A1', result: rich }]),
    ).rejects.toThrow('Excel allows 32767');
  });

  it('leaves the file as it was when it refuses a row', async () => {
    const writer = new CsvWriter({ encoding: 'cp949', quote: false });
    const bytes = collectStream(writer.readable);
    await expect(writer.addRow(['sep=;'])).rejects.toThrow('row 1 cannot');
    await expect(writer.addRow(['😀'])).rejects.toThrow('CP949 has no code');
    await expect(writer.addRow(['a', 'b,c'])).rejects.toThrow(
      'row 1, field 2 cannot be written without quotes',
    );
    await expect(writer.addRow([Number.NaN])).rejects.toThrow('NaN');
    // Still the first row, for one that would read as a delimiter too.
    await expect(writer.addRow(['sep=;'])).rejects.toThrow('row 1 cannot');
    await writer.addRow(['가']);
    await writer.close();
    expect(await bytes).toEqual(encodeCsv('가\r\n', 'cp949'));
  });

  it('refuses what it cannot write before there is a row', () => {
    expect(() => new CsvWriter({ encoding: 'latin1' })).toThrow('cannot write');
    expect(() => new CsvWriter({ encoding: 'cp949', bom: true })).toThrow(
      'no byte-order mark',
    );
    expect(() => new CsvWriter({ delimiter: '' })).toThrow('one character');
  });

  it('puts a row on the line it is told', async () => {
    const writer = new CsvWriter({ bom: false });
    const bytes = collectStream(writer.readable);
    await writer.addRow(['a'], { row: 3 });
    await writer.addRow(['b']);
    for (const row of [4, 0, 5.5, 1_048_577])
      await expect(writer.addRow(['c'], { row })).rejects.toThrow(
        `row ${row} cannot follow row 4`,
      );
    // The line is taken by the call, not once the row is out.
    const taking = writer.addRow(['c'], { row: 6 });
    await expect(writer.addRow(['d'], { row: 6 })).rejects.toThrow(
      'row 6 cannot follow row 6',
    );
    await taking;
    await writer.close();
    expect(utf8Decode(await bytes)).toBe('\r\n\r\na\r\nb\r\n\r\nc\r\n');
  });

  it.each([{}, { encoding: 'utf-16le' }, { newline: '' }, { newline: '\n' }])(
    'writes a wide gap a chunk at a time: %j',
    async (told) => {
      const writer = new CsvWriter(told);
      const chunks: Uint8Array[] = [];
      const reading = (async () => {
        const reader = writer.readable.getReader();
        for (;;) {
          const { done, value } = await reader.read();
          if (done) return;
          chunks.push(value);
        }
      })();
      // The rows after the gap wait for all of it.
      const adding = [
        writer.addRow(['a']),
        writer.addRow(['b'], { row: 200_000 }),
        writer.addRow(['x'.repeat(32_000)]),
        writer.addRow(['x'.repeat(32_000)]),
        writer.addRow(['x'.repeat(32_000)]),
        writer.close(),
      ];
      await Promise.all([...adding, reading]);
      const rows: Rows = Array.from({ length: 200_000 }, () => []);
      rows[0] = strings('a');
      rows[199_999] = strings('b');
      for (let i = 0; i < 3; i++) rows.push(strings('x'.repeat(32_000)));
      expect(
        Buffer.compare(Buffer.concat(chunks), writeCsvBytes(rows, told)),
      ).toBe(0);
      for (const chunk of chunks) expect(chunk.length).toBeLessThan(200_000);
    },
  );

  it('keeps the options it was made with', async () => {
    const options = { encoding: 'utf-8', delimiter: ',', quote: true };
    const writer = new CsvWriter(options);
    const bytes = collectStream(writer.readable);
    await writer.addRow(['a', 'b,c']);
    Object.assign(options, { encoding: 'utf-16le', delimiter: ';' });
    options.quote = false;
    await writer.addRow(['a', 'b,c']);
    await writer.close();
    expect(await bytes).toEqual(encodeCsv('a,"b,c"\r\n'.repeat(2), 'utf-8'));
  });

  it('takes the rows of a sheet as they are read', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('B2').value = 'b';
    ws.cell('D2').value = 4;
    ws.cell('A5').value = 'a';
    ws.cell('D5').value = 'd';
    const reader = await WorkbookReader.open(await wb.write());
    const writer = new CsvWriter();
    const bytes = collectStream(writer.readable);
    for await (const { values, number } of reader.sheets[0]!.rows())
      await writer.addRow(values, { row: number });
    await writer.close();
    const at = (source: Uint8Array) =>
      [...Workbook.readCsv(source).sheets[0]!.cells()].map((cell) => [
        cell.address,
        cell.value,
      ]);
    expect(at(await bytes)).toEqual(at(ws.toCsv()));
  });

  it('takes rows only as fast as they are read', async () => {
    const writer = new CsvWriter();
    let added = 0;
    const adding = (async () => {
      for (; added < 10; added++) await writer.addRow(['x'.repeat(32_000)]);
      await writer.close();
    })();
    await new Promise((resolve) => setTimeout(resolve, 20));
    expect(added).toBeLessThan(10);
    await collectStream(writer.readable);
    await adding;
    expect(added).toBe(10);
  });

  it('breaks the file off instead of ending it', async () => {
    const writer = new CsvWriter();
    const bytes = collectStream(writer.readable);
    await writer.addRow(['a']);
    await Promise.all([
      expect(bytes).rejects.toThrow('the CSV writer was aborted'),
      writer.abort(),
    ]);
    await expect(writer.addRow(['b'])).rejects.toThrow('failed');
    await expect(writer.close()).rejects.toThrow('failed');
    await writer.abort();
  });

  it('can be stopped while it is closing', async () => {
    const writer = new CsvWriter();
    const closing = expect(writer.close()).rejects.toThrow('enough');
    await writer.abort(new Error('enough'));
    await closing;
    await expect(collectStream(writer.readable)).rejects.toThrow('enough');
  });

  it('takes no more rows once the reader has gone', async () => {
    // A row this short would wait here for more, and be lost.
    const writer = new CsvWriter();
    await writer.addRow(['a']);
    await writer.readable.cancel(new Error('gone'));
    await expect(writer.addRow(['b'])).rejects.toThrow('gone');
    await expect(writer.addRow(['b'])).rejects.toThrow('failed');
    const closing = new CsvWriter();
    await closing.readable.cancel();
    await expect(closing.close()).rejects.toThrow(
      'the CSV stream was cancelled by its reader',
    );
  });

  it('takes none while the reader is still leaving', async () => {
    const reason = new Error('gone');
    for (const call of ['addRow', 'close'] as const) {
      const writer = new CsvWriter();
      await writer.addRow(['a']);
      const cancelling = writer.readable.cancel(reason);
      const calling = call === 'close' ? writer.close() : writer.addRow(['b']);
      await expect(calling, call).rejects.toBe(reason);
      await cancelling;
    }
  });

  it('says why when the reader goes after the last row, before the end', async () => {
    const reason = new Error('gone');
    const writer = new CsvWriter();
    await writer.addRow(['a']);
    const closing = expect(writer.close()).rejects.toBe(reason);
    const reader = writer.readable.getReader();
    await reader.read();
    await reader.cancel(reason);
    await closing;
  });

  it('reports a reader that goes while a row is on its way', async () => {
    const writer = new CsvWriter();
    const text = 'x'.repeat(32_000);
    const adding = expect(writer.addRow([text, text, text])).rejects.toThrow(
      'gone',
    );
    await writer.readable.cancel(new Error('gone'));
    await adding;
    await expect(writer.close()).rejects.toThrow('failed');
  });
});
