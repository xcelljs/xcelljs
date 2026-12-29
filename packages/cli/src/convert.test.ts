import { Workbook } from '@xcelljs/core';
import { describe, expect, it } from 'vitest';

import { run } from './run';
import { book as pack } from './testing/book';
import { capture, refusing } from './testing/disk';

const utf8Decode = (bytes: Uint8Array): string =>
  new TextDecoder().decode(bytes);
const utf8Encode = (text: string): Uint8Array => new TextEncoder().encode(text);

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

describe('xcell convert', () => {
  /** A workbook of `sheets`, each a grid of plain values. */
  async function workbook(
    sheets: Readonly<Record<string, readonly (readonly (string | number)[])[]>>,
  ): Promise<Uint8Array> {
    const book = new Workbook();
    for (const [name, rows] of Object.entries(sheets)) {
      const sheet = book.addSheet(name);
      rows.forEach((row, r) =>
        row.forEach((value, c) => {
          sheet.cell(r + 1, c + 1).value = value;
        }),
      );
    }
    return await book.write();
  }

  it('writes a one-sheet workbook as a CSV', async () => {
    const one = await workbook({
      Only: [
        ['name', 'n'],
        ['\uD55C\uAE00', 1.5],
      ],
    });
    const { code, lines, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      { 'in.xlsx': one },
    );
    expect([code, lines]).toEqual([0, ['xcell convert: wrote out.csv']]);
    expect(utf8Decode(wrote['out.csv']!.subarray(3))).toBe(
      'name,n\r\n\uD55C\uAE00,1.5\r\n',
    );
    // The byte-order mark is there, because Excel needs it.
    expect([...wrote['out.csv']!.subarray(0, 3)]).toEqual([0xef, 0xbb, 0xbf]);
  });

  it('puts a quote before what Excel would calculate, when asked', async () => {
    const files = { 'in.xlsx': await workbook({ Only: [['=1+1', -3, 'a']] }) };
    const args = ['convert', 'in.xlsx', '--escape-formulas', '-o', 'out.csv'];
    const guarded = await capture(args, files);
    expect(utf8Decode(guarded.wrote['out.csv']!.subarray(3))).toBe(
      "'=1+1,-3,a\r\n",
    );
    const plain = await capture(['convert', 'in.xlsx', '-o', 'out.csv'], files);
    expect(utf8Decode(plain.wrote['out.csv']!.subarray(3))).toBe(
      '=1+1,-3,a\r\n',
    );
    expect(
      await capture(['convert', 'a.csv', '-o', 'b.xlsx', '--escape-formulas'], {
        'a.csv': utf8Encode('a'),
      }),
    ).toMatchObject({
      code: 2,
      lines: [
        'xcell convert: --escape-formulas is for writing a CSV; a workbook keeps text as text',
      ],
    });
  });

  it('drops the space before a quote, when asked', async () => {
    const files = { 'in.csv': utf8Encode('a, "b,c"\nd, e') };
    const read = async (...flags: string[]) => {
      const { code, wrote } = await capture(
        ['convert', 'in.csv', ...flags, '-o', 'out.xlsx'],
        files,
      );
      expect(code).toBe(0);
      const book = await Workbook.read(wrote['out.xlsx']!);
      return book.sheets[0]!.toCsvText({ delimiter: '|', bom: false });
    };
    expect(await read('--space-before-quote')).toBe('a|b,c\r\nd| e\r\n');
    expect(await read()).toBe('a|" ""b"|"c"""\r\nd| e|\r\n');
    expect(
      await capture([
        ...['convert', 'a.xlsx', '-o', 'b.csv', '--space-before-quote'],
      ]),
    ).toMatchObject({
      code: 2,
      lines: [
        'xcell convert: --space-before-quote is for reading a CSV; a workbook has no quotes to open',
      ],
    });
  });

  it('refuses a field the quote makes longer than a cell', async () => {
    const files = {
      'in.xlsx': await workbook({ Only: [['=' + 'a'.repeat(32_766)]] }),
    };
    const args = ['convert', 'in.xlsx', '-o', 'out.csv', '--escape-formulas'];
    const { code, lines, wrote } = await capture(args, files);
    expect(code).toBe(2);
    expect(lines[0]).toContain('row 1, field 1 is 32768 characters');
    expect(wrote['out.csv']).toBeUndefined();
  });

  it('writes no CSV of 17 GB for a file of 2 KB', async () => {
    const book = new Workbook();
    const sheet = book.addSheet('S');
    sheet.cell('A1').value = 1;
    sheet.cell('XFD1048576').value = 2;
    const { code, lines, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      { 'in.xlsx': await book.write() },
    );
    expect(code).toBe(2);
    expect(lines[0]).toContain('in row 1048576, column 16384: 17179869184');
    expect(wrote['out.csv']).toBeUndefined();
  });

  it('finds a tab called what an option is', async () => {
    const files = {
      'in.xlsx': await workbook({
        a: [[1]],
        '--escape-formulas': [[17]],
        '--space-before-quote': [[20]],
        '--encoding': [[18]],
        'x=y': [[19]],
      }),
    };
    for (const [args, value] of [
      [['--sheet', '--escape-formulas'], 17],
      [['--sheet=--escape-formulas'], 17],
      [['--sheet', '--space-before-quote'], 20],
      [['--sheet=--encoding'], 18],
      [['--sheet=x=y'], 19],
    ] as const) {
      const { wrote } = await capture(
        ['convert', 'in.xlsx', ...args, '-o', 'out.csv'],
        files,
      );
      expect(utf8Decode(wrote['out.csv']!.subarray(3))).toBe(`${value}\r\n`);
    }
    for (const [arg, wrong] of [
      ['--sheet=', '--sheet needs a value'],
      ['--shet=a', 'unknown option "--shet=a"'],
      ['--escape-formulas=no', 'unknown option "--escape-formulas=no"'],
    ])
      expect(
        await capture(['convert', 'in.xlsx', arg!, '-o', 'out.csv'], files),
      ).toMatchObject({ code: 2, lines: [`xcell convert: ${wrong}`] });
  });

  it('writes CP949 for a Korean reader, extension syllables and all', async () => {
    const one = await workbook({ Only: [['\uB620\uBC29\uAC01\uD558']] });
    const { code, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv', '--encoding', 'cp949'],
      { 'in.xlsx': one },
    );
    expect(code).toBe(0);
    expect([...wrote['out.csv']!]).toEqual([
      0x8c, 0x63, 0xb9, 0xe6, 0xb0, 0xa2, 0xc7, 0xcf, 0x0d, 0x0a,
    ]);
  });

  it('reads a CSV back into a workbook, and the same values come out', async () => {
    const one = await workbook({
      Only: [
        ['name', 'n'],
        ['\uB620\uBC29\uAC01\uD558', 12.5],
      ],
    });
    const first = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv', '--encoding', 'cp949'],
      { 'in.xlsx': one },
    );
    const second = await capture(
      [
        'convert',
        'out.csv',
        '-o',
        'back.xlsx',
        '--encoding',
        'cp949',
        '--sheet',
        'Only',
      ],
      { 'out.csv': first.wrote['out.csv']! },
    );
    expect(second.code).toBe(0);
    const book = await Workbook.read(second.wrote['back.xlsx']!);
    expect(book.sheets.map((sheet) => sheet.name)).toEqual(['Only']);
    expect(book.sheets[0]!.cell('A2').value).toEqual({
      kind: 'string',
      value: '\uB620\uBC29\uAC01\uD558',
    });
    expect(book.sheets[0]!.cell('B2').value).toEqual({
      kind: 'number',
      value: 12.5,
    });
  });

  it('gives a .tsv file tabs, either way round', async () => {
    const one = await workbook({ Only: [['a', 'b']] });
    const out = await capture(['convert', 'in.xlsx', '-o', 'out.tsv'], {
      'in.xlsx': one,
    });
    expect(utf8Decode(out.wrote['out.tsv']!.subarray(3))).toBe('a\tb\r\n');
    const back = await capture(['convert', 'out.tsv', '-o', 'back.xlsx'], {
      'out.tsv': out.wrote['out.tsv']!,
    });
    const book = await Workbook.read(back.wrote['back.xlsx']!);
    expect(book.sheets[0]!.cell('B1').value).toEqual({
      kind: 'string',
      value: 'b',
    });
  });

  it('takes a delimiter it is given over the one the file names', async () => {
    // A `sep=` line used to win even against `--delimiter`, so there
    // was no way to overrule one: `A,B` came back as one cell.
    const told = await capture(
      ['convert', 'in.csv', '-o', 'out.xlsx', '--delimiter', ','],
      { 'in.csv': utf8Encode('sep=;\nA,B\n') },
    );
    const two = await Workbook.read(told.wrote['out.xlsx']!);
    expect(two.sheets[0]!.dimension).toBe('A1:B1');

    // Told nothing, the file's own line still decides — and it decides
    // over what the name implies, too.
    for (const name of ['in.csv', 'in.tsv']) {
      const { wrote } = await capture(['convert', name, '-o', 'out.xlsx'], {
        [name]: utf8Encode('sep=;\nA;B\n'),
      });
      const book = await Workbook.read(wrote['out.xlsx']!);
      expect([name, book.sheets[0]!.dimension]).toEqual([name, 'A1:B1']);
    }
  });

  it('takes a delimiter that is a dash, which is not an option', async () => {
    const { code, wrote } = await capture(
      ['convert', 'in.csv', '-o', 'out.xlsx', '--delimiter', '-'],
      { 'in.csv': utf8Encode('A-B\n') },
    );
    expect(code).toBe(0);
    const book = await Workbook.read(wrote['out.xlsx']!);
    expect(book.sheets[0]!.dimension).toBe('A1:B1');
  });

  it('takes the delimiter it is given over the one the name implies', async () => {
    const one = await workbook({ Only: [['a', 'b']] });
    const out = await capture(
      ['convert', 'in.xlsx', '-o', 'out.tsv', '--delimiter', ';'],
      { 'in.xlsx': one },
    );
    expect(utf8Decode(out.wrote['out.tsv']!.subarray(3))).toBe('a;b\r\n');
  });

  it('refuses to guess which sheet, and says which there are', async () => {
    const two = await workbook({ First: [['a']], Second: [['b']] });
    const { code, lines, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      { 'in.xlsx': two },
    );
    expect(code).toBe(2);
    expect(lines[0]).toBe(
      'xcell convert: a CSV holds one sheet and this workbook has 2; ' +
        'name one with --sheet: "First", "Second"',
    );
    // Nothing was written, so no half-converted file is left behind.
    expect(Object.keys(wrote)).toEqual([]);
  });

  it('writes the sheet it is told to', async () => {
    const two = await workbook({ First: [['a']], Second: [['b']] });
    const { code, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv', '--sheet', 'Second'],
      { 'in.xlsx': two },
    );
    expect([code, utf8Decode(wrote['out.csv']!.subarray(3))]).toEqual([
      0,
      'b\r\n',
    ]);
  });

  it('says so when there is no such sheet', async () => {
    const two = await workbook({ First: [['a']], Second: [['b']] });
    const { code, lines } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv', '--sheet', 'Third'],
      { 'in.xlsx': two },
    );
    expect([code, lines[0]]).toEqual([
      2,
      'xcell convert: this workbook has no sheet called "Third"; ' +
        'it has "First", "Second"',
    ]);
  });

  it.each([
    [['convert'], 'xcell convert: give it a file to read'],
    [
      ['convert', 'a.xlsx', 'b.xlsx', '-o', 'c.csv'],
      'xcell convert: it converts one file at a time, not 2',
    ],
    [['convert', 'a.xlsx'], 'xcell convert: say where to write it with -o'],
    [['convert', 'a.xlsx', '-o'], 'xcell convert: -o needs a value'],
    [
      // The next option's name is the next option, not this one's
      // value: taking it named a sheet `--encoding` and gave 0.
      ['convert', 'a.csv', '--sheet', '--encoding', '-o', 'b.xlsx'],
      'xcell convert: --sheet needs a value',
    ],
    [
      ['convert', 'a.xlsx', '--encoding', '-o', 'b.csv'],
      'xcell convert: --encoding needs a value',
    ],
    [
      ['convert', 'a.xlsx', '-o', 'b.csv', '--loud'],
      'xcell convert: unknown option "--loud"',
    ],
    [
      ['convert', 'a.xlsx', '-o', 'b.xlsx'],
      'xcell convert: both names are the same kind of file; there is nothing to convert',
    ],
    [
      ['convert', 'a.csv', '-o', 'b.xlsm'],
      'xcell convert: a CSV has no macros to put in an .xlsm',
    ],
    [
      ['convert', 'a.xlsx', '-o', 'b.pdf'],
      'xcell convert: "b.pdf" is not a name it knows: .xlsx, .xlsm, .csv or .tsv',
    ],
    [
      ['convert', 'notes', '-o', 'b.csv'],
      'xcell convert: "notes" is not a name it knows: .xlsx, .xlsm, .csv or .tsv',
    ],
    [
      ['convert', 'a.xlsx', '-o', 'b.csv', '--encoding', 'windows-1252'],
      'xcell convert: it cannot write "windows-1252"; it writes utf-8, utf-16le and cp949',
    ],
    [
      ['convert', 'a.xlsx', '-o', 'b.csv', '--delimiter', ';;'],
      'xcell convert: the delimiter is one character, not ";;"',
    ],
  ])('gives 2 for %j', async (args, said) => {
    const { code, lines, wrote } = await capture(args);
    expect([code, lines]).toEqual([2, [said]]);
    expect(Object.keys(wrote)).toEqual([]);
  });

  it('reads any encoding this runtime decodes, writing the workbook', async () => {
    // Reading is not held to the three it writes.
    const latin = new Uint8Array([0x63, 0x61, 0x66, 0xe9, 0x0a]);
    const { code, wrote } = await capture(
      ['convert', 'in.csv', '-o', 'out.xlsx', '--encoding', 'windows-1252'],
      { 'in.csv': latin },
    );
    expect(code).toBe(0);
    const book = await Workbook.read(wrote['out.xlsx']!);
    expect(book.sheets[0]!.cell('A1').value).toEqual({
      kind: 'string',
      value: 'caf\u00e9',
    });
  });

  it('says how many formulas had no saved result', async () => {
    // A CSV holds values; xcelljs does not calculate, so a formula the
    // file never saved a result for leaves an empty field.
    const book = new Workbook();
    const sheet = book.addSheet('S');
    sheet.cell('A1').value = 2;
    sheet.cell('B1').value = {
      kind: 'formula',
      formula: 'A1*2',
      result: { kind: 'number', value: 4 },
    };
    sheet.cell('C1').value = { kind: 'formula', formula: 'A1*3' };
    sheet.cell('D1').value = { kind: 'formula', formula: 'A1*4' };
    const { code, lines, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      { 'in.xlsx': await book.write() },
    );
    expect(code).toBe(0);
    expect(utf8Decode(wrote['out.csv']!.subarray(3))).toBe('2,4,,\r\n');
    expect(lines[1]).toBe(
      'xcell convert: 2 formula cells had no saved result and are empty in ' +
        'the CSV; open the file in Excel and save it to put the results in',
    );
  });

  it('counts one such formula as one', async () => {
    const book = new Workbook();
    book.addSheet('S').cell('A1').value = { kind: 'formula', formula: '1+1' };
    const { lines } = await capture(['convert', 'in.xlsx', '-o', 'out.csv'], {
      'in.xlsx': await book.write(),
    });
    expect(lines[1]).toContain('1 formula cell had no saved result');
  });

  it('says nothing when every formula has its result', async () => {
    const book = new Workbook();
    book.addSheet('S').cell('A1').value = {
      kind: 'formula',
      formula: '1+1',
      result: { kind: 'number', value: 2 },
    };
    const { lines } = await capture(['convert', 'in.xlsx', '-o', 'out.csv'], {
      'in.xlsx': await book.write(),
    });
    expect(lines).toEqual(['xcell convert: wrote out.csv']);
  });

  it('says so when the only tab is not a worksheet', async () => {
    // A chart sheet is a tab, but it has no cells to put in a CSV.
    const charted = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="Chart" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/chartsheet" Target="chartsheets/sheet1.xml"/></Relationships>`,
      '/xl/chartsheets/sheet1.xml': `<chartsheet xmlns="${MAIN}"><sheetViews/></chartsheet>`,
    });
    const { code, lines, wrote } = await capture(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      { 'in.xlsx': charted },
    );
    expect([code, lines]).toEqual([
      2,
      ['xcell convert: this workbook has no worksheet'],
    ]);
    expect(Object.keys(wrote)).toEqual([]);
  });

  it('says what the disk said, even when it did not say it with an Error', async () => {
    const lines: string[] = [];
    const code = await run(
      ['convert', 'in.xlsx', '-o', 'out.csv'],
      (line) => lines.push(line),
      refusing,
    );
    expect([code, lines]).toEqual([2, ['xcell convert: the disk said no']]);
  });

  it('says what went wrong instead of writing a file', async () => {
    const { code, lines, wrote } = await capture([
      'convert',
      'missing.xlsx',
      '-o',
      'out.csv',
    ]);
    expect([code, lines]).toEqual([
      2,
      ['xcell convert: no such file: missing.xlsx'],
    ]);
    expect(Object.keys(wrote)).toEqual([]);
  });

  /** The bytes of a workbook whose sheet holds these rows as written. */
  const holding = (rows: string) =>
    pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData></worksheet>`,
    });
  const toCsv = ['convert', 'in.xlsx', '-o', 'out.csv'];
  const toXlsx = ['convert', 'in.csv', '-o', 'out.xlsx'];

  it.each([
    ['nothing', ''],
    ['only a row with a height', '<row r="4" ht="30"/>'],
    [
      'gaps before and between',
      '<row r="3"><c r="B3"><v>1</v></c></row><row r="4" ht="30"/><row r="7"><c r="A7"><v>2</v></c><c r="D7"><v>3</v></c></row>',
    ],
    [
      'cells with no value at the edges',
      '<row r="1"><c r="A1"><v>1</v></c><c r="C1"/></row><row r="3"><c r="A3"/></row><row r="9" ht="30"/>',
    ],
    [
      'rows out of order',
      '<row r="3"><c r="A3"><v>3</v></c></row><row r="1"><c r="B1"><v>1</v></c></row>',
    ],
    [
      'a row written twice',
      '<row r="1"><c r="C1"><v>1</v></c><c r="D1"><v>4</v></c></row><row r="1"><c r="B1"><v>2</v></c><c r="C1"><v>3</v></c><c r="C1"><v>9</v></c></row>',
    ],
  ])('writes the bytes the whole sheet is written as: %s', async (_, rows) => {
    const file = holding(rows);
    const sheet = (await Workbook.read(file)).sheets[0]!;
    for (const [flags, options] of [
      [[], {}],
      [['--encoding', 'utf-16le'], { encoding: 'utf-16le' }],
      [['--delimiter', ';'], { delimiter: ';' }],
    ] as const) {
      const { code, wrote, pending } = await capture([...toCsv, ...flags], {
        'in.xlsx': file,
      });
      expect([code, pending]).toEqual([0, 0]);
      expect(wrote['out.csv']).toEqual(sheet.toCsv(options));
    }
  });

  it.each([
    ['empty fields and lines', 'a,,\n\n,,\n,b\n,,,\n'],
    ['a sep= line', 'sep=;\na;b,c\n'],
    ['more than is read at once', '한글,"b\nc",1.5\n'.repeat(12_000)],
    // None of these empty fields is a cell, so no limit is passed.
    ['empty past the last column', `a${','.repeat(16_400)}\n`],
    ['nothing', ''],
  ])('makes the cells reading the whole file makes: %s', async (_, text) => {
    const cells = (book: Workbook) =>
      [...book.sheets[0]!.cells()].map((cell) => [cell.address, cell.value]);
    const { code, wrote } = await capture(toXlsx, {
      'in.csv': utf8Encode(text),
    });
    expect(code).toBe(0);
    const made = await Workbook.read(wrote['out.xlsx']!);
    expect(made.sheets.map((sheet) => sheet.name)).toEqual(['Sheet1']);
    expect(cells(made)).toEqual(cells(Workbook.readCsv(text)));
  });

  it.each([
    ['text no cell holds', 'x'.repeat(32_768), 'Excel allows 32767'],
    ['a column past the last', `${','.repeat(16_384)}a`, '16385'],
    ['a row past the last', `${'\n'.repeat(1_048_576)}a`, '1048577'],
  ])('refuses %s, leaving nothing', async (_, text, said) => {
    const { code, lines, wrote, pending } = await capture(toXlsx, {
      'in.csv': utf8Encode(`a\n`.repeat(text.length > 1e6 ? 0 : 5) + text),
    });
    expect([code, lines.length, pending]).toEqual([2, 1, 0]);
    expect(lines[0]).toContain(said);
    expect(wrote).toEqual({});
  });

  it.each([
    ['n,e\nA,a@x\n"B,b@x\nC,c@x', 'is never closed'],
    ['n,e\nA,a@x\n"B,b@x\n"C",c@x', 'closes before "C"'],
  ])('refuses a quote not closed properly: %j', async (text, why) => {
    const got = await capture(toXlsx, { 'in.csv': utf8Encode(text) });
    expect(got).toMatchObject({ code: 2, wrote: {}, pending: 0 });
    expect(got.lines).toHaveLength(1);
    expect(got.lines[0]).toContain(
      `xcell convert: the quote that opens row 3, field 1 of the CSV ${why}`,
    );
  });

  it('leaves nothing when it fails after much was written', async () => {
    // Different on every line, so the workbook does not squeeze it small
    // enough to be held back until the end.
    const lines = Array.from(
      { length: 60_000 },
      (_, i) => `${i},${i * 7919}\n`,
    );
    const bytes = utf8Encode(lines.join(''));
    bytes[bytes.length - 2] = 0xff;
    let writes = 0;
    const got = await capture(toXlsx, { 'in.csv': bytes }, (made) => ({
      ...made,
      create: async (path) => {
        const target = await made.create(path);
        return {
          ...target,
          write: (chunk) => {
            writes += 1;
            return target.write(chunk);
          },
        };
      },
    }));
    expect(writes).toBeGreaterThan(1);
    expect(got).toMatchObject({ code: 2, wrote: {}, pending: 0 });
    expect(got.lines[0]).toContain('this CSV is not UTF-8');
  });

  it.each(['write', 'commit'] as const)(
    'says what the disk said when it cannot %s, and leaves nothing',
    async (step) => {
      const files = {
        'in.csv': utf8Encode('a,b\n'.repeat(50_000)),
        'in.xlsx': holding('<row r="1"><c r="A1"><v>1</v></c></row>'),
      };
      for (const args of [toXlsx, toCsv]) {
        const got = await capture(args, files, (made) => ({
          ...made,
          create: async (path) => ({
            ...(await made.create(path)),
            [step]: () => Promise.reject(new Error('disk full')),
          }),
        }));
        expect(got).toEqual({
          code: 2,
          lines: ['xcell convert: disk full'],
          wrote: {},
          pending: 0,
        });
      }
    },
  );

  it('refuses text no cell holds whatever order the rows are in', async () => {
    const long = `<c r="A1" t="inlineStr"><is><t>${'x'.repeat(32_768)}</t></is></c>`;
    const rows = [`<row r="1">${long}</row>`, '<row r="2"/>'];
    for (const said of [rows, rows.toReversed()]) {
      const got = await capture(toCsv, { 'in.xlsx': holding(said.join('')) });
      expect(got).toMatchObject({ code: 2, wrote: {}, pending: 0 });
      expect(got.lines).toEqual([expect.stringContaining('32767')]);
    }
  });

  it('counts only the formulas that are left without a result', async () => {
    const got = await capture(toCsv, {
      'in.xlsx': holding(
        '<row r="1"><c r="A1"><f>1+1</f></c><c r="C1"><f>1</f></c></row>' +
          '<row r="1"><c r="A1"><v>2</v></c></row><row r="2"><c r="A2"><f>1</f></c></row>',
      ),
    });
    expect(utf8Decode(got.wrote['out.csv']!.subarray(3))).toBe('2,,\r\n,,\r\n');
    // `C1` and `A2`: the later `A1` took the place of the first.
    expect(got.lines).toEqual([
      'xcell convert: wrote out.csv',
      expect.stringContaining('2 formula cells had no saved result'),
    ]);
  });

  it('does not start a file when the sheet cannot be read', async () => {
    let created = 0;
    const got = await capture(
      toCsv,
      { 'in.xlsx': holding('<row r="1"><c r="A1"><v>1</c></row>') },
      (made) => ({
        ...made,
        create: (path) => {
          created += 1;
          return made.create(path);
        },
      }),
    );
    expect(got).toMatchObject({ code: 2, wrote: {}, pending: 0 });
    expect(created).toBe(0);
  });
});
