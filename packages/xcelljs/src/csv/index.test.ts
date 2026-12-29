import type { CellValue } from '../model/value';

import { describe, expect, it } from 'vitest';

import { utf8Encode } from '../util/bytes';
import {
  csvValue,
  decodeCsv,
  readCsvRows,
  writeCsvBytes,
  writeCsvText,
} from './index';

function rowsOf(text: string, options = {}): CellValue[][] {
  const rows: CellValue[][] = [];
  readCsvRows(text, options, (row) => rows.push([...row]));
  return rows;
}

describe('csvValue', () => {
  it('reads a number only where writing it back gives the same text', () => {
    // Excel 16.115 read these as 7, 12.5, 1000, −3 and 1234567890123450000
    // (2026-11-25); keeping the text is what P2 asks for.
    for (const text of [
      '007',
      '12.50',
      '1e3',
      '1-2',
      '50%',
      '(3)',
      '$7',
      '1234567890123456789',
      '=1+1',
      ' 12',
      'TRUE',
      '+5',
      'Infinity',
      'NaN',
    ])
      expect([text, csvValue(text)]).toEqual([
        text,
        { kind: 'string', value: text },
      ]);
    for (const [text, value] of [
      ['0', 0],
      ['12', 12],
      ['-3', -3],
      ['1.5', 1.5],
      ['1e+30', 1e30],
    ] as const)
      expect([text, csvValue(text)]).toEqual([text, { kind: 'number', value }]);
    expect(csvValue('')).toEqual({ kind: 'empty' });
  });
});

describe('reading CSV', () => {
  it('gives a value per field', () => {
    expect(rowsOf('a,1\n,2\n')).toEqual([
      [
        { kind: 'string', value: 'a' },
        { kind: 'number', value: 1 },
      ],
      [{ kind: 'empty' }, { kind: 'number', value: 2 }],
    ]);
  });

  it('reads the number in quotes with a space after them', () => {
    expect(rowsOf('"1" ,"x" \n')).toEqual([
      [
        { kind: 'number', value: 1 },
        { kind: 'string', value: 'x' },
      ],
    ]);
  });

  it('takes whitespace before a quote where told to', () => {
    expect(rowsOf('a, "b,c"', { spaceBeforeQuote: true })).toEqual([
      [
        { kind: 'string', value: 'a' },
        { kind: 'string', value: 'b,c' },
      ],
    ]);
  });

  it('keeps every field as text when asked', () => {
    expect(rowsOf('a,1\n,2\n', { values: 'text' })).toEqual([
      [
        { kind: 'string', value: 'a' },
        { kind: 'string', value: '1' },
      ],
      [{ kind: 'empty' }, { kind: 'string', value: '2' }],
    ]);
  });

  it('reads bytes through the encoding', () => {
    const rows: CellValue[][] = [];
    readCsvRows(utf8Encode('한글,1\n'), {}, (row) => rows.push([...row]));
    expect(rows).toEqual([
      [
        { kind: 'string', value: '한글' },
        { kind: 'number', value: 1 },
      ],
    ]);
  });
  it('takes the encoding it is given, by any of its names', () => {
    const rows: CellValue[][] = [];
    readCsvRows(
      writeCsvBytes([[{ kind: 'string', value: 'a' }]], {
        encoding: 'utf-16le',
      }),
      { encoding: 'UTF-16' },
      (row) => rows.push([...row]),
    );
    expect(rows).toEqual([[{ kind: 'string', value: 'a' }]]);
  });

  it('reads a UTF-16BE file as tab-separated too', () => {
    // Only the tab-separated spelling came out as columns in Excel.
    const text = 'a\tb\r\n';
    const be = new Uint8Array(2 + text.length * 2);
    be.set([0xfe, 0xff]);
    for (let i = 0; i < text.length; i++) {
      be[2 + i * 2] = text.charCodeAt(i) >> 8;
      be[3 + i * 2] = text.charCodeAt(i) & 0xff;
    }
    const rows: CellValue[][] = [];
    readCsvRows(be, {}, (row) => rows.push([...row]));
    expect(rows).toEqual([
      [
        { kind: 'string', value: 'a' },
        { kind: 'string', value: 'b' },
      ],
    ]);
  });
});

describe('writing CSV', () => {
  const rows: CellValue[][] = [
    [
      { kind: 'string', value: 'a,b' },
      { kind: 'number', value: 1 },
    ],
    [{ kind: 'empty' }, { kind: 'boolean', value: false }],
  ];

  it('writes rows as Excel writes them', () => {
    expect(writeCsvText(rows)).toBe('"a,b",1\r\n,FALSE\r\n');
    expect(writeCsvText(rows, { newline: '\n' })).toBe('"a,b",1\n,FALSE\n');
    expect(writeCsvText(rows, { delimiter: '\t' })).toBe(
      'a,b\t1\r\n\tFALSE\r\n',
    );
    expect(writeCsvText([], { separatorLine: true, delimiter: ';' })).toBe(
      'sep=;\r\n',
    );
  });

  it('writes bytes with the mark Excel needs', () => {
    expect([...writeCsvBytes([[{ kind: 'string', value: 'a' }]])]).toEqual([
      0xef, 0xbb, 0xbf, 0x61, 0x0d, 0x0a,
    ]);
    expect([
      ...writeCsvBytes([[{ kind: 'string', value: 'a' }]], { bom: false }),
    ]).toEqual([0x61, 0x0d, 0x0a]);
  });

  it('writes CP949, and reads the same file back', () => {
    const rows: CellValue[][] = [[{ kind: 'string', value: '똠방각하' }]];
    const bytes = writeCsvBytes(rows, { encoding: 'cp949' });
    // No mark, and the extension syllable is one pair, not three.
    expect([...bytes]).toEqual([
      0x8c, 0x63, 0xb9, 0xe6, 0xb0, 0xa2, 0xc7, 0xcf, 0x0d, 0x0a,
    ]);
    const back: CellValue[][] = [];
    readCsvRows(bytes, { encoding: 'cp949' }, (r) => back.push([...r]));
    expect(back).toEqual(rows);
  });

  it('chooses the tab for UTF-16 whatever the name is spelled like', () => {
    // `defaultDelimiter` used to compare the caller's own spelling, so
    // `UTF-16LE` got a comma and Excel read the file as one column.
    const rows: CellValue[][] = [
      [
        { kind: 'string', value: 'a' },
        { kind: 'string', value: 'b' },
      ],
    ];
    for (const name of ['utf-16le', 'UTF-16LE', 'utf-16'])
      expect([
        name,
        decodeCsv(writeCsvBytes(rows, { encoding: name }), 'utf-16le'),
      ]).toEqual([name, 'a\tb\r\n']);
  });

  it('refuses an encoding it cannot write', () => {
    expect(() =>
      writeCsvBytes([[{ kind: 'string', value: 'a' }]], {
        encoding: 'windows-1252',
      }),
    ).toThrow(/cannot write "windows-1252"/);
  });

  it('comes back out as it went in', () => {
    const text = 'a,"b,c",1.5\r\n007,"say ""hi""",\r\n';
    const out = writeCsvText(rowsOf(text));
    expect(out).toBe(text);
    // And through the bytes, mark and all.
    const back: CellValue[][] = [];
    readCsvRows(writeCsvBytes(rowsOf(text)), {}, (r) => back.push([...r]));
    expect(back).toEqual(rowsOf(text));
  });
});

describe('a first row that spells a `sep=` line', () => {
  const text = (value: string): CellValue => ({ kind: 'string', value });
  const rows = [
    [text('sep'), text(';')],
    [text('a'), text('b')],
  ];

  it('is quoted, however many fields it takes', () => {
    const out = writeCsvText(rows, { delimiter: '=' });
    expect(out).toBe('"sep"=";"\r\na=b\r\n');
    expect(rowsOf(out, { delimiter: '=' })).toEqual(rows);
  });

  it('is refused where nothing is quoted', () => {
    expect(() => writeCsvText(rows, { delimiter: '=', quote: false })).toThrow(
      'would name the delimiter',
    );
  });
});

describe('a CSV that never quotes', () => {
  const said = 'a,b"c"\t"d"\r\n';

  it('keeps a quote as a character, both ways', () => {
    const options = { delimiter: '\t', quote: false };
    const rows = rowsOf(said, options);
    expect(rows).toEqual([
      [
        { kind: 'string', value: 'a,b"c"' },
        { kind: 'string', value: '"d"' },
      ],
    ]);
    expect(writeCsvText(rows, options)).toBe(said);
  });

  it.each([['x\ty'], ['x\ny'], ['x\ry']])(
    'refuses a field nothing could read back: %j',
    (value) => {
      const rows: CellValue[][] = [[], [{ kind: 'number', value: 1 }]];
      rows[1]!.push({ kind: 'string', value });
      expect(() =>
        writeCsvText(rows, { delimiter: '\t', quote: false }),
      ).toThrow('row 2, field 2 cannot be written without quotes');
    },
  );

  it('guards a field whose own quotes would hide a formula', () => {
    const rows: CellValue[][] = [
      [
        { kind: 'string', value: '"=1+1"' },
        { kind: 'error', code: '=1+1' },
        { kind: 'string', value: 'a"' },
      ],
    ];
    expect(writeCsvText(rows, { quote: false, escapeFormulas: true })).toBe(
      `'"=1+1",'=1+1,a"\r\n`,
    );
    // Quoted, the quotes are text to every reader and hide nothing.
    expect(writeCsvText(rows, { escapeFormulas: true })).toBe(
      `"""=1+1""",'=1+1,"a"""\r\n`,
    );
  });

  it('refuses a first row that would read as a `sep=` line', () => {
    const rows: CellValue[][] = [[{ kind: 'string', value: 'sep=;' }]];
    expect(() => writeCsvText(rows, { quote: false })).toThrow(
      'would name the delimiter',
    );
  });
});
