import type { CsvParserOptions } from './parse';

import { describe, expect, it } from 'vitest';

import { XcellError } from '../util/errors';
import { CsvParser, checkDelimiter } from './parse';

function parse(
  text: string,
  options?: ConstructorParameters<typeof CsvParser>[1],
): string[][] {
  const rows: string[][] = [];
  const parser = new CsvParser((row) => rows.push(row), options);
  parser.write(text);
  parser.end();
  return rows;
}

/** The same text fed one character at a time, which must give the same rows. */
function parseSplit(
  text: string,
  options?: ConstructorParameters<typeof CsvParser>[1],
): string[][] {
  const rows: string[][] = [];
  const parser = new CsvParser((row) => rows.push(row), options);
  for (const char of text) parser.write(char);
  parser.end();
  return rows;
}

describe('CsvParser', () => {
  const cases: [name: string, text: string, rows: string[][]][] = [
    ['nothing', '', []],
    ['one field', 'a', [['a']]],
    ['a row without a row end', 'a,b', [['a', 'b']]],
    ['a row with one', 'a,b\n', [['a', 'b']]],
    [
      'CRLF',
      'a,b\r\nc,d\r\n',
      [
        ['a', 'b'],
        ['c', 'd'],
      ],
    ],
    ['a lone CR, as old Macs wrote', 'a\rb\r', [['a'], ['b']]],
    ['an empty line of its own', 'a\n\nb\n', [['a'], [''], ['b']]],
    ['empty fields', ',,\n', [['', '', '']]],
    ['a quoted field', '"a","b"\n', [['a', 'b']]],
    ['a quote inside one', '"say ""hi"""\n', [['say "hi"']]],
    ['a delimiter inside one', '"a,b",c\n', [['a,b', 'c']]],
    ['a row end inside one', '"a\nb"\n', [['a\nb']]],
    ['a CRLF inside one, kept as it was', '"a\r\nb"\n', [['a\r\nb']]],
    ['a quote that is not the first character', 'a"b\n', [['a"b']]],
    ['an inch mark', '5" pipe,a@x', [['5" pipe', 'a@x']]],
    ['two of them', '5"x10",a@x', [['5"x10"', 'a@x']]],
    ['a quote after a space', ' "a",b', [[' "a"', 'b']]],
    ['an empty quoted field', '"",a\n', [['', 'a']]],
    ['a quoted field the file ends on', 'a,"b"', [['a', 'b']]],
    // ExcelJS 4.4.0 drops the whitespace too (2026-12-29).
    ['a space after a closing quote', '"A" ,a@x', [['A', 'a@x']]],
    ['one after an empty field', '"" ,b', [['', 'b']]],
    ['other whitespace there', '"A"\t\u3000 ,b', [['A', 'b']]],
    ['whitespace before a row end', '"A" \r\n"B" \n', [['A'], ['B']]],
    ['whitespace before the end of the file', '"A" ', [['A']]],
  ];
  for (const [name, text, rows] of cases)
    it(`reads ${name}`, () => {
      expect(parse(text)).toEqual(rows);
      // A chunk may end anywhere, including inside a quote or a CRLF.
      expect(parseSplit(text)).toEqual(rows);
    });

  const NEVER = 'is never closed';
  const refused: [
    text: string,
    rows: string[][],
    where: string,
    why: string,
    options?: CsvParserOptions,
  ][] = [
    ['n,e\nA,a@x\n"B,b@x\nC,c@x', [['n', 'e'], ['A', 'a@x']], 'row 3, field 1', NEVER], // prettier-ignore
    ['n,e\nA,a@x\n"B,b@x\n"C",c@x', [['n', 'e'], ['A', 'a@x']], 'row 3, field 1', 'closes before "C"'], // prettier-ignore
    ['"A","a@x"\n"B,"b@x"\n"C","c@x"', [['A', 'a@x']], 'row 2, field 1', 'closes before "b"'], // prettier-ignore
    ['"A"x,a@x', [], 'row 1, field 1', 'closes before "x"'],
    ['"A" x,b', [], 'row 1, field 1', 'closes before "x"'],
    ['"A" "B",c', [], 'row 1, field 1', 'closes before "\\""'],
    ['"" "B",c', [], 'row 1, field 1', 'closes before "\\""'],
    ['"A"\u{1F600}', [], 'row 1, field 1', 'closes before "\u{1F600}"'],
    ['"', [], 'row 1, field 1', NEVER],
    ['"a""', [], 'row 1, field 1', NEVER],
    ['a,"\n', [], 'row 1, field 2', NEVER],
    // The row it was opened in, however far down it comes to light.
    [`a\r\nb,"c${'\r\n'.repeat(50)}`, [['a']], 'row 2, field 2', NEVER],
    // A field of two lines is in one row.
    ['"a\nb"\n"c', [['a\nb']], 'row 2, field 1', NEVER],
    // The delimiter is the one in force, and the line naming it is no row.
    ['sep=;\n"A" ;b\n"A",b', [['A', 'b']], 'row 2, field 1', 'closes before ","'], // prettier-ignore
    ['a, "b" c', [], 'row 1, field 2', 'closes before "c"', { spaceBeforeQuote: true }], // prettier-ignore
    ['a, "b,c\n', [], 'row 1, field 2', NEVER, { spaceBeforeQuote: true }],
    ['"A"\tb\n"A",b', [['A', 'b']], 'row 2, field 1', 'closes before ","', { delimiter: '\t' }], // prettier-ignore
  ];
  it.each(refused)(
    'refuses a quote not closed properly, wherever a chunk is cut: %j',
    (text, rows, where, why, options) => {
      const read = (chunks: Iterable<string>) => {
        const got: string[][] = [];
        const parser = new CsvParser((row) => got.push(row), options);
        try {
          for (const chunk of chunks) parser.write(chunk);
          parser.end();
        } catch (error) {
          return { got, error };
        }
        return { got, error: undefined };
      };
      const { got, error } = read([text]);
      expect(got).toEqual(rows);
      expect(error).toBeInstanceOf(XcellError);
      expect((error as Error).message).toContain(
        `the quote that opens ${where} of the CSV ${why}`,
      );
      // By code unit, so a surrogate pair is cut in two as well.
      expect(read(text.split(''))).toEqual({ got, error });
      for (let at = 0; at <= text.length; at++)
        expect(read([text.slice(0, at), text.slice(at)])).toEqual({
          got,
          error,
        });
    },
  );

  it('takes any of them as they are where nothing is quoted', () => {
    for (const [text, , , , options] of refused)
      expect(() => parse(text, { ...options, quote: false })).not.toThrow();
    expect(parse('"A"x,"b\n', { quote: false })).toEqual([['"A"x', '"b']]);
  });

  it('takes whitespace before an opening quote where told to', () => {
    const cases: [text: string, on: string[][], off: string[][]][] = [
      ['a, "b"', [['a', 'b']], [['a', ' "b"']]],
      ['a, "b,c"', [['a', 'b,c']], [['a', ' "b', 'c"']]],
      ['a, "b\nc",d', [['a', 'b\nc', 'd']], [['a', ' "b'], ['c"', 'd']]], // prettier-ignore
      ['a,\t\u3000 "b" ,c', [['a', 'b', 'c']], [['a', '\t\u3000 "b" ', 'c']]],
      ['a\n "b"\n', [['a'], ['b']], [['a'], [' "b"']]],
      // Only what comes before a quote is dropped.
      ['a, b, ', [['a', ' b', ' ']], [['a', ' b', ' ']]],
      ['a, 5" pipe', [['a', ' 5" pipe']], [['a', ' 5" pipe']]],
    ];
    for (const [text, on, off] of cases) {
      const options = { spaceBeforeQuote: true };
      expect(parse(text, options)).toEqual(on);
      expect(parseSplit(text, options)).toEqual(on);
      expect(parse(text)).toEqual(off);
      expect(parse(text, { ...options, quote: false })).toEqual(
        parse(text, { quote: false }),
      );
    }
    // A delimiter that is a space ends a field, and is not dropped.
    expect(
      parse('a  "b c"', { spaceBeforeQuote: true, delimiter: ' ' }),
    ).toEqual([['a', '', 'b c']]);
  });

  it('does not look through a field again at every quote', () => {
    const text = `${' '.repeat(200_000)}x${'"'.repeat(200_000)}`;
    const start = process.cpuUsage();
    expect(parse(text, { spaceBeforeQuote: true })).toEqual([[text]]);
    const { user, system } = process.cpuUsage(start);
    expect((user + system) / 1000).toBeLessThan(5000);
  });

  it('takes the delimiter it is given', () => {
    expect(parse('a\tb\n', { delimiter: '\t' })).toEqual([['a', 'b']]);
    expect(parse('a;b,c\n', { delimiter: ';' })).toEqual([['a', 'b,c']]);
  });

  it('lets a delimiter the caller named beat a sep= line', () => {
    // Otherwise there is no way to overrule one: `A,B` under `sep=;`
    // came back as the single cell `A,B` (measured 2026-12-22).
    expect(
      parse('sep=;\na,b\n', { delimiter: ',', delimiterFromFile: false }),
    ).toEqual([['a', 'b']]);
    // The line is still a direction to the reader, so it is taken off
    // the front rather than handed over as a row.
    expect(
      parseSplit('sep=;\na,b\n', { delimiter: ',', delimiterFromFile: false }),
    ).toEqual([['a', 'b']]);
    // Saying there is no such line to look for keeps it as a row.
    expect(parse('sep=;\na,b\n', { separatorLine: false })).toEqual([
      ['sep=;'],
      ['a', 'b'],
    ]);
  });

  it('takes the delimiter a sep= line names, as Excel does', () => {
    // Excel 16.115 read `sep=;` as the delimiter and not as a row
    // (2026-11-25).
    expect(parse('sep=;\na;b\n1;2\n')).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ]);
    expect(parseSplit('sep=;\na;b\n')).toEqual([['a', 'b']]);
    expect(parse('sep=;\r\na;b\r\n')).toEqual([['a', 'b']]);
    // Only a line that is exactly `sep=` and one character.
    expect(parse('sep=;;\na,b\n')).toEqual([['sep=;;'], ['a', 'b']]);
    expect(parse('september,1\n')).toEqual([['september', '1']]);
    expect(parse('sep\n')).toEqual([['sep']]);
    expect(parse('sep=;')).toEqual([['sep=;']]);
    // Off, it is a row like any other.
    expect(parse('sep=;\na;b\n', { separatorLine: false })).toEqual([
      ['sep=;'],
      ['a;b'],
    ]);
  });

  it('gives the same rows wherever a chunk is cut', () => {
    const at = (text: string, i: number, options = {}): string[][] => {
      const rows: string[][] = [];
      const p = new CsvParser((row) => rows.push(row), options);
      p.write(text.slice(0, i));
      p.write(text.slice(i));
      p.end();
      return rows;
    };
    // The `\n` of a row end the sniff already counted must not start a row.
    for (const text of ['sep=;\r\na;b\r\nc;d\r\n', 'a,b\r\nc,d\r\n'])
      for (let i = 0; i <= text.length; i++)
        expect([i, at(text, i)]).toEqual([i, parse(text)]);
    // A delimiter outside the basic plane is two code units, which a chunk
    // may fall between.
    const wide = { delimiter: '\u{1F600}' };
    const text = 'a\u{1F600}b\r\nc\u{1F600}\u{1F600}\r\n';
    for (let i = 0; i <= text.length; i++)
      expect([i, at(text, i, wide)]).toEqual([i, parse(text, wide)]);
    // One half left at the end of the file is still a character.
    const lone = new CsvParser(() => {}, {});
    lone.write('a\u{1F600}'.slice(0, 2));
    expect(() => lone.end()).not.toThrow();
  });

  it('refuses a delimiter that is not one usable character', () => {
    for (const bad of ['', ';;', '"', '\n', '\r'])
      expect(() => checkDelimiter(bad)).toThrow(/delimiter/);
    expect(checkDelimiter('\t')).toBe('\t');
  });
});

describe('a line with nothing on it', () => {
  it('is told from a field that says nothing', () => {
    const seen: unknown[] = [];
    const parser = new CsvParser((row, blank) => seen.push([row, blank]));
    parser.write('\n""\n,\na\n""');
    parser.end();
    expect(seen).toEqual([
      [[''], true],
      [[''], false],
      [['', ''], false],
      [['a'], false],
      [[''], false],
    ]);
  });
});
