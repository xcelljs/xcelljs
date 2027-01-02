import type { Worksheet as CoreWorksheet } from '@xcelljs/core';

import { Workbook } from '@xcelljs/core';
import { Buffer } from 'node:buffer';
import { describe, expect, it } from 'vitest';

import { csvBytes, csvRows, readOptions, writeOptions } from './csv';

describe('the csv options compat carries', () => {
  it('names what it cannot do', () => {
    const read = (options: object) => () => readOptions(options);
    const write = (options: object) => () => writeOptions(options);
    expect(read({ separator: 'x' })).toThrow('`separator` in csv.read options');
    expect(read({ encoding: 'latin1' })).toThrow(/as UTF-8 .*not as "latin1"/);
    expect(read({ encoding: 'UTF-8' })).not.toThrow();
    expect(read({ parserOptions: { headers: true } })).toThrow(
      '`headers` in csv.read `parserOptions`',
    );
    expect(read({ parserOptions: { quote: "'" } })).toThrow('`parserOptions`');
    expect(read({ dateFormats: 'DD/MM/YYYY' })).toThrow('is an array');
    expect(write({ encoding: 'latin1' })).toThrow(/as UTF-8, not "latin1"/);
    expect(write({ encoding: 'utf8' })).not.toThrow();
    expect(write({ encoding: 'UTF-8' })).not.toThrow();
    expect(write({ formatterOptions: { transform: () => 1 } })).toThrow(
      '`transform` in csv write `formatterOptions`',
    );
    // ExcelJS wrote the word: `nulla,"b"null` (4.4.0, 2026-12-22).
    expect(write({ formatterOptions: { quote: null } })).toThrow(
      'cannot be null',
    );
    expect(write({ formatterOptions: { rowDelimiter: ';' } })).toThrow(
      'ends with a line break',
    );
  });
});

describe('what a csv can be read from', () => {
  it('takes text and bytes as they are', async () => {
    const bytes = new TextEncoder().encode('a,b\n');
    expect(await csvBytes('a,b\n')).toBe('a,b\n');
    expect(await csvBytes(bytes)).toBe(bytes);
    expect(await csvBytes(bytes.buffer as ArrayBuffer)).toEqual(bytes);
  });

  it('takes them chunk by chunk, as a stream hands them over', async () => {
    async function* chunks(): AsyncIterable<string> {
      yield 'a,';
      yield 'b\n';
    }
    expect(await csvBytes(chunks())).toBe('a,b\n');
    expect(await csvBytes(['a,', 'b\n'])).toBe('a,b\n');
  });

  it('puts chunks of bytes back together', async () => {
    const encoder = new TextEncoder();
    // A chunk may cut a character in two, so bytes are joined as bytes
    // and only then read as text.
    const korean = encoder.encode('한,글\n');
    expect(await csvBytes([korean.subarray(0, 2), korean.subarray(2)])).toEqual(
      korean,
    );
  });

  it('keeps each chunk, even when the stream hands back one buffer', async () => {
    // A Node stream may fill the same buffer again for the next chunk, so
    // a chunk held on to is a window on what comes after it. `Buffer`'s
    // own `slice` is another such window, so the copy is made here.
    const encoder = new TextEncoder();
    const buffer = Buffer.alloc(2);
    async function* chunks(): AsyncIterable<Uint8Array> {
      buffer.set(encoder.encode('a\n'));
      yield buffer;
      buffer.set(encoder.encode('b\n'));
      yield buffer;
    }
    expect(await csvBytes(chunks())).toEqual(encoder.encode('a\nb\n'));
  });

  it('joins text with text and bytes with bytes, not each on its own', async () => {
    // A chunk may cut a surrogate pair in two just as it may cut a UTF-8
    // character in two, so text is joined as text. ExcelJS reads this
    // one right as well, through a stream in object mode (measured 4.4.0,
    // 2026-11-27).
    const encoder = new TextEncoder();
    const emoji = '😀';
    expect(await csvBytes([emoji[0]!, emoji[1]!, encoder.encode(',b\n')])).toBe(
      '😀,b\n',
    );
  });

  it('names bytes it cannot read as the text beside them', async () => {
    // Text has already been decoded by whoever made it, so there is no
    // mark left to spell the whole input by; bytes that say they are not
    // UTF-8 would come out as mojibake.
    await expect(
      csvBytes([new Uint8Array([0xff, 0xfe, 0x78, 0x00]), 'y\n']),
    ).rejects.toThrow(/bytes spelled in anything but UTF-8/);
    // And bytes that say nothing but are not UTF-8 either: the core
    // refuses a whole file of them, so a chunk of them is no different.
    await expect(
      csvBytes(['a,', new Uint8Array([0xff]), '\n']),
    ).rejects.toThrow(/these bytes are not UTF-8/);
  });

  it('takes the mark off the front and leaves every other one alone', async () => {
    const encoder = new TextEncoder();
    // Only the file's first bytes carry its mark.
    expect(await csvBytes([encoder.encode('\uFEFFa'), ',b\n'])).toBe('a,b\n');
    // Further in, U+FEFF is a character the file holds — reading it as a
    // mark would take it out of the field it sits in.
    expect(await csvBytes(['a,', encoder.encode('\uFEFFb\n')])).toBe(
      'a,\uFEFFb\n',
    );
  });
});

describe('the rows compat writes a csv from', () => {
  it('is not spread over a sheet of merged cells', () => {
    const ws = new Workbook().addSheet('S');
    ws.merge('A1:XFD1048576');
    expect(() => csvRows(ws)).toThrow(
      'the links and merges of "S" cover 17179869184 cells',
    );
  });

  /** Only the three things `csvRows` asks a sheet for. */
  const sheet = (
    hyperlinks: { ref: string; url?: string; tooltip?: string }[],
  ): CoreWorksheet =>
    ({
      cells: () => [{ row: 1, col: 1, value: { kind: 'string', value: 'a' } }],
      hyperlinks,
      merges: [],
    }) as unknown as CoreWorksheet;

  it('leaves a cell alone when its link has nowhere to go', () => {
    // A file may hold `<hyperlink ref="A1" tooltip="…"/>` — no address at
    // all. The core hands it over as it found it, and compat reads such a
    // cell as its own value, so the CSV says the same.
    expect(csvRows(sheet([{ ref: 'A1', tooltip: 'nowhere to go' }]))).toEqual([
      [{ kind: 'string', value: 'a' }],
    ]);
    expect(csvRows(sheet([{ ref: 'A1', url: 'https://example.com' }]))).toEqual(
      [[{ kind: 'string', value: 'https://example.com' }]],
    );
  });
});
