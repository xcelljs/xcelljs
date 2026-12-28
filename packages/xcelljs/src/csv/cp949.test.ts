import { describe, expect, it } from 'vitest';

import {
  cp949Table,
  decodeCp949,
  encodeCp949,
  usesCp949Extension,
} from './cp949';

/**
 * Byte pairs taken from Python 3's `cp949` codec, which is Microsoft's
 * own table (2026-12-22). `갂` through `힣` are the CP949 extension, which
 * KS X 1001 has no code for and Node v24.23.0 does not decode.
 */
const ORACLE: readonly (readonly [string, string])[] = [
  ['A', '41'],
  ['가', 'b0a1'],
  ['한글', 'c7d1b1db'],
  ['漢', 'f9d3'],
  ['①', 'a8e7'],
  ['갂', '8141'],
  ['똠', '8c63'],
  ['펲', 'bc84'],
  ['뷁', '94ee'],
  ['힣', 'c652'],
];

function hex(bytes: Uint8Array): string {
  return [...bytes].map((byte) => byte.toString(16).padStart(2, '0')).join('');
}

describe('CP949', () => {
  it.each(ORACLE)(
    'writes %s as the bytes Microsoft gives it',
    (text, bytes) => {
      expect(hex(encodeCp949(text))).toBe(bytes);
    },
  );

  it.each(ORACLE)('reads the bytes of %s back', (text) => {
    expect(decodeCp949(encodeCp949(text))).toBe(text);
  });

  it('holds every modern Hangul syllable and nothing twice', () => {
    const table = cp949Table();
    for (let code = 0xac00; code <= 0xd7a3; code++)
      expect([code, table.has(String.fromCodePoint(code))]).toEqual([
        code,
        true,
      ]);
    expect(new Set(table.values()).size).toBe(table.size);
  });

  it('fills the extension rows where CP949 fills them', () => {
    // 8,822 syllables over rows 81–c6, in Unicode order: the first takes
    // the first pair of row 81 and the last the one that ends them. The
    // rows at a1 and past it hold the extension only below trail a1,
    // because from there on they are KS X 1001's own.
    expect(hex(encodeCp949('갂'))).toBe('8141');
    expect(hex(encodeCp949('힣'))).toBe('c652');
    // 17,048 pairs agree with Python 3's `cp949`; two of them are read
    // but not written, so the writing table is two short.
    expect(cp949Table().size).toBe(17046);
  });

  it('reads two Excel gets wrong, and will not write them', () => {
    // Microsoft put `€` at a2e6 and `®` at a2e7, but Excel 16.118 on
    // macOS drew both as U+FFFD opening a CP949 CSV that held them, while
    // `펲`, `힣`, `똠방각하` and `漢` in the same file came out right
    // (2026-12-22).
    expect(decodeCp949(new Uint8Array([0xa2, 0xe6, 0xa2, 0xe7]))).toBe('€®');
    for (const char of ['€', '®'])
      expect(() => encodeCp949(char)).toThrow(
        /CP949 has a code for .*but Excel 16\.118 read it as a replacement/,
      );
  });

  it('refuses a character CP949 has no code for, by name', () => {
    // `你` is a Chinese character KS X 1001 has no code for, though it
    // does have `漢`; hiragana and Greek it has.
    expect(() => encodeCp949('你')).toThrow(
      /CP949 has no code for "你" \(U\+4F60\)/,
    );
    expect(() => encodeCp949('😀')).toThrow(/U\+1F600/);
  });

  it('leaves out the private-use rows, which runtimes disagree about', () => {
    // Node maps c9 41 to U+E000, Python refuses it. A table that changed
    // with the runtime would write files another runtime cannot read.
    const table = cp949Table();
    for (const pair of table.values())
      expect([pair, pair >> 8]).not.toEqual([pair, 0xc9]);
    for (let code = 0xe000; code <= 0xe0bb; code++)
      expect([code, table.has(String.fromCodePoint(code))]).toEqual([
        code,
        false,
      ]);
  });

  it('reads every character in the table back as itself', () => {
    // Writing something the reader cannot read is the one failure a
    // converter must not have.
    for (const char of cp949Table().keys())
      expect([char, decodeCp949(encodeCp949(char))]).toEqual([char, char]);
  });

  it('tells a file that needs this table from one that does not', () => {
    // `TextDecoder` reads a file of KS X 1001 proper correctly and
    // faster, so only a file the Encoding Standard's index cannot
    // spell has to come through here.
    const held = (text: string) => usesCp949Extension(encodeCp949(text));
    expect(held('\ud55c\uae00, plain ASCII, 12.5')).toBe(false);
    expect(held('\u6f22\u2460\uffe6')).toBe(false);
    for (const char of ['\ud3b2', '\ud7a3', '\ub620', '\uac02'])
      expect([char, held(char)]).toEqual([char, true]);
    // The private-use rows, which this never writes.
    expect(usesCp949Extension(new Uint8Array([0xc9, 0xa1]))).toBe(true);
    expect(usesCp949Extension(new Uint8Array([0xfe, 0xa1]))).toBe(true);
    // And the two pairs the index has no character for, which a
    // `TextDecoder` would refuse. Both come up alone in a file.
    expect(usesCp949Extension(new Uint8Array([0xa2, 0xe6]))).toBe(true);
    expect(usesCp949Extension(new Uint8Array([0xa2, 0xe7]))).toBe(true);
    // A lead byte with nothing after it is not something to hand to
    // `TextDecoder` and hope for.
    expect(usesCp949Extension(new Uint8Array([0x61, 0xb0]))).toBe(true);
    // A trail byte is never read as a lead: `\uc774` is `c0 cc`, and `cc`
    // alone would look like one of rows 81\u2013c6.
    expect(usesCp949Extension(encodeCp949('\uc774'))).toBe(false);
  });

  it('leaves TextDecoder only bytes it reads as this table does', () => {
    // Which of the two reads a chunk depends on where the file was cut, so
    // they may not differ on anything either could be given. Node's gave
    // U+0080 for a lone 80 (v24.23.0, 2026-12-23).
    const attempt = (work: () => string) => {
      try {
        return work();
      } catch {
        return 'refused';
      }
    };
    const native = (bytes: Uint8Array) =>
      new TextDecoder('euc-kr', { fatal: true }).decode(bytes);
    const differ: string[] = [];
    for (let first = 0; first < 256; first++)
      for (let second = -1; second < 256; second++) {
        const bytes = Uint8Array.from(second < 0 ? [first] : [first, second]);
        if (usesCp949Extension(bytes)) continue;
        if (attempt(() => decodeCp949(bytes)) !== attempt(() => native(bytes)))
          differ.push([...bytes].map((byte) => byte.toString(16)).join(' '));
      }
    expect(differ).toEqual([]);
  });

  it('refuses bytes that are not CP949', () => {
    expect(() => decodeCp949(new Uint8Array([0xff, 0xff]))).toThrow(
      /not CP949: ff ff at byte 0/,
    );
    expect(() => decodeCp949(new Uint8Array([0x61, 0x81]))).toThrow(
      /81 ends the file with nothing after it/,
    );
  });
});
