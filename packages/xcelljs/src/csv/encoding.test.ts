import { describe, expect, it } from 'vitest';

import { utf8Encode } from '../util/bytes';
import { cp949Table } from './cp949';
import {
  canWriteEncoding,
  csvDecoder,
  decodeCsv,
  detectCsvEncoding,
  encodeCsv,
  normalizeEncoding,
} from './encoding';

const KR = '이름,값\n한글,10\n';

describe('CSV encodings', () => {
  it('reads the mark a file starts with', () => {
    expect(detectCsvEncoding(new Uint8Array([0xef, 0xbb, 0xbf, 0x61]))).toEqual(
      { encoding: 'utf-8', bom: 3 },
    );
    expect(detectCsvEncoding(new Uint8Array([0xff, 0xfe, 0x61, 0]))).toEqual({
      encoding: 'utf-16le',
      bom: 2,
    });
    expect(detectCsvEncoding(new Uint8Array([0xfe, 0xff, 0, 0x61]))).toEqual({
      encoding: 'utf-16be',
      bom: 2,
    });
    expect(detectCsvEncoding(utf8Encode('a,b'))).toEqual({
      encoding: 'utf-8',
      bom: 0,
    });
    expect(detectCsvEncoding(new Uint8Array([0xef]))).toEqual({
      encoding: 'utf-8',
      bom: 0,
    });
  });

  it('decodes what the mark says, and drops it', () => {
    expect(decodeCsv(encodeCsv(KR, 'utf-8', true))).toBe(KR);
    expect(decodeCsv(encodeCsv(KR, 'utf-8', false))).toBe(KR);
    expect(decodeCsv(encodeCsv(KR, 'utf-16le', true))).toBe(KR);
  });

  it('decodes the encoding it is given, over the mark', () => {
    // Excel 16.115 on a ko_KR Mac read a markless UTF-8 CSV as CP949
    // (2026-11-25); xcelljs has to be told instead.
    const cp949 = new Uint8Array([
      0xc0, 0xcc, 0xb8, 0xa7, 0x2c, 0xb0, 0xaa, 0x0a,
    ]);
    for (const label of ['cp949', 'CP949', 'euc-kr', 'windows-949'])
      expect(decodeCsv(cp949, label)).toBe('이름,값\n');
    // A mark that is not the named encoding's is content, not a mark.
    expect(decodeCsv(encodeCsv('a', 'utf-8', true), 'utf-16le')).toBe(
      '\u{bbef}\u{61bf}',
    );
  });

  it('takes off the file’s own mark and no more', () => {
    // A second U+FEFF is content, as it is everywhere else in xcelljs.
    const bytes = new Uint8Array([0xef, 0xbb, 0xbf, 0xef, 0xbb, 0xbf, 0x61]);
    expect(decodeCsv(bytes)).toBe('\uFEFFa');
  });

  it('refuses bytes it cannot read', () => {
    const bad = new Uint8Array([0x61, 0xff, 0x62]);
    expect(() => decodeCsv(bad)).toThrow(
      /not UTF-8 and carries no byte-order mark; name its encoding/,
    );
    expect(() => decodeCsv(bad, 'utf-8')).toThrow(/is not "utf-8"/);
  });

  it('reads an encoding by any of its names', () => {
    for (const label of ['utf-8', 'UTF-8', 'utf8', ' UTF8 '])
      expect([label, normalizeEncoding(label)]).toEqual([label, 'utf-8']);
    for (const label of ['utf-16le', 'UTF-16LE', 'utf-16', 'ucs-2', 'unicode'])
      expect([label, normalizeEncoding(label)]).toEqual([label, 'utf-16le']);
    for (const label of ['cp949', 'ms949', 'windows-949', 'korean'])
      expect([label, normalizeEncoding(label)]).toEqual([label, 'euc-kr']);
    expect(normalizeEncoding('unicodeFFFE')).toBe('utf-16be');
    expect(normalizeEncoding('cp1252')).toBe('windows-1252');
    // So a mark is taken off and a delimiter chosen whatever the name.
    const wide = encodeCsv('a', 'utf-16le', true);
    for (const label of ['utf-16le', 'UTF-16LE', 'utf-16'])
      expect([label, decodeCsv(wide, label)]).toEqual([label, 'a']);
  });

  it('reads CP949 bytes this runtime would drop', () => {
    // The Encoding Standard maps `81 41` to U+AC02; Node v24.23.0 reads
    // the bytes one at a time and returns U+0081 and `A`, without
    // throwing (2026-12-22). Whichever this runtime does, the file says
    // the same thing.
    expect(decodeCsv(new Uint8Array([0xc0, 0xcc, 0x0a]), 'cp949')).toBe('이\n');
    expect(decodeCsv(new Uint8Array([0x81, 0x41, 0x0a]), 'cp949')).toBe('갂\n');
  });

  it('reads back every character it writes in CP949', () => {
    // The bug this guards is in choosing the decoder, not in the table:
    // `decodeCsv` used to hand the file to `TextDecoder` unless a lead
    // byte in 81–a0 was in it, so `펲` (bc84) and `힣` (c652) were written
    // and then could not be read (measured 2026-12-22).
    for (const char of cp949Table().keys())
      expect([char, decodeCsv(encodeCsv(char, 'cp949'), 'cp949')]).toEqual([
        char,
        char,
      ]);
  });

  it('reads a pair the index lacks whatever else the file holds', () => {
    // Which decoder reads the file must not depend on the rest of it:
    // a CSV of `€` alone was refused while the same `€` beside `똠`
    // was read (measured 2026-12-22).
    for (const bytes of [
      [0xa2, 0xe6, 0x0a],
      [0xa2, 0xe7, 0x0a],
    ])
      expect(decodeCsv(new Uint8Array(bytes), 'cp949')).toHaveLength(2);
    expect(decodeCsv(new Uint8Array([0xa2, 0xe6, 0x0a]), 'cp949')).toBe('€\n');
  });

  it('still reads the private-use rows, which it will not write', () => {
    // Node maps c9 41 and fe a1; Python does not. Reading one costs
    // nothing, so a file that holds one is not refused.
    expect(decodeCsv(new Uint8Array([0xc9, 0xa1]), 'cp949')).toBe('\ue000');
    expect(cp949Table().has('\ue000')).toBe(false);
  });

  it('writes CP949, with no mark and no name but its own', () => {
    expect([...encodeCsv('갂', 'cp949')]).toEqual([0x81, 0x41]);
    expect([...encodeCsv('갂', 'EUC-KR')]).toEqual([0x81, 0x41]);
    expect(() => encodeCsv('a', 'cp949', true)).toThrow(
      /CP949 has no byte-order mark/,
    );
    // Asking for no mark is not asking for one, so it is not refused.
    expect([...encodeCsv('a', 'cp949', false)]).toEqual([0x61]);
  });

  it('refuses an encoding it cannot write instead of writing another', () => {
    // Every name but `utf-8` used to fall through to UTF-16LE, so
    // `utf8` and `euc-kr` alike came back as UTF-16 (measured
    // 2026-12-22).
    expect(() => encodeCsv('a', 'windows-1252')).toThrow(
      /cannot write "windows-1252"; it writes utf-8, utf-16le, euc-kr/,
    );
    expect([...encodeCsv('a', 'utf8')]).toEqual([0xef, 0xbb, 0xbf, 0x61]);
    expect([...encodeCsv('a', 'UTF-8', false)]).toEqual([0x61]);
  });

  it('says whether it can write an encoding, under any of its names', () => {
    for (const name of ['utf-8', 'UTF8', 'cp949', 'EUC-KR', 'utf-16'])
      expect([name, canWriteEncoding(name)]).toEqual([name, true]);
    for (const name of ['utf-16be', 'windows-1252', 'nonsense'])
      expect([name, canWriteEncoding(name)]).toEqual([name, false]);
  });

  it('says when a runtime cannot decode an encoding', () => {
    expect(() => csvDecoder('not-an-encoding')).toThrow(
      /cannot decode "not-an-encoding"/,
    );
  });

  it('writes the mark Excel needs, and takes it off again', () => {
    expect([...encodeCsv('a', 'utf-8', true)]).toEqual([
      0xef, 0xbb, 0xbf, 0x61,
    ]);
    expect([...encodeCsv('a', 'utf-8', false)]).toEqual([0x61]);
    expect([...encodeCsv('a', 'utf-16le', true)]).toEqual([
      0xff, 0xfe, 0x61, 0,
    ]);
    expect([...encodeCsv('a', 'utf-16le', false)]).toEqual([0x61, 0]);
  });

  it('writes a character outside the basic plane as a surrogate pair', () => {
    const bytes = encodeCsv('😀', 'utf-16le', false);
    expect([...bytes]).toEqual([0x3d, 0xd8, 0x00, 0xde]);
    expect(decodeCsv(bytes, 'utf-16le')).toBe('😀');
  });
});
