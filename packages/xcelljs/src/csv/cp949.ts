import { XcellError } from '../util/errors';

/**
 * Reading and writing CP949, which the platform does not: `TextEncoder`
 * only writes UTF-8, and Node v24.23.0's `euc-kr` decoder reads an
 * extension pair as two characters without saying so (2026-12-22, see
 * `hasKoreanExtension` in `./encoding`).
 *
 * The table is not carried in the source. The bytes a character is written
 * as are asked of this runtime's own `euc-kr` decoder, one pair at a time,
 * and the Hangul that decoder leaves out is placed where CP949 places it:
 * the 8,822 syllables KS X 1001 has no code for, in Unicode order, filling
 * the rows below the KS X 1001 ones.
 *
 * Checked against Python 3's `cp949` codec, which is Microsoft's table:
 * all 17,048 pairs agree (2026-12-22). Two of them are written in below,
 * because this runtime's decoder has no character for either and so
 * cannot be asked; the rest it does give.
 *
 * Reading takes more than writing gives back. `a2e6` (`€`) and `a2e7`
 * (`®`) are read, because a file from Windows may hold them, but they
 * are not written: Excel 16.118 on macOS opened a CP949 CSV holding both
 * and drew each as U+FFFD, while `펲`, `힣`, `똠방각하` and `漢` in the same file
 * came out right (2026-12-22). A file the reader gets wrong without
 * saying so is worse than one it refuses to be given.
 *
 * The 188 private-use characters at rows `c9` and `fe` are read but not
 * written, for the same reason: a runtime may map them or not — Node
 * does, Python does not — so writing them would make the bytes depend on
 * where the file was written, while reading them costs nothing.
 */
/** A lead byte of the extension rows, and the trail bytes each row holds. */
const LOW_TRAILS = [
  ...range(0x41, 0x5b),
  ...range(0x61, 0x7b),
] as readonly number[];

function* range(from: number, to: number): Generator<number> {
  for (let byte = from; byte < to; byte++) yield byte;
}

const HANGUL_FIRST = 0xac00;
const HANGUL_LAST = 0xd7a3;

/** The rows CP949 leaves to whoever uses it; nobody agrees on them. */
const USER_DEFINED = new Set([0xc9, 0xfe]);

/**
 * Pairs Microsoft's table has that this runtime's decoder does not: it
 * gives U+FFFD for both, so the scan cannot find them. Read only — see
 * the Excel measurement above.
 */
const READ_ONLY: readonly (readonly [string, number])[] = [
  ['\u20ac', 0xa2e6],
  ['\u00ae', 0xa2e7],
];

let table: Map<string, number> | undefined;
let reverse: Map<number, string> | undefined;

/** Every character CP949 can hold, and the one pair it is written as. */
export function cp949Table(): ReadonlyMap<string, number> {
  if (table === undefined) build();
  return table!;
}

/** Every pair CP949 gives a meaning, and what it says. */
function byPair(): ReadonlyMap<number, string> {
  if (reverse === undefined) build();
  return reverse!;
}

/**
 * Both tables at once, because one scan answers both. What is read is
 * wider than what is written: the private-use rows and the two pairs
 * below are read where a file holds them, and never written.
 */
function build(): void {
  const written = new Map<string, number>();
  const read = new Map<number, string>();
  const ks = new Set<string>();
  for (let lead = 0x81; lead <= 0xfe; lead++)
    for (let trail = 0x41; trail <= 0xfe; trail++) {
      // One pair at a time: a decoder without the extension reads an
      // extension pair as two characters, and decoding a whole row at
      // once would then put every later character at the wrong pair.
      const text = new TextDecoder('euc-kr').decode(
        new Uint8Array([lead, trail]),
      );
      if (text.length !== 1 || text === '\ufffd') continue;
      const pair = (lead << 8) | trail;
      read.set(pair, text);
      if (USER_DEFINED.has(lead)) continue;
      // No character has two pairs in this table: 8,412 pairs, 8,412
      // characters on Node v24.23.0 (2026-12-22), so nothing is lost
      // by letting a later pair stand.
      written.set(text, pair);
      if (lead >= 0xa1 && trail >= 0xa1 && isHangul(text)) ks.add(text);
    }
  fillExtension(written, ks);
  for (const [char, pair] of READ_ONLY) read.set(pair, char);
  // A runtime whose decoder does know these would have put them in the
  // writing table above, and then the bytes would depend on the runtime.
  for (const [char] of READ_ONLY) written.delete(char);
  for (const [char, pair] of written) read.set(pair, char);
  table = written;
  reverse = read;
}

/**
 * Whether any pair in `bytes` is one the Encoding Standard's `euc-kr`
 * index leaves out — the CP949 extension and the private-use rows.
 * Bytes with none of them mean the same to `TextDecoder`, which reads
 * it about a third faster than the loop below (4.5 MB, 2026-12-22).
 *
 * The pairs are walked the way a decoder walks them, a lead byte taking
 * its trail with it: looking at bytes one at a time would call a trail
 * byte a lead and answer about a pair that is not there.
 */
export function usesCp949Extension(bytes: Uint8Array): boolean {
  for (let at = 0; at < bytes.length; at++) {
    const lead = bytes[at]!;
    // No character of either encoding. Node's decoder gives U+0080 for it
    // all the same (v24.23.0, 2026-12-23), where the Encoding Standard and
    // the table refuse it.
    if (lead === 0x80) return true;
    if (lead < 0x80) continue;
    const trail = bytes[at + 1];
    at += 1;
    if (trail === undefined) return true;
    // The extension fills rows 81–c6 below trail a1, and all of rows
    // 81–a0; c9 and fe are the rows CP949 leaves to its users.
    if (lead === 0xc9 || lead === 0xfe) return true;
    if (lead <= 0xc6 && (lead < 0xa1 || trail < 0xa1)) return true;
    // And the pairs written in by hand, which the index has no
    // character for: a file holding one and nothing else would
    // otherwise go to a decoder that refuses it.
    if (READ_ONLY.some(([, pair]) => pair === ((lead << 8) | trail)))
      return true;
  }
  return false;
}

/**
 * The text of CP949 bytes, read with the table above rather than with
 * `TextDecoder`. A runtime whose `euc-kr` decoder leaves the extension
 * out reads `\x81\x41` as two characters and says nothing, so the file
 * would come back wrong; this reads it as the one syllable it is.
 * `from` is how far into its file the first of these bytes is, for the
 * refusal to name the right one.
 */
export function decodeCp949(bytes: Uint8Array, from = 0): string {
  const pairs = byPair();
  let out = '';
  for (let at = 0; at < bytes.length; at++) {
    const lead = bytes[at]!;
    if (lead < 0x80) {
      out += String.fromCharCode(lead);
      continue;
    }
    if (lead === 0x80)
      throw new XcellError(
        `these bytes are not CP949: 80 at byte ${String(from + at)}`,
      );
    const trail = bytes[at + 1];
    const char =
      trail === undefined ? undefined : pairs.get((lead << 8) | trail);
    if (char === undefined)
      throw new XcellError(
        `these bytes are not CP949: ${lead.toString(16).padStart(2, '0')}` +
          (trail === undefined
            ? ' ends the file with nothing after it'
            : ` ${trail.toString(16).padStart(2, '0')} at byte ${String(from + at)}`),
      );
    out += char;
    at += 1;
  }
  return out;
}

function isHangul(text: string): boolean {
  const code = text.codePointAt(0)!;
  return code >= HANGUL_FIRST && code <= HANGUL_LAST;
}

/**
 * The syllables KS X 1001 has no code for, placed as CP949 places them.
 * A runtime that decodes the extension itself has already put them at
 * these very pairs, so writing them again changes nothing.
 */
function fillExtension(built: Map<string, number>, ks: ReadonlySet<string>) {
  let at = 0;
  const slots: number[] = [];
  for (let lead = 0x81; lead <= 0xc6; lead++)
    for (const trail of [
      ...LOW_TRAILS,
      // A row at or past `a1` has the KS X 1001 characters from `a1` on,
      // so only the trail bytes below that are the extension's.
      ...range(0x81, lead < 0xa1 ? 0xff : 0xa1),
    ])
      slots.push((lead << 8) | trail);
  for (let code = HANGUL_FIRST; code <= HANGUL_LAST; code++) {
    const syllable = String.fromCodePoint(code);
    if (ks.has(syllable)) continue;
    built.set(syllable, slots[at++]!);
  }
}

/**
 * The bytes of `text` in CP949. A character CP949 has no code for is
 * refused by name: writing `?` in its place would hand back a file that
 * says something else without saying so.
 */
export function encodeCp949(text: string): Uint8Array<ArrayBuffer> {
  const pairs = cp949Table();
  const out: number[] = [];
  for (const char of text) {
    const code = char.codePointAt(0)!;
    if (code < 0x80) {
      out.push(code);
      continue;
    }
    const pair = pairs.get(char);
    if (pair === undefined) {
      const spelled = `${JSON.stringify(char)} (U+${code
        .toString(16)
        .toUpperCase()
        .padStart(4, '0')})`;
      throw new XcellError(
        READ_ONLY.some(([one]) => one === char)
          ? `CP949 has a code for ${spelled}, but Excel 16.118 read it as ` +
              'a replacement character; write the file as UTF-8 instead'
          : `CP949 has no code for ${spelled}; write the file as UTF-8 instead`,
      );
    }
    out.push(pair >> 8, pair & 0xff);
  }
  return new Uint8Array(out);
}
