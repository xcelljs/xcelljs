import { concatBytes } from '../util/bytes';
import { XcellError } from '../util/errors';
import { decodeCp949, encodeCp949, usesCp949Extension } from './cp949';

/**
 * How a CSV file's bytes are spelled. Reading takes any label
 * `TextDecoder` knows (`cp949`, `windows-1252`, …); writing takes the
 * three xcelljs can encode, under any of their names — `cp949` and `euc-kr`
 * are the same one.
 */
export type CsvEncoding = 'utf-8' | 'utf-16le' | 'utf-16be' | (string & {});
export type CsvWriteEncoding =
  'utf-8' | 'utf-16le' | 'euc-kr' | 'cp949' | (string & {});

/** The encodings {@link encodeCsv} writes, by their one name. */
const WRITABLE = new Set(['utf-8', 'utf-16le', 'euc-kr']);

/**
 * Whether xcelljs can write this encoding. The name is the caller's, so
 * it is normalized first: `cp949`, `CP949` and `euc-kr` are one encoding.
 */
export function canWriteEncoding(encoding: CsvEncoding): boolean {
  return WRITABLE.has(normalizeEncoding(encoding));
}

/** A byte-order mark and what it says the file is. */
const BOMS: readonly { bytes: readonly number[]; encoding: CsvEncoding }[] = [
  { bytes: [0xef, 0xbb, 0xbf], encoding: 'utf-8' },
  // UTF-16's two marks share their first byte with nothing else here.
  { bytes: [0xff, 0xfe], encoding: 'utf-16le' },
  { bytes: [0xfe, 0xff], encoding: 'utf-16be' },
];

/**
 * The encoding a file's first bytes declare, and how many of them the mark
 * takes. Without a mark there is nothing in the file that says, so UTF-8 is
 * assumed, and reading refuses bytes that are not UTF-8 rather
 * than handing back mojibake.
 *
 * Excel decides this differently: on a ko_KR Mac, 16.115 read a CSV with no
 * mark as CP949 and drew the Korean text in it as mojibake, while the same
 * text with a UTF-8 mark, as CP949, or as UTF-16LE with a mark all came out
 * right (2026-11-25). Following the reader's own system code page is not
 * something a library can do, so the encoding is named instead.
 */
export function detectCsvEncoding(bytes: Uint8Array): {
  encoding: CsvEncoding;
  bom: number;
} {
  for (const { bytes: mark, encoding } of BOMS)
    if (mark.every((byte, i) => bytes[i] === byte))
      return { encoding, bom: mark.length };
  return { encoding: 'utf-8', bom: 0 };
}

/**
 * The one name xcelljs compares encodings by. It takes the Encoding
 * Standard's own labels for the three it writes marks for, and the names
 * people call a few others by — Korean Windows files are usually called
 * CP949, which the standard spells `euc-kr`.
 */
export function normalizeEncoding(encoding: CsvEncoding): CsvEncoding {
  return (
    ALIASES.get(encoding.trim().toLowerCase()) ?? encoding.trim().toLowerCase()
  );
}

const ALIASES = new Map([
  ['utf8', 'utf-8'],
  ['unicode-1-1-utf-8', 'utf-8'],
  ['utf-16', 'utf-16le'],
  ['ucs-2', 'utf-16le'],
  ['unicode', 'utf-16le'],
  ['unicodefeff', 'utf-16le'],
  ['unicodefffe', 'utf-16be'],
  ['cp949', 'euc-kr'],
  ['ms949', 'euc-kr'],
  ['uhc', 'euc-kr'],
  ['windows-949', 'euc-kr'],
  ['korean', 'euc-kr'],
  ['cp1252', 'windows-1252'],
]);

/**
 * Whether this runtime's `euc-kr` decoder covers the CP949 extension. The
 * Encoding Standard maps `81 41` to `갂` (U+AC02); Node v24.22.2 reads the
 * two bytes one at a time instead and returns U+0081 and `A`, without
 * throwing even with `fatal: true` (2026-11-25), so the only way to find
 * out is to ask it.
 */
let koreanExtension: boolean | undefined;
function hasKoreanExtension(): boolean {
  // Asked with a decoder that replaces rather than throws, so the probe
  // has one answer to read; the label is known by the time this runs.
  koreanExtension ??=
    new TextDecoder('euc-kr').decode(new Uint8Array([0x81, 0x41])) === '\uac02';
  return koreanExtension;
}

/**
 * A decoder for `encoding`, which throws on bytes it cannot read. The label
 * is the Encoding Standard's (`euc-kr`, `windows-1252`, …), so an unknown
 * one, or one a runtime leaves out of its `TextDecoder`, is reported as
 * such.
 */
export function csvDecoder(encoding: CsvEncoding): TextDecoder {
  const label = normalizeEncoding(encoding);
  try {
    // The mark is taken off by the caller, which knows how long it is; a
    // further U+FEFF is content (as `utf8Decode` has it).
    return new TextDecoder(label, { fatal: true, ignoreBOM: true });
  } catch {
    throw new XcellError(
      `this runtime cannot decode ${JSON.stringify(encoding)}`,
    );
  }
}

/** Decodes a whole CSV file, dropping the byte-order mark it starts with. */
export function decodeCsv(bytes: Uint8Array, encoding?: CsvEncoding): string {
  const decoder = new CsvDecoder(encoding);
  return decoder.write(bytes) + decoder.end();
}

/**
 * Decodes a CSV file handed over a chunk at a time. A chunk may end
 * anywhere — inside the byte-order mark or inside a character — and the
 * text is the same as for the file in one piece. What a chunk leaves
 * unfinished is copied, so the buffer it came in may be used again.
 */
export class CsvDecoder {
  /** Bytes read that say nothing yet without the ones after them. */
  private held: Uint8Array = new Uint8Array(0);
  /** Bytes of the file before the ones being decoded. */
  private at = 0;
  private opened: { label: CsvEncoding; decoder: TextDecoder } | undefined;

  constructor(private readonly named?: CsvEncoding) {
    // A name this runtime cannot decode is refused before anything is read.
    if (named !== undefined) csvDecoder(named);
  }

  /**
   * The encoding the file is read in, by its one name. Unknown until the
   * first bytes have ruled a byte-order mark in or out.
   */
  get encoding(): CsvEncoding | undefined {
    return this.opened?.label;
  }

  write(bytes: Uint8Array): string {
    let rest = this.held.length > 0 ? concatBytes([this.held, bytes]) : bytes;
    if (this.opened === undefined) {
      if (mayBecomeMark(rest)) {
        this.held = new Uint8Array(rest);
        return '';
      }
      rest = this.open(rest);
    }
    // Korean is read a whole pair at a time, because the table below has
    // no memory of a lead byte the last chunk ended on.
    const whole =
      this.encoding === 'euc-kr' ? wholePairs(rest) : rest.byteLength;
    this.held = new Uint8Array(rest.subarray(whole));
    return this.decode(rest.subarray(0, whole), true);
  }

  /** The text of what was held back; refuses a character cut off by the end. */
  end(): string {
    const rest = this.opened === undefined ? this.open(this.held) : this.held;
    return this.decode(rest, false);
  }

  /** Settles the encoding, and gives the bytes after the file's own mark. */
  private open(bytes: Uint8Array): Uint8Array {
    const found = detectCsvEncoding(bytes);
    const label =
      this.named === undefined ? found.encoding : normalizeEncoding(this.named);
    this.opened = { label, decoder: csvDecoder(label) };
    // A mark is only the file's own when it is the one that encoding writes.
    this.at = label === found.encoding ? found.bom : 0;
    return bytes.subarray(this.at);
  }

  private decode(bytes: Uint8Array, more: boolean): string {
    const { label, decoder } = this.opened!;
    const at = this.at;
    this.at += bytes.byteLength;
    // A decoder without the extension reads an extension pair as two
    // characters and says nothing, so the text would come back wrong. The
    // table xcelljs builds to write CP949 reads these bytes instead: the
    // extension fills rows 81–c6, not only the lead bytes above EUC-KR
    // proper, so there is no cheaper way to tell bytes that need it from
    // ones that do not.
    if (
      label === 'euc-kr' &&
      !hasKoreanExtension() &&
      usesCp949Extension(bytes)
    )
      return decodeCp949(bytes, at);
    try {
      return decoder.decode(bytes, { stream: more });
    } catch {
      throw new XcellError(
        this.named === undefined
          ? 'this CSV is not UTF-8 and carries no byte-order mark; name its encoding'
          : `this CSV is not ${JSON.stringify(label)}`,
      );
    }
  }
}

/** Whether these first bytes are the start of a mark, but not all of one. */
function mayBecomeMark(bytes: Uint8Array): boolean {
  return BOMS.some(
    ({ bytes: mark }) =>
      bytes.length < mark.length && bytes.every((byte, i) => byte === mark[i]),
  );
}

/** How many of these CP949 bytes come before a lead byte with no trail. */
function wholePairs(bytes: Uint8Array): number {
  let at = 0;
  while (at < bytes.length) {
    const size = bytes[at]! < 0x81 ? 1 : 2;
    if (at + size > bytes.length) break;
    at += size;
  }
  return at;
}

/**
 * The bytes of a CSV file: the text, after the mark the encoding writes.
 * CP949 has no byte-order mark, so `bom` is off there unless it is asked
 * for, and asking for it is refused rather than quietly ignored.
 */
export function encodeCsv(
  text: string,
  encoding: CsvWriteEncoding,
  bom?: boolean,
): Uint8Array<ArrayBuffer> {
  const label = normalizeEncoding(encoding);
  if (!WRITABLE.has(label))
    throw new XcellError(
      `xcelljs cannot write ${JSON.stringify(encoding)}; it writes ` +
        `${[...WRITABLE].join(', ')}`,
    );
  if (label === 'euc-kr') {
    if (bom === true)
      throw new XcellError('CP949 has no byte-order mark to write');
    return encodeCp949(text);
  }
  if (label === 'utf-8') {
    const mark = bom ?? true;
    const body = new TextEncoder().encode(text);
    if (!mark) return body;
    const out = new Uint8Array(body.length + 3);
    out.set([0xef, 0xbb, 0xbf]);
    out.set(body, 3);
    return out;
  }
  // TextEncoder only writes UTF-8, so UTF-16LE is written out by hand.
  // Half a surrogate pair is U+FFFD, as TextEncoder has it: nothing could
  // read the file back otherwise.
  const whole = text.replace(/\p{Surrogate}/gu, '\uFFFD');
  const mark = bom ?? true;
  const out = new Uint8Array((whole.length + (mark ? 1 : 0)) * 2);
  const view = new DataView(out.buffer);
  let at = 0;
  if (mark) view.setUint16(at++ * 2, 0xfeff, true);
  for (let i = 0; i < whole.length; i++)
    view.setUint16(at++ * 2, whole.charCodeAt(i), true);
  return out;
}
