import { type ReadLimits, type ReadOptions, XcellError } from '@xcelljs/core';

import { type ReaderInput, bytesOf } from './input';
import { refuse } from './pending';

/** What `xlsx.load`, `read` and `readFile` take beside the file. */
export interface XlsxReadOptionsLike {
  /**
   * The elements ExcelJS leaves unread, and so out of the file it writes.
   * Taken and not followed: a workbook read here keeps everything in it.
   */
  ignoreNodes?: string[];
  /** How many rows one sheet may hold before the file is refused; 0 for any. */
  maxRows?: number;
  /** How many cells one row may hold before the file is refused; 0 for any. */
  maxCols?: number;
  /** Whether the file is given as base64 text. */
  base64?: boolean;
  /** The limits of xcelljs itself, which ExcelJS has not got. */
  limits?: Partial<ReadLimits>;
}

/** What a limit is called in the core, and in the error ExcelJS throws. */
const LIMITS = {
  maxRows: { core: 'maxRows', word: 'row' },
  maxCols: { core: 'maxRowCells', word: 'column' },
} as const;

/** The options as they were given, each read once. */
export interface XlsxReading {
  readonly base64: boolean;
  readonly core: ReadOptions;
  /** The error to throw for one the core reads the file with. */
  failure(error: unknown): unknown;
}

export function readXlsxOptions(
  options: XlsxReadOptionsLike | null | undefined,
): XlsxReading {
  const given = { ...options };
  refuse(
    given,
    ['ignoreNodes', 'maxRows', 'maxCols', 'base64', 'limits'],
    'the options for reading a file',
  );
  const limits: Partial<ReadLimits> = { ...given.limits };
  const told: string[] = [];
  for (const name of ['maxRows', 'maxCols'] as const) {
    const most = given[name];
    // ExcelJS takes 0, as saying nothing, for no limit.
    if (!most) continue;
    limits[LIMITS[name].core] = most;
    told.push(name);
  }
  return {
    base64: Boolean(given.base64),
    core: { limits },
    failure: (error) => {
      const message = error instanceof XcellError ? error.message : '';
      for (const name of ['maxRows', 'maxCols'] as const)
        if (
          told.includes(name) &&
          message.endsWith(`raise limits.${LIMITS[name].core}`)
        )
          // ExcelJS's own words, which code that tells this apart reads.
          return new XcellError(
            `Max ${LIMITS[name].word} count (${given[name]}) exceeded`,
            { cause: error },
          );
      return error;
    },
  };
}

/** The bytes of a file given as base64 text, or as the bytes of that text. */
export async function bytesOfBase64(
  input: ReaderInput | string,
): Promise<Uint8Array> {
  const text =
    typeof input === 'string'
      ? input
      : await new Response(
          (await bytesOf(input)) as Uint8Array<ArrayBuffer>,
        ).text();
  let decoded: string;
  try {
    // The spelling for URLs is taken too, as Node's `Buffer` takes it.
    decoded = atob(text.replace(/-/g, '+').replace(/_/g, '/'));
  } catch (error) {
    throw new XcellError(
      text.startsWith('data:')
        ? 'a file read with `base64` is the base64 text alone; take off the `data:` address before it, up to the comma'
        : 'a file read with `base64` is base64 text, and this is not',
      { cause: error },
    );
  }
  const bytes = new Uint8Array(decoded.length);
  for (let at = 0; at < bytes.length; at++) bytes[at] = decoded.charCodeAt(at);
  return bytes;
}
