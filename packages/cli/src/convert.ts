import type {
  CellValue,
  SheetReader,
  StreamedCell,
  StreamedRow,
} from '@xcelljs/core';

import type { Disk, Source, Target } from './disk';

import {
  CsvWriter,
  WorkbookReader,
  WorkbookWriter,
  canWriteEncoding,
  readCsvStream,
} from '@xcelljs/core';

/** The two shapes convert goes between, and what names them. */
const SPREADSHEET = new Set(['xlsx', 'xlsm']);
const SEPARATED = new Set(['csv', 'tsv']);

export function extensionOf(path: string): string {
  const dot = path.lastIndexOf('.');
  const slash = Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\'));
  return dot > slash ? path.slice(dot + 1).toLowerCase() : '';
}

/** Puts a `'` before each text field Excel would calculate. */
const ESCAPE = '--escape-formulas';
/** Drops the whitespace before a quote that opens a field. */
const SPACE = '--space-before-quote';

/** What `convert` was told to do, or the one thing wrong with it. */
interface Conversion {
  readonly from: string;
  readonly to: string;
  readonly sheet?: string;
  readonly encoding?: string;
  readonly delimiter?: string;
  readonly escapeFormulas?: boolean;
  readonly spaceBeforeQuote?: boolean;
}

/**
 * Reads the words after `convert`. Every option but two takes a value, and a
 * missing one is a mistake worth a word rather than a silent default.
 */
function conversion(args: readonly string[]): Conversion | string {
  const taking = new Map<
    string,
    Exclude<keyof Conversion, 'escapeFormulas' | 'spaceBeforeQuote'>
  >([
    ['-o', 'to'],
    ['--out', 'to'],
    ['--sheet', 'sheet'],
    ['--encoding', 'encoding'],
    ['--delimiter', 'delimiter'],
  ]);
  const given: Record<string, string> = {};
  const inputs: string[] = [];
  let escapeFormulas = false;
  let spaceBeforeQuote = false;
  for (let at = 0; at < args.length; at++) {
    // `--sheet=name` as well as `--sheet name`: the one way to name a tab
    // that is called what an option is.
    const [, named, inline] = /^(--[a-z]+)=(.*)$/su.exec(args[at]!) ?? [];
    const arg = named ?? args[at]!;
    const takes = taking.get(arg);
    if (takes !== undefined) {
      const value = inline ?? args[at + 1];
      // Another option's name is the next option, not this one's value:
      // taking it would quietly name a sheet `--encoding`. A value that
      // merely starts with `-` is allowed, because `--delimiter -` is a
      // delimiter and a file may be called `-o.csv`. So are `ESCAPE` and `SPACE`,
      // which a tab may be called.
      if (!value || (inline === undefined && taking.has(value)))
        return `${arg} needs a value`;
      given[takes] = value;
      if (inline === undefined) at += 1;
    } else if (args[at] === ESCAPE) escapeFormulas = true;
    else if (args[at] === SPACE) spaceBeforeQuote = true;
    else if (arg.startsWith('-')) return `unknown option "${args[at]!}"`;
    else inputs.push(arg);
  }
  if (inputs.length === 0) return 'give it a file to read';
  if (inputs.length > 1)
    return `it converts one file at a time, not ${String(inputs.length)}`;
  if (given['to'] === undefined) return 'say where to write it with -o';
  return {
    ...given,
    escapeFormulas,
    spaceBeforeQuote,
    from: inputs[0]!,
    to: given['to'],
  };
}

/**
 * `convert` is not a gate either: `0` when the file was written, `2` when
 * it was not. There is no `1`, because nothing here is a finding.
 */
export async function converting(
  args: readonly string[],
  out: (line: string) => void,
  disk: Disk,
): Promise<number> {
  const asked = conversion(args);
  if (typeof asked === 'string') {
    out(`xcell convert: ${asked}`);
    return 2;
  }
  const from = extensionOf(asked.from);
  const to = extensionOf(asked.to);
  const wrong = refusal(from, to, asked);
  if (wrong !== undefined) {
    out(`xcell convert: ${wrong}`);
    return 2;
  }

  const notes: string[] = [];
  try {
    const source = await disk.open(asked.from);
    try {
      if (SPREADSHEET.has(from))
        await toSeparated(source, to, asked, disk, notes);
      else await toSpreadsheet(source, from, asked, disk);
    } finally {
      await source.close();
    }
  } catch (error) {
    out(
      `xcell convert: ${error instanceof Error ? error.message : String(error)}`,
    );
    return 2;
  }
  out(`xcell convert: wrote ${asked.to}`);
  for (const line of notes) out(`xcell convert: ${line}`);
  return 0;
}

/** The one thing wrong with the pair of names, if anything is. */
function refusal(
  from: string,
  to: string,
  asked: Conversion,
): string | undefined {
  const kinds = [from, to].map((one) =>
    SPREADSHEET.has(one) ? 'workbook' : SEPARATED.has(one) ? 'separated' : '',
  );
  for (const [i, kind] of kinds.entries())
    if (kind === '')
      return `${JSON.stringify([asked.from, asked.to][i]!)} is not a name it knows: .xlsx, .xlsm, .csv or .tsv`;
  if (kinds[0] === kinds[1])
    return `both names are the same kind of file; there is nothing to convert`;
  // A CSV holds no macro, and a file called .xlsm that has none is a
  // file Excel will not open as it is named.
  if (to === 'xlsm') return 'a CSV has no macros to put in an .xlsm';
  // Reading takes any encoding this runtime decodes, so the name is
  // only held to what xcelljs writes when the CSV is the one written.
  if (
    SPREADSHEET.has(from) &&
    asked.encoding !== undefined &&
    !canWriteEncoding(asked.encoding)
  )
    return `it cannot write ${JSON.stringify(asked.encoding)}; it writes utf-8, utf-16le and cp949`;
  if (asked.escapeFormulas && SEPARATED.has(from))
    return `${ESCAPE} is for writing a CSV; a workbook keeps text as text`;
  if (asked.spaceBeforeQuote && SPREADSHEET.has(from))
    return `${SPACE} is for reading a CSV; a workbook has no quotes to open`;
  if (asked.delimiter !== undefined && [...asked.delimiter].length !== 1)
    return `the delimiter is one character, not ${JSON.stringify(asked.delimiter)}`;
  return undefined;
}

/**
 * Makes a file and puts it in place only once `fill` has written all of it,
 * so a file that cannot be converted leaves nothing half-written behind.
 */
async function save(
  disk: Disk,
  path: string,
  fill: (target: Target) => Promise<void>,
): Promise<void> {
  const target = await disk.create(path);
  try {
    await fill(target);
    await target.commit();
  } catch (error) {
    await target.discard();
    throw error;
  }
}

/** Runs what writes to `writer` beside what puts its bytes in the file. */
async function pump(
  writer: CsvWriter | WorkbookWriter,
  target: Target,
  produce: () => Promise<void>,
): Promise<void> {
  const making = produce().catch(async (error: unknown) => {
    // Ends the reading below, which would wait for more.
    await writer.abort(error);
    throw error;
  });
  const reader = writer.readable.getReader();
  const taking = (async () => {
    for (;;) {
      const { done, value } = await reader.read();
      if (done) return;
      await target.write(value);
    }
  })().catch((error: unknown) => {
    // Ends the making above, with the disk's own reason.
    reader.cancel(error).catch(() => undefined);
    throw error;
  });
  // Both have to be over before the file is touched again. Each hands the
  // other its error, so whichever is thrown is the one that came first.
  const ends = await Promise.allSettled([making, taking]);
  for (const end of ends) if (end.status === 'rejected') throw end.reason;
}

/** What has to be known about a sheet before its first line is written. */
interface Extent {
  /** The last column and the last row holding a cell, a styled one too. */
  readonly right: number;
  readonly bottom: number;
  /** Formulas the file has no result for. */
  readonly unsaved: number;
  /** Whether each row is below the one before it. */
  readonly inOrder: boolean;
}

/** A sheet's rows, from the first again each time it is called. */
type Row = Pick<StreamedRow, 'number' | 'cells' | 'values'>;
type Rows = () => AsyncIterable<Row> | Iterable<Row>;

async function measure(rows: Rows): Promise<Extent> {
  let right = 0;
  let bottom = 0;
  let unsaved = 0;
  let last = 0;
  let inOrder = true;
  for await (const { number, cells } of rows()) {
    if (number <= last) inOrder = false;
    last = number;
    if (cells.length === 0) continue;
    right = Math.max(right, cells[cells.length - 1]!.col);
    bottom = Math.max(bottom, number);
    for (const { value } of cells)
      if (value.kind === 'formula' && value.result === undefined) unsaved += 1;
  }
  return { right, bottom, unsaved, inOrder };
}

/**
 * The rows of a sheet that has them out of order, put in it, which takes
 * all of them in hand. A row written twice has the cells of both, the later of
 * a cell in both, as it does to `Workbook.read` and to Excel, which does not
 * write such a file; other programs may.
 */
async function sorted(rows: Rows): Promise<Rows> {
  const held = new Map<number, Map<number, StreamedCell>>();
  for await (const { number, cells } of rows()) {
    let row = held.get(number);
    if (row === undefined) held.set(number, (row = new Map()));
    for (const cell of cells) row.set(cell.col, cell);
  }
  const all = [...held]
    .sort(([a], [b]) => a - b)
    .map(([number, row]) => {
      const cells = [...row.values()].sort((a, b) => a.col - b.col);
      const values: CellValue[] = [];
      for (const { col, value } of cells) values[col - 1] = value;
      return { number, cells, values };
    });
  return () => all;
}

/**
 * Writes a workbook's chosen sheet as a CSV file. The sheet is read twice,
 * a row at a time: every line is as wide as the widest row, and the file
 * says which that is only by its rows.
 */
async function toSeparated(
  source: Source,
  to: string,
  asked: Conversion,
  disk: Disk,
  notes: string[],
): Promise<void> {
  const { sheets } = await WorkbookReader.open(source);
  if (sheets.length === 0) throw new Error('this workbook has no worksheet');
  const named = asked.sheet?.toLowerCase();
  const sheet =
    named === undefined
      ? only(sheets)
      : sheets.find((one) => one.name.toLowerCase() === named);
  if (sheet === undefined)
    throw new Error(
      `this workbook has no sheet called ${JSON.stringify(asked.sheet!)}; it has ${names(sheets)}`,
    );
  const options = {
    ...(asked.encoding === undefined ? {} : { encoding: asked.encoding }),
    ...separator(to, asked),
    escapeFormulas: asked.escapeFormulas === true,
  };
  let rows: Rows = () => sheet.rows();
  let extent = await measure(rows);
  if (!extent.inOrder) {
    rows = await sorted(rows);
    extent = await measure(rows);
  }
  const { right, bottom, unsaved } = extent;
  if (right * bottom > MAX_FIELDS)
    throw new Error(
      `the sheet's last cell is in row ${String(bottom)}, column ${String(right)}: ` +
        `${String(right * bottom)} CSV fields, and it writes up to ${String(MAX_FIELDS)}`,
    );
  // A CSV holds values, so a formula goes out as the result the file
  // has for it. One the file never saved a result for leaves an empty
  // field, and nothing else here would say so.
  if (unsaved > 0)
    notes.push(
      `${String(unsaved)} formula cell${unsaved === 1 ? '' : 's'} had no saved ` +
        'result and are empty in the CSV; open the file in Excel and save it ' +
        'to put the results in',
    );
  await save(disk, asked.to, async (target) => {
    const writer = new CsvWriter(options);
    await pump(writer, target, async () => {
      const blank = new Array<undefined>(right).fill(undefined);
      let next = 1;
      for await (const { number, values } of rows()) {
        // Past the last cell there are only rows with a height or a style.
        if (number > bottom) break;
        for (; next < number; next++) await writer.addRow(blank);
        await writer.addRow(blank.map((_, i) => values[i]));
        next += 1;
      }
      await writer.close();
    });
  });
}

/**
 * The fields a CSV is given. One cell in the last corner of a sheet makes
 * a file of a few KB one of 17 GB.
 */
const MAX_FIELDS = 2 ** 28;

/** The one worksheet, where there is only one to take without being told. */
function only(sheets: readonly SheetReader[]): SheetReader {
  if (sheets.length > 1)
    throw new Error(
      `a CSV holds one sheet and this workbook has ${String(sheets.length)}; name one with --sheet: ${names(sheets)}`,
    );
  return sheets[0]!;
}

function names(sheets: readonly SheetReader[]): string {
  return sheets.map((sheet) => JSON.stringify(sheet.name)).join(', ');
}

/**
 * Writes a CSV file as a workbook of one sheet, a row at a time. The cells
 * are those `Workbook.readCsv` gives: an empty field is no cell, and a line
 * of nothing else is no row.
 */
async function toSpreadsheet(
  source: Source,
  from: string,
  asked: Conversion,
  disk: Disk,
): Promise<void> {
  const rows = readCsvStream(pieces(source), {
    ...(asked.encoding === undefined ? {} : { encoding: asked.encoding }),
    ...separator(from, asked),
    spaceBeforeQuote: asked.spaceBeforeQuote === true,
  });
  const writer = new WorkbookWriter();
  const sheet = writer.addSheet(asked.sheet ?? 'Sheet1');
  await save(disk, asked.to, (target) =>
    pump(writer, target, async () => {
      let row = 0;
      for await (const values of rows) {
        row += 1;
        const cells = values.map((value) =>
          value.kind === 'empty' ? undefined : value,
        );
        if (cells.some((cell) => cell !== undefined))
          await sheet.addRow(cells, { row });
      }
      await writer.close();
    }),
  );
}

/** How much of a CSV file is read at once. */
const PIECE = 1 << 16;

async function* pieces(source: Source): AsyncGenerator<Uint8Array> {
  for (let at = 0; at < source.size; at += PIECE)
    yield await source.read(at, Math.min(PIECE, source.size - at));
}

/**
 * A `.tsv` file is tab-separated unless the command says otherwise. A
 * delimiter the command names also beats a `sep=` line inside the file,
 * which is the only way to overrule one; the file's own line still beats
 * what its name implies.
 */
function separator(
  extension: string,
  asked: Conversion,
): { delimiter?: string; delimiterFromFile?: boolean } {
  if (asked.delimiter !== undefined)
    return { delimiter: asked.delimiter, delimiterFromFile: false };
  return extension === 'tsv' ? { delimiter: '\t' } : {};
}
