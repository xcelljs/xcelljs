import type { Finding } from '../validate';
import type { XmlAttribute } from '../xml';
import type { ZipInput } from '../zip';

import { bind } from '../codec/bindings';
import { NS_MAIN, NS_MAIN_STRICT } from '../codec/namespace';
import { openWorkbookParts } from '../codec/spreadsheet';
import { MAX_ROWS, formatRange, parseAddress } from '../model/address';
import { OpcPackage } from '../opc';
import { Utf8Decoder } from '../util/bytes';
import { SpreadsheetError } from '../util/errors';
import { findingsIn } from '../validate/validate';
import { SaxParser } from '../xml';

/** What kind of sheet a tab holds, by the content type of its part. */
export type SheetKind = 'worksheet' | 'chartsheet' | 'dialogsheet' | 'other';

const KINDS: ReadonlyMap<string, SheetKind> = new Map([
  [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    'worksheet',
  ],
  [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml',
    'chartsheet',
  ],
  [
    'application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml',
    'dialogsheet',
  ],
]);

/** One tab of the workbook, as the file writes it. */
export interface SheetFacts {
  readonly name: string;
  readonly kind: SheetKind;
  readonly state: 'visible' | 'hidden' | 'veryHidden';
  /** The part the tab points at. */
  readonly part: string;
  /**
   * The range `<dimension>` claims, exactly as written. Producers may
   * write none, and one that disagrees with {@link used} is not by
   * itself a fault: Excel reads the cells. A tab with no cells at all
   * has none. (openpyxl writes `A1:H21` for cells that stop at G.)
   */
  readonly declared: string | undefined;
  /**
   * The range the `<c>` elements cover, counted while reading them.
   * Every cell the sheet lists counts, whether it holds a value or
   * only a style — that is what the file writes down. An element is a
   * cell by the namespace its prefix resolves to, so a file that binds
   * SpreadsheetML to more than one prefix is read whole. Undefined for
   * a sheet holding no cell, and for a kind that has none at all.
   */
  readonly used: string | undefined;
  /** How many `<row>` elements the sheet holds. */
  readonly rows: number;
}

/** One part of the package, whatever anything here makes of it. */
export interface PartFacts {
  readonly name: string;
  /**
   * What `[Content_Types].xml` says it is, or `undefined` where that
   * part names no type for it. Such a part is carried through like any
   * other, so it is listed rather than left out.
   */
  readonly contentType: string | undefined;
}

/** What one file holds. Every field says the file, not the model. */
export interface Inspection {
  readonly sheets: readonly SheetFacts[];
  /**
   * How many `<xf>` the styles part lists under `<cellXfs>`, counted
   * rather than read off the `count` attribute.
   */
  readonly cellFormats: number;
  /** Every part, by name. A part nothing here reads is carried through
   * untouched, so this is the package as it stands. */
  readonly parts: readonly PartFacts[];
  /** What `validate` says about the same file, unchanged. */
  readonly findings: readonly Finding[];
}

/**
 * Reads a workbook and says what is in it: the tabs, what range each
 * covers, how many cell formats the file lists, every part it carries,
 * and whatever `validate` has to say.
 *
 * Nothing here goes through the workbook model: the reader tidies what
 * it reads, so the model is the wrong place to ask what a file says.
 * The rows are walked one at a time and none is kept. Names are read
 * by the namespace a prefix resolves to, never by the prefix a
 * producer happened to pick, so a file that binds SpreadsheetML to
 * more than one prefix is read whole.
 */
export async function inspect(input: ZipInput): Promise<Inspection> {
  const pkg = await OpcPackage.open(input);
  const parts = await openWorkbookParts(pkg, { readOnly: true });

  const sheets: SheetFacts[] = [];
  for (const sheet of parts.sheets) {
    // A tab whose part names no type is placed by its relationship.
    const type = pkg.contentTypeOf(sheet.partName);
    const kind =
      (type === undefined ? undefined : KINDS.get(type)) ??
      (sheet.isWorksheet ? 'worksheet' : 'other');
    // A chartsheet and a dialog sheet have no `<dimension>` to read
    // and no cells to count, so neither is opened at all: one odd tab
    // should not be able to sink the whole file.
    const read = sheet.isWorksheet
      ? await readSheet(pkg, sheet.partName)
      : { declared: undefined, used: undefined, rows: 0 };
    sheets.push({
      name: sheet.entry.name,
      kind,
      state: sheet.entry.state,
      part: sheet.partName,
      declared: read.declared,
      used: read.used,
      rows: read.rows,
    });
  }

  return {
    sheets,
    cellFormats: parts.stylesName
      ? await countFormats(pkg, parts.stylesName)
      : 0,
    parts: pkg.partNames
      .map((name) => ({ name, contentType: pkg.contentTypeOf(name) }))
      // A package holds each name once, so there is no tie to settle.
      .sort((a, b) => (a.name < b.name ? -1 : 1)),
    // The package is already open, and an input may be a stream,
    // which is read once and then gone.
    findings: await findingsIn(pkg),
  };
}

/** The corners seen so far, as the cells are read. */
interface Corners {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/**
 * One pass over the sheet: what `<dimension>` claims and what the cells
 * cover, by walking the part. A `<row>` or `<c>` with no `r` follows
 * the one before it, and a cell's `r` gives only its column: the row
 * is the one its `<row>` says, which is how the codec reads it too.
 * No row is kept.
 */
async function readSheet(
  pkg: OpcPackage,
  part: string,
): Promise<{
  declared: string | undefined;
  used: string | undefined;
  rows: number;
}> {
  let declared: string | undefined;
  let corners: Corners | undefined;
  let rows = 0;
  let sheetData = 0;
  let row = 0;
  let col = 0;
  let inRow = 0;
  let seen = false;
  const scope = new Scope();
  const parser = new SaxParser({
    openTag(name, attributes) {
      const local = scope.open(name, attributes);
      if (scope.depth === 1) {
        if (local !== 'worksheet')
          throw new SpreadsheetError(`${name} is not a worksheet`);
        return;
      }
      if (scope.depth === 2 && sheetData === 0) {
        if (local === 'dimension')
          declared = attributes.find((one) => one.name === 'ref')?.value;
        else if (local === 'sheetData') {
          sheetData = scope.depth;
          seen = true;
        }
        return;
      }
      if (sheetData === 0) return;
      if (scope.depth === sheetData + 1) {
        // A `<row>` is the sheet's; anything else at this depth is
        // not, and nothing inside it is a cell of the sheet either.
        inRow = local === 'row' ? scope.depth : 0;
        if (inRow === 0) return;
        const r = attributes.find((one) => one.name === 'r')?.value;
        row = r === undefined ? row + 1 : Number(r);
        if (!Number.isInteger(row) || row < 1 || row > MAX_ROWS)
          throw new SpreadsheetError(`invalid row number: ${String(r)}`);
        col = 0;
        rows += 1;
      } else if (inRow > 0 && scope.depth === inRow + 1 && local === 'c') {
        const r = attributes.find((one) => one.name === 'r')?.value;
        if (r === undefined) col += 1;
        else {
          const address = parseAddress(r);
          if (!address)
            throw new SpreadsheetError(`invalid cell reference: ${r}`);
          // Only the column: the row a cell is on is the one its
          // `<row>` says, which is how the codec reads it too.
          col = address.col;
        }
        corners ??= { top: row, left: col, bottom: row, right: col };
        if (row < corners.top) corners.top = row;
        if (row > corners.bottom) corners.bottom = row;
        if (col < corners.left) corners.left = col;
        if (col > corners.right) corners.right = col;
      }
    },
    closeTag() {
      if (scope.depth === sheetData) sheetData = 0;
      if (scope.depth === inRow) inRow = 0;
      scope.close();
    },
  });
  const decoder = new Utf8Decoder();
  for await (const piece of await pkg.stream(part))
    parser.write(decoder.write(piece));
  parser.write(decoder.end());
  parser.end();
  if (!seen) throw new SpreadsheetError('worksheet has no <sheetData>');
  return { declared, used: corners && formatRange(corners), rows };
}

/** `<xf>` children of `<cellXfs>`, counted as the file lists them. */
async function countFormats(pkg: OpcPackage, part: string): Promise<number> {
  let formats = 0;
  let inside = 0;
  const scope = new Scope();
  const parser = new SaxParser({
    openTag(name, attributes) {
      const local = scope.open(name, attributes);
      if (local === 'cellXfs') inside = scope.depth;
      else if (inside > 0 && local === 'xf' && scope.depth === inside + 1)
        formats += 1;
    },
    closeTag() {
      if (scope.depth === inside) inside = 0;
      scope.close();
    },
  });
  const decoder = new Utf8Decoder();
  for await (const piece of await pkg.stream(part))
    parser.write(decoder.write(piece));
  parser.write(decoder.end());
  parser.end();
  return formats;
}

/**
 * How deep the walk is and what namespaces are bound here. A file may
 * bind SpreadsheetML to more than one prefix, or bind one part way
 * down, so an element is placed by the namespace its prefix resolves
 * to and never by the prefix itself.
 */
class Scope {
  depth = 0;
  private bound: ReadonlyMap<string, string> = new Map();
  private readonly stack: ReadonlyMap<string, string>[] = [];

  /** The SpreadsheetML local name, or `undefined` for anything else. */
  open(name: string, attributes: readonly XmlAttribute[]): string | undefined {
    this.stack.push(this.bound);
    this.bound = bind(this.bound, attributes);
    this.depth += 1;
    const colon = name.indexOf(':');
    const uri = this.bound.get(colon === -1 ? '' : name.slice(0, colon));
    if (uri !== NS_MAIN && uri !== NS_MAIN_STRICT) return undefined;
    return colon === -1 ? name : name.slice(colon + 1);
  }

  /** The parser closes a self-closing tag too, so this stays level. */
  close(): void {
    this.depth -= 1;
    this.bound = this.stack.pop()!;
  }
}
