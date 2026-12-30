import type { OpcIssue, ZipInput } from './core';
import type { VariantName, Words } from './words';

import {
  OpcPackage,
  Workbook,
  ZipReader,
  bytesEqual,
  utf8Encode,
} from './core';

export interface PartInfo {
  readonly partName: string;
  readonly contentType: string | undefined;
  readonly method: number;
  readonly compressedSize: number;
  readonly uncompressedSize: number;
}

export interface LoadedWorkbook {
  readonly name: string;
  readonly size: number;
  readonly input: ZipInput;
  readonly pkg: OpcPackage;
  readonly zip: ZipReader;
  readonly parts: PartInfo[];
  readonly issues: OpcIssue[];
  readonly openMs: number;
}

export async function loadWorkbook(
  input: ZipInput,
  name: string,
  size: number,
): Promise<LoadedWorkbook> {
  const started = performance.now();
  const pkg = await OpcPackage.open(input);
  const openMs = performance.now() - started;
  const zip = await ZipReader.open(input);
  const parts = pkg.partNames.map((partName): PartInfo => {
    const entry = zip.get(partName.slice(1));
    return {
      partName,
      contentType: pkg.contentTypeOf(partName),
      method: entry?.method ?? 0,
      compressedSize: entry?.compressedSize ?? 0,
      uncompressedSize: entry?.uncompressedSize ?? 0,
    };
  });
  return {
    name,
    size,
    input,
    pkg,
    zip,
    parts,
    issues: await pkg.check(),
    openMs,
  };
}

export interface Assertion {
  readonly ok: boolean;
  readonly label: string;
  readonly detail?: string;
}

export interface RoundTripResult {
  readonly assertions: Assertion[];
  readonly output: Uint8Array;
  readonly writeMs: number;
}

/**
 * Writes the unmodified package and checks that every entry comes
 * back in the same order with the same compressed bytes, and the output is
 * deterministic.
 */
export async function roundTrip(
  workbook: LoadedWorkbook,
  words: Words,
): Promise<RoundTripResult> {
  const started = performance.now();
  const output = await workbook.pkg.write();
  const writeMs = performance.now() - started;
  const again = await workbook.pkg.write();
  const reread = await ZipReader.open(output);

  // xcelljs always writes [Content_Types].xml first; every other entry keeps its original position.
  const isTypes = (name: string) =>
    name.toLowerCase() === '[content_types].xml';
  const original = workbook.zip.entries.map((e) => e.name);
  const before = [
    ...original.filter(isTypes),
    ...original.filter((n) => !isTypes(n)),
  ];
  const after = reread.entries.map((e) => e.name);
  const typesMoved = !isTypes(original[0] ?? '');
  const sameOrder =
    before.length === after.length && before.every((n, i) => n === after[i]);

  const changed: string[] = [];
  for (const entry of workbook.zip.entries) {
    const copy = reread.get(entry.name);
    if (!copy) {
      changed.push(`${entry.name} (${words.missing})`);
      continue;
    }
    const [a, b] = await Promise.all([entry.raw(), copy.raw()]);
    if (a.method !== b.method || !bytesEqual(a.data, b.data))
      changed.push(entry.name);
  }

  const reopened = await OpcPackage.open(output);
  const contentChanged: string[] = [];
  for (const partName of workbook.pkg.partNames) {
    if (!reopened.has(partName)) {
      contentChanged.push(`${partName} (${words.missing})`);
      continue;
    }
    const [a, b] = await Promise.all([
      workbook.pkg.read(partName),
      reopened.read(partName),
    ]);
    if (!bytesEqual(a, b)) contentChanged.push(partName);
  }

  return {
    output,
    writeMs,
    assertions: [
      {
        ok: sameOrder,
        label: typesMoved
          ? words.sameOrderTypesFirst(before.length)
          : words.sameOrder(before.length),
        ...(sameOrder
          ? {}
          : {
              detail: `${words.before}: ${before.join(', ')}\n${words.after}: ${after.join(', ')}`,
            }),
      },
      {
        ok: changed.length === 0,
        label: words.sameBytes,
        ...(changed.length ? { detail: changed.join(', ') } : {}),
      },
      {
        ok: contentChanged.length === 0,
        label: words.sameContent(workbook.pkg.partNames.length),
        ...(contentChanged.length ? { detail: contentChanged.join(', ') } : {}),
      },
      {
        ok: bytesEqual(output, again),
        label: words.deterministic,
      },
    ],
  };
}

export interface Variant {
  readonly suffix: VariantName;
  build(input: ZipInput): Promise<Uint8Array<ArrayBuffer>>;
}

/** The files to open in Excel; `Words.variants` says what each one is. */
export const VARIANTS: Variant[] = [
  {
    suffix: '1-roundtrip',
    async build(input) {
      return (await OpcPackage.open(input)).write();
    },
  },
  {
    suffix: '2-part-added',
    async build(input) {
      const pkg = await OpcPackage.open(input);
      pkg.setPart(
        '/xcelljs/test.xml',
        utf8Encode('<xcelljs/>'),
        'application/xml',
      );
      return pkg.write();
    },
  },
  {
    suffix: '3-rels-rewritten',
    async build(input) {
      const pkg = await OpcPackage.open(input);
      if (pkg.has('/docProps/app.xml'))
        await pkg.removePart('/docProps/app.xml');
      return pkg.write();
    },
  },
  {
    suffix: '4-cells-edited',
    async build(input) {
      const workbook = await Workbook.read(input);
      editCells(workbook);
      return workbook.write();
    },
  },
  {
    suffix: '5-rows-columns',
    async build(input) {
      const workbook = await Workbook.read(input);
      editRowsAndColumns(workbook);
      return workbook.write();
    },
  },
];

/** The edit used by the "Rows and columns" check. */
export function editRowsAndColumns(workbook: Workbook): void {
  const sheet = workbook.sheets[0];
  if (!sheet) throw new Error('the workbook has no worksheet to edit');
  const below = Number(/\d+$/.exec(sheet.dimension ?? 'A0')![0]) + 2;
  sheet.column('B').width = 30;
  sheet.column('C').hidden = true;
  sheet.column('D').style = { numberFormat: 'yyyy-mm-dd' };
  // An empty cell in D: the new value takes the column's date format.
  sheet.cell(below, 4).value = {
    kind: 'date',
    value: {
      year: 2026,
      month: 11,
      day: 5,
      hour: 0,
      minute: 0,
      second: 0,
      millisecond: 0,
    },
  };
  sheet.row(below + 1).height = 40;
  sheet.cell(below + 1, 1).value = '40pt row';
  sheet.row(below + 2).outlineLevel = 1;
  sheet.row(below + 3).outlineLevel = 1;
  sheet.cell(below + 2, 1).value = 'grouped 1';
  sheet.cell(below + 3, 1).value = 'grouped 2';
}

/**
 * The edit used by the "Cells edited" check: touches value kinds, styles and
 * shared strings while avoiding formula cells.
 */
export function editCells(workbook: Workbook): void {
  const sheet = workbook.sheets[0];
  if (!sheet) throw new Error('the workbook has no worksheet to edit');
  const number = [...sheet.cells()].find(
    (cell) => cell.value.kind === 'number',
  );
  if (number && number.value.kind === 'number')
    number.value = number.value.value + 1000;
  const row = Number(/\d+$/.exec(sheet.dimension ?? 'A0')![0]) + 2;
  const text = sheet.cell(row, 1);
  text.value = 'xcelljs 편집 ✓';
  text.style = { font: { bold: true } };
  sheet.cell(row, 2).value = 12345.678;
  sheet.cell(row, 3).value = {
    kind: 'date',
    value: {
      year: 2026,
      month: 11,
      day: 5,
      hour: 9,
      minute: 30,
      second: 0,
      millisecond: 0,
    },
  };
  sheet.cell(row, 4).value = true;
  sheet.cell(row, 5).value = {
    kind: 'formula',
    formula: `B${row}*2`,
    result: { kind: 'number', value: 24691.356 },
  };
}

export function variantFileName(name: string, suffix: string): string {
  const dot = name.lastIndexOf('.');
  return dot === -1
    ? `${name}.${suffix}`
    : `${name.slice(0, dot)}.${suffix}${name.slice(dot)}`;
}
