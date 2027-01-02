<img src="apps/docs/public/logo.svg" alt="" width="72">

# xcelljs

English | [한국어](README.ko.md)

[![npm](https://img.shields.io/npm/v/@xcelljs/core)](https://www.npmjs.com/package/@xcelljs/core)
[![CI](https://github.com/xcelljs/xcelljs/actions/workflows/ci.yml/badge.svg)](https://github.com/xcelljs/xcelljs/actions/workflows/ci.yml)
[![License](https://img.shields.io/badge/license-MIT-blue)](LICENSE)

**[Documentation](https://xcelljs.github.io/xcelljs/)** · **[Try it in the browser](https://xcelljs.github.io/xcelljs/demo)**

> [!NOTE]
> **This is an early release.** xcelljs has not had much testing in the field yet, which is why it is 0.x.
> The files it writes have been opened in Excel for Mac 16.118 and in Excel for Windows version 2612 (build
> 20729.20116). It becomes 1.0.0 once it has proved itself in real use. Until then a minor version may change the API.

Zero-dependency TypeScript library for reading, writing and streaming Excel workbooks — **without breaking them**.

**Coming from ExcelJS?** `@xcelljs/compat` has the ExcelJS 4.4.0 API, so for most code the import is the whole change,
and a codemod makes that change for you. See [Moving from ExcelJS](apps/docs/migration.md).

- **Excel only, done right** — xlsx / xlsm / xltx / xltm, plus CSV
- **Never lose data** — unmodelled parts are preserved on round-trip
- **Never emit a file Excel has to repair** — write-time validation
- **One model for streaming and in-memory** — the same cells, styles and references; a stream only goes forward, so rows already written cannot be edited
- **Zero dependencies** — nothing comes with it. `@xcelljs/compat` and `@xcelljs/cli` need only `@xcelljs/core`; the one exception is `@xcelljs/codemod`, a development tool that uses TypeScript to read your code
- **Runs anywhere** — Node.js, Bun, Deno, browsers and edge runtimes
- **Migrate from ExcelJS** — keep your code with `@xcelljs/compat`, and move to the new API when it suits you

## Compared with ExcelJS

|                                                       | xcelljs                        | ExcelJS 4.4.0  |
| ----------------------------------------------------- | ------------------------------ | -------------- |
| Charts, pivot tables and macros after an edit         | **kept**                       | lost           |
| Edits that break the file, such as overlapping tables | **refused**, with the cause    | written        |
| Packages installed                                    | **1**                          | 193            |
| Installed size                                        | **1.6 MB**                     | 35 MB          |
| In a browser, gzipped                                 | **165 KB** (read, edit, write) | 248 KB         |
| Streaming a million rows out                          | **8.7 s**, 193 MB of memory    | 18.5 s, 674 MB |
| Streaming a million rows in                           | **8.7 s**, 172 MB of memory    | 12.0 s, 341 MB |
| Streaming 100,000 rows out, no dates or formats       | 0.76 s, 109 MB of memory       | 0.80 s, 164 MB |
| Changing 20 cells of a styled workbook                | **147 ms**                     | 262 ms         |
| Building a styled workbook from nothing               | 175 ms                         | 165 ms         |

Times and memory are from one machine; [Benchmarks](apps/docs/benchmarks.md) says how all of this was measured and how to
run it yourself. ExcelJS has years of use behind it, which xcelljs does not.

## Installation

```bash
npm install @xcelljs/core
```

It is ESM only, and needs Node.js 22.13 or later (22.x, or 24 and up). CommonJS code can `require` it on those versions.

## Usage

```ts
import { Workbook } from '@xcelljs/core';

const wb = await Workbook.read(bytes); // Uint8Array, ArrayBuffer or Blob
const ws = wb.sheet('Sheet1')!;
ws.cell('A1').value = 'hello';
ws.cell('B2').style = { font: { bold: true } }; // only B2 changes
ws.cell('C3').setDate(new Date(), 'local'); // the time zone is always explicit
ws.row(1).height = 24;
ws.column('B').width = 30; // splits an existing <col> range, keeps the rest
ws.column('C').characters = 12; // the width Excel's own box shows (no +0.71 by hand)
ws.column('D').style = { numberFormat: 'yyyy-mm-dd' }; // new cells in D start with it
ws.merge('A1:C1'); // overlapping merges are refused, not written
ws.frozen = { rows: 1 }; // freeze the header row
ws.autoFilter = 'A1:D20';
ws.cell('E1').hyperlink = { url: 'https://example.com', tooltip: 'Docs' };
ws.cell('A1').note = { text: 'Checked by finance', author: 'Kim' }; // Excel note
ws.cell('A1').note = {
  text: 'Pinned',
  visible: true,
  box: { locked: true, inset: '2mm' },
}; // and its box
ws.addImage({ data: logoPng, at: 'H2', width: 120 }); // or at: 'H2:J8' to stretch over cells
ws.addImage({ data: logoPng, svg: logoSvg, at: 'H12' }); // Excel shows the SVG, as it writes one
ws.images[0].link; // set when the picture is linked to a file outside the workbook (no bytes to read)
ws.images[0].anchor; // 'group' for a picture in a group: the group's anchor, and its place in it
ws.cell('O1').formula = 'SORT(XLOOKUP(A2:A9, B:B, C:C))'; // stored as Excel does (_xlfn., dynamic array)
ws.addDataValidation('F2:F100', { type: 'list', values: ['Yes', 'No'] });
ws.setDataValidation('F2', { type: 'list', values: ['Maybe'] }); // replaces what covers F2
ws.checkDataValidation({ type: 'whole', formula1: 1, formula2: 9 }); // would it be refused?
ws.addConditionalFormat('B2:B100', [
  {
    type: 'cellIs',
    operator: 'greaterThan',
    formula1: 100,
    style: { font: { bold: true } },
  },
  { type: 'dataBar', color: { rgb: 'FF638EC6' } },
]);
ws.addTable({ name: 'Sales', ref: 'H1:J20' }); // column names from the header cells
ws.addTable({
  name: 'Totals',
  ref: 'L1:M21',
  totalsRow: true, // the last row of ref, as Excel's "Total Row" writes it
  columns: [
    { name: 'Item', totalsLabel: 'Total' },
    { name: 'Qty', totalsFunction: 'sum' }, // SUBTOTAL(109, Totals[Qty])
  ],
});
ws.renameTable('Sales', 'Revenue'); // formulas and defined names follow
ws.resizeTable('Revenue', 'H1:K30'); // a new column is named by its header cell,
//                                      a calculated column fills the new rows,
//                                      and a totals row moves to the last one
ws.renameTableColumn('Revenue', 'Column1', 'Qty'); // the header cell follows too
ws.setPageSetup({
  orientation: 'landscape',
  fitToPage: true,
  printTitles: { rows: '1' },
});
ws.setHeaderFooter({ oddFooter: '&CPage &P of &N' });
ws.protect({ password: 'secret', sort: true }); // Excel's salted SHA-512 hash
wb.defaultFont = { name: 'Arial', size: 10 };
const out = await wb.write(); // untouched parts are copied byte-for-byte
```

### Inserting and deleting rows and columns

```ts
const sheet = wb.sheet('Data')!;
sheet.insertRows(5, 2); // what points at the moved cells follows, on every sheet
sheet.deleteRows(9); // references to deleted cells become #REF!, as in Excel
sheet.insertColumns('C', 2); // the same for columns, with column widths
sheet.deleteColumns(4);
sheet.insertCopiedRows(10, 3, 2); // copies of rows 3–4 before row 10, formulas read from there (Excel's Insert Copied Cells)
sheet.insertCopiedColumns('H', 'C');
```

<!-- #region row-edits -->

It works as in Excel. These follow an insert or a delete:

- **formulas** on every sheet, defined names, merges, the autofilter, hyperlinks,
  notes and pictures;
- **data validations**, a dropdown whose list is on another sheet included, split where
  their cells come to read different things;
- **tables**: inserted columns become table columns (`Column1`, …), and references to
  deleted ones become `#REF!`;
- **conditional formats**, the Excel 2010 rules (`x14`) of `<extLst>` included, split
  in place where their cells come to read different things. `removeConditionalFormat`
  takes the Excel 2010 rules with it as well;
- **sparklines**, with what they read and their dates. One left reading nothing stays,
  empty;
- **charts** reading the sheet, with the points they had cached. One left reading
  nothing says `#REF!`;
- **pivot tables**: the range the cache reads, and a pivot on the sheet with its page
  fields. The cached records stay as they are until the pivot is refreshed;
- **form controls** (check boxes, drop downs, buttons), with the cells they are linked
  to;
- **page breaks, protected ranges and ignored errors**. A protected range takes in
  cells inserted inside it; an ignored error splits around them.

What cannot follow makes the edit throw, naming it, and nothing changes:

- slicers and other parts of `<extLst>` xcelljs does not model;
- a conditional format that would split while the sheet holds Excel 2010 rules (Excel
  declines that too), or whose cells or thresholds hold markup xcelljs does not model;
- an edit cutting through a pivot table (Excel refuses it too) or through several
  tables, and a pivot whose page fields xcelljs cannot place;
- page breaks reaching only part of the sheet, and page breaks, protected ranges or
  ignored errors that xcelljs does not model;
- the kinds of chart xcelljs does not read.

`insertCopiedRows` and `insertCopiedColumns` take along:

- cells, styles, merges, row or column properties, hyperlinks, data validations and
  notes;
- conditional formats, the Excel 2010 rules beside them included. A copied rule is
  judged from its new place and applied before the others. A copy landing inside its
  own rule, or right beside it, joins that rule instead, which grows and keeps its
  priority;
- pictures, shapes, groups and form controls drawn over any of the copied rows or
  columns, each one whole even if only a part of it is over them;
- sparklines drawn in them, in a group of their own;
- a whole table, as a new one named as Excel names it (`Sales3`); part of a table, as
  plain cells.

The autofilter and a protected range take in copies landing inside them; an ignored
error does not.

They refuse rows holding charts, shapes whose text is linked to a cell, or drawings
set not to move with their cells, and copies landing inside a chart's reference,
inside a conditional format that would grow over them without covering what is
copied, or inside a drawing that is itself being copied.

<!-- #endregion row-edits -->

### Ordering sheets

```ts
wb.moveSheet('Summary', 0); // the first tab; places count from 0
```

The names of a sheet, its print area and the tab a window has picked go with it. A move
that would turn a reference spanning sheets (`First:Last!A1`) round is refused.

### Copying sheets

```ts
const copy = wb.copySheet('Data'); // the last sheet, "Data (2)", as Excel's Move or Copy names it
copy.cell('B1').formula; // "'Data (2)'!A1+A1" where the original said "Data!A1+A1"
wb.copySheet('Data', 'Spare'); // or named as you like
```

<!-- #region sheet-copies -->

The copy takes:

- cells, styles, merges, row and column properties, views, hyperlinks, notes, data
  validations, conditional formats and page setup;
- tables, named as Excel names copies (`Sales3`), with the formulas naming them;
- pictures, shapes and groups, which share their images with the original;
- charts, reading from the copy, and pivot tables, reading the same cache as the
  original;
- sparklines, reading from the copy where they read the sheet itself;
- form controls, linked to the cells of the copy;
- the sheet's own defined names, the print area included, and a copy of each workbook
  name that refers to the sheet.

A copy of a copy counts on: `Data (2)` gives `Data (3)`. A sheet cannot be copied yet
if it has embedded objects, ActiveX controls, shapes whose text is linked to cells,
charts taking their numbers from another workbook, or pivot tables linked to slicers
or drawn by a pivot chart of the same sheet.

<!-- #endregion sheet-copies -->

### Streaming

```ts
import { WorkbookReader, WorkbookWriter } from '@xcelljs/core';

const writer = new WorkbookWriter(); // inline strings: memory stays flat
const done = writer.readable.pipeTo(destination); // consume while writing
const sheet = writer.addSheet('Data');
sheet.addTable({ name: 'Orders', ref: 'A1:B1001', columns: ['Name', 'Qty'] }); // header row written for you
sheet.note('A1', 'Exported nightly'); // kept until commit
for (const record of records) await sheet.addRow([record.name, record.qty]);
await writer.close();
await done;

const reader = await WorkbookReader.open(file); // Blob, File, bytes or a ReadableStream
for await (const row of reader.sheets[0].rows())
  console.log(row.number, row.cells);
const { merges, hyperlinks, dataValidations, tables, notes, images } =
  await reader.sheets[0].info();
```

### CSV

```ts
import { Workbook } from '@xcelljs/core';

// A field becomes a number only when writing it back gives the same text,
// so `007`, `12.50` and `=1+1` stay the strings the file held.
const wb = Workbook.readCsv(bytes, { sheetName: 'Data' }); // or text
const wb949 = Workbook.readCsv(bytes, { encoding: 'cp949' }); // else the BOM, else UTF-8

const csv = wb.sheets[0].toCsv(); // UTF-8 with a BOM, so Excel reads it right
wb.sheets[0].toCsv({ encoding: 'utf-16le' }); // tab-separated: Excel needs that
wb.sheets[0].toCsv({ encoding: 'cp949' }); // what Korean Windows reads; no BOM
wb.sheets[0].toCsvText({ escapeFormulas: true }); // opt in: `'` before `=1+1`
```

From the command line, either way round:

```bash
npx -p @xcelljs/cli xcell convert book.xlsx -o book.csv --encoding cp949
npx -p @xcelljs/cli xcell convert data.csv -o data.xlsx --sheet Data
npx -p @xcelljs/cli xcell convert book.xlsx -o book.csv --escape-formulas # `'` before `=1+1`
```

### Files you did not write

What a file holds is what its author put there. xcelljs opens no address, runs
no formula and passes values on as they are, so treat cell values, sheet names,
notes and hyperlinks as you would any user input:

- escape them before HTML, and bind them as parameters in SQL;
- check a hyperlink's scheme before making it a link (`javascript:` is read as
  it is) and its host before a server fetches it;
- turn on `escapeFormulas` for a CSV that somebody will open in Excel (the core and
  `xcell convert` have it, [`@xcelljs/compat` does not](SECURITY.md#what-comes-out)).

A server that converts uploads does work for whoever sends them. Ask who is
calling (and check for CSRF, if a cookie says so), cap the size of the request,
and lower the limits, whose defaults are for files as large as Excel makes:

```ts
const wb = await Workbook.read(upload, {
  limits: { maxTotalSize: 200 * 1024 ** 2, maxCells: 1_000_000 },
});
```

There is no time limit to set: read in a worker, and end the worker when it
takes too long. [SECURITY.md](SECURITY.md) lists every limit and says how to
report a vulnerability.

### Migrating from ExcelJS

`@xcelljs/compat` puts the ExcelJS API on top of the core, so the import path is
the change:

```js
import { Workbook } from '@xcelljs/compat';

const wb = new Workbook();
const ws = wb.addWorksheet('Data');
ws.columns = [
  { header: 'Id', key: 'id', width: 10 },
  { header: 'Name', key: 'name' },
];
ws.addRow({ id: 1, name: 'Jo' });
const bytes = await wb.xlsx.writeBuffer(); // a Buffer in Node.js, a Uint8Array in a browser
```

Of the tests ExcelJS 4.4.0 tests itself with, compat passes 201/269 (74.7%). Another 21 compare
objects where the values are equal, and 24 write something compat refuses.
[Moving from ExcelJS](apps/docs/migration.md) has the rest of them, and says what to change by hand,
what is still missing and where compat differs on purpose.

### For coding agents

[`llms.txt`](packages/xcelljs/llms.txt) ships with the package, at
`node_modules/@xcelljs/core/llms.txt`: how to create, read, edit, stream and check a
workbook, and where xcelljs differs from what one may expect. Its examples are run
by the tests.

## Packages

| Package                                | Description                                 |
| -------------------------------------- | ------------------------------------------- |
| [`@xcelljs/core`](packages/xcelljs)    | Core library                                |
| [`@xcelljs/cli`](packages/cli)         | `xcell` command: inspect, validate, convert |
| [`@xcelljs/compat`](packages/compat)   | ExcelJS-compatible API                      |
| [`@xcelljs/codemod`](packages/codemod) | Changes ExcelJS imports to compat           |

## What xcelljs does not do

- **Calculate formulas.** It writes them, moves their references and keeps the
  results Excel cached, but works none out.
- **Render**, or convert to PDF, HTML or other document formats such as Word.
- **Open encrypted files.** That may one day be a separate plugin.
- **Serve MCP.** Agents are better helped by good types and the `xcell` command.

Charts, pivot tables and macros are preserved and follow your edits where the
sections above say so, but xcelljs creates none and runs none.

## Roadmap

xcelljs becomes 1.0.0 once it has proved itself in real use. If a file goes wrong,
[please say so](CONTRIBUTING.md).

From 1.0 on, versions follow semver strictly. After it, if enough people ask:
reading legacy `.xls` as a separate package, then creating charts and pivot
tables, and `.xlsb` or `.ods`.

## Contributing

Bug reports need a file and the code that shows the problem:
see [CONTRIBUTING.md](CONTRIBUTING.md).

## Development

```bash
pnpm install
pnpm check   # format, lint, typecheck, test
pnpm build
pnpm docs:dev   # documentation and browser demo at http://localhost:7175/xcelljs/
```

## License

[MIT](LICENSE). [NOTICE](NOTICE) names what comes from ExcelJS.
