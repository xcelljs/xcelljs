# Moving from ExcelJS

`@xcelljs/compat` is the ExcelJS 4.4.0 API on top of xcelljs. For most code the
import is the whole change:

```diff
-import ExcelJS from 'exceljs';
+import ExcelJS from '@xcelljs/compat';
```

`import { Workbook } from '@xcelljs/compat'` works too. Install it with
`npm install @xcelljs/compat`.

Two rules explain nearly everything on this page:

- **What compat cannot do, it refuses.** It throws an error naming the member or
  the option rather than ignoring it, and leaves the workbook as it was.
- **Where ExcelJS would write a file that Excel repairs, or lose what a file held,
  compat does not follow it.**

- [Before you start](#before-you-start)
- [Changing the imports](#changing-the-imports)
- [What to change by hand](#what-to-change-by-hand)
- [What works](#what-works)
- [How many tests of ExcelJS pass](#how-many-tests-of-exceljs-pass)
- [What it refuses](#what-it-refuses)
- [What behaves differently](#what-behaves-differently)
- [Files ExcelJS has written](#files-exceljs-has-written)
- [On to xcelljs itself](#on-to-xcelljs-itself)

## Before you start

- **Node.js 22.13 or later**, or a browser, Bun, Deno or an edge runtime. The
  package is ESM only; CommonJS code can still `require` it on those versions.
- **TypeScript 5.7 or later**, where you use it, and it has to read `exports`:
  `moduleResolution` must be `node16`, `nodenext` or `bundler`. With the old `node10`
  no import of compat is found.

## Changing the imports

`@xcelljs/codemod` does it for a whole project:

```bash
npx -p @xcelljs/codemod xcell-codemod src
npx -p @xcelljs/codemod xcell-codemod --check . # writes nothing; exits 1 if there is something to change
```

It changes the package name in `import`, `export … from`, `require`,
`require.resolve`, `import()` and JSDoc types, and nothing else in the file. What a
person should look at it leaves alone and reports with its line: paths inside the
package (`exceljs/dist/es5`), mocks (`jest.mock('exceljs')`), `declare module
'exceljs'` and paths put together at run time. `package.json` is yours to change.

## What to change by hand

**Bytes.** `writeBuffer()` gives a `Buffer` in Node.js, as ExcelJS does, and a `Uint8Array`
in a browser. The type says `Uint8Array` for both. In TypeScript, take the assertion out of
`Buffer.from(bytes as ArrayBuffer)`, which no longer compiles, and write `bytes as Buffer` to
call `bytes.toString('base64')`. A `Blob` takes the bytes as they are, `new Blob([bytes])`.

**Types.** Most typed code compiles as it is, with rows of an `interface` of your own too.
What a compiler stops at:

- `cell.row` and `cell.col` are a `number`. ExcelJS's types say `string`, and it gives a
  number too: `parseInt(cell.row)` becomes `cell.row`.
- What may not be there says so. `getTable('x')`, the `range.tl` of a
  picture and `dataValidation.formulae` can be `undefined`, and need a check or a `!`.
- A stream is a `Readable` or a `Writable`, not the bare `Stream` of Node.js.
- The sheet of a streaming writer is a `WorksheetWriter`, which has fewer methods than a
  `Worksheet`. A function that takes both says `Worksheet | WorksheetWriter`.
- `fillFormula` and `definedNames.remove` take a range as text only, and `visibility` of a
  view takes its three names rather than any `string`.

**Styles.** `cell.font.bold = true` changes the cell, as in ExcelJS, and **only** that cell.
ExcelJS changes every cell holding the same object, which after reading a file is every
cell that looks alike; code that copies a style first to get around that can stay. The
cells of a [merged block](#cells-and-styles) do share theirs. `structuredClone` does not
take what you read; `JSON.parse(JSON.stringify(cell.font))` copies it.

Notes, rich text, data validations, views and filters change in place too, and each
change is written at once, so one the sheet cannot hold is refused on the line that
makes it. Three differences:

- **An object you read goes stale** once the same place is changed through another
  handle: changing it then throws. Read it again. An object you **assigned** is copied,
  so changing it afterwards does nothing.
- **A conditional format** can be added to or taken out of `ws.conditionalFormattings`.
  Changing one that stands before others is refused, since its rules would rank after
  them.
- **A `Date` read from a cell** is a copy: after `cell.value.setHours(0)`, assign it back.
  Pictures and the models of tables and workbooks are frozen.

**Identity.** `ws.getCell('A1') === ws.getCell('A1')` is false: a cell or a row is a
handle on a place, made each time. Both handles always show the same thing. Compare
addresses, not objects.

## What works

| Area                   | State                                                                                                                                             |
| ---------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------- |
| Files                  | `xlsx.readFile`, `writeFile`, `load`, `read`, `write` and `writeBuffer`                                                                           |
| Workbooks              | Properties, calculation properties, views, defined names, `eachSheet`, renaming, removing and ordering sheets (`ws.orderNo`); `model` can be read |
| Worksheets             | Properties, views, page setup, headers and footers, page breaks, protection, autofilter; `model` can be read, and assigned to a new sheet         |
| Rows and columns       | Values, sizes, hiding, grouping, `eachRow`, `eachCell`, `spliceRows`, `spliceColumns`, `insertRow(s)`, `duplicateRow`, `row.splice`               |
| Cells                  | Every value type, styles, merges, notes with their boxes, hyperlinks, names, data validation, shared and array formulas                           |
| Tables                 | Adding, reading, renaming and removing; rows and columns; totals and header rows; filter buttons; styles                                          |
| Conditional formatting | Adding, reading and removing, the Excel 2010 rules (`x14`) and every option of a data bar too                                                     |
| Pictures               | Over cells, behind the cells, with hyperlinks                                                                                                     |
| CSV                    | `readFile`, `writeFile`, `read`, `write`, `writeBuffer` with `map`, `dateFormats`, `dateFormat`, `parserOptions` and `formatterOptions`           |
| Streaming              | `stream.xlsx.WorkbookWriter` and `stream.xlsx.WorkbookReader`                                                                                     |

The examples of the ExcelJS README run as tests in this repository.

## How many tests of ExcelJS pass

Compat passes 203/269 of the tests ExcelJS 4.4.0 tests itself with (75.5%), and ExcelJS
passes them all. Left out of the count are 60 tests of classes inside ExcelJS, which are
not its API. The other 66 are:

| Tests | Why they fail                                                                                                                                            |
| ----- | -------------------------------------------------------------------------------------------------------------------------------------------------------- |
| 25    | Compat [refuses](#what-it-refuses) the value. ExcelJS drops or shortens it, or writes it for Excel to repair. 10 of them are one rotation of -91 degrees |
| 21    | The value is equal, and the test asks for the same object: a `Date`, a column, a style                                                                   |
| 9     | The same thing is refused, in other words                                                                                                                |
| 9     | The result is [another one](#what-behaves-differently): dates in a CSV, a colour of six digits                                                           |
| 1     | Compat does not have it yet: moving a table                                                                                                              |
| 1     | The test reads a field inside ExcelJS                                                                                                                    |

Each is listed with its reason in
[`known-failures.json`](https://github.com/xcelljs/xcelljs/blob/main/scripts/exceljs-suite/known-failures.json),
and every pull request runs them again. `pnpm exceljs:suite` does so in the repository.

## What it refuses

**Members.** Each throws, on reading as on assigning:

| On                | Members                                                                                                                                                | Instead                                                                                 |
| ----------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------- |
| Workbook          | assigning `model` or `media`, `clearThemes`                                                                                                            | Change the parts you mean; add pictures with `addImage`                                 |
| Row               | `destroy`, `getCellEx`                                                                                                                                 | `ws.spliceRows`, `getCell`                                                              |
| Cell              | `destroy`, `unmerge`                                                                                                                                   | Set `value` to `null`; `ws.unMergeCells` for the whole block                            |
| `ws.pageSetup`    | `rowBreaks`, `colBreaks`                                                                                                                               | `row.addPageBreak()`                                                                    |
| `wb.definedNames` | `getMatrix`, `normaliseMatrix`                                                                                                                         | `getRanges`, `forEach`                                                                  |
| Table             | `cacheState`, `store`, `load`, `validate`; assigning `ref`, `tableRef`, `displayName` or `model`, or `rows`, `columns` or `style`, which ExcelJS loses | `commit()`, and the members for rows, columns, names and style. A table cannot be moved |
| Table column      | assigning `style`                                                                                                                                      | Give `style` in the columns of `addTable`                                               |
| Streaming writer  | `addStyles`, `addThemes`, `addOfficeRels`, `addContentTypes`, `addApp`, `addCore`, `addSharedStrings`, `addWorkbookRels`, `addWorkbook`                | Nothing: they are steps of ExcelJS's own `commit()`                                     |
| Its worksheet     | `destroy`, `model`, `stream`                                                                                                                           | `commit()`                                                                              |
| Streaming reader  | `styles`; its worksheet's `destroy`                                                                                                                    | The styles of the cells (`styles: 'cache'`)                                             |

**Options and values:**

- `addWorksheet` takes `properties`, `views`, `pageSetup`, `headerFooter` and `state`;
  others are refused.
- `copy.model = { ...ws.model, name: 'copy' }` fills a **new** sheet; one that holds
  something, and a key no model has, are refused, and then nothing of the model is
  written. Merges come along without `mergeCells`, and so do page breaks and the borders
  of merged cells, which ExcelJS loses. As in ExcelJS, `state` is not taken. A table
  needs a new name: `tables: ws.model.tables.map((t) => ({ ...t, name, displayName: name }))`.
- A row of a table longer than the table is wide, and a column before its first one.
- Switching the totals row or the header row of a table in the same `commit()` as its
  rows or columns, or taking a column out along with other changes. Commit one, then the
  other.
- `ws.addImage(id, 'B2')`. For a picture at one cell give `{ tl, ext }`; a range
  covers two cells or more.
- Reading options other than `maxRows`, `maxCols`, `base64` and `ignoreNodes`, and the
  `limits` of xcelljs itself.
- A streaming writer takes no row style in `addRow`, and of `zip` no `comment` or
  `forceLocalTime`. As in ExcelJS, it has no `addTable`, `addImage` or `spliceRows`.
- A streaming reader takes no `sharedStrings: 'emit'`, which puts an index in a cell in
  place of its text. Say `'cache'`.
- `encoding` for `csv.readFile` and `csv.writeFile`, unless it is UTF-8.
- `escapeFormulas` for CSV, which only xcelljs itself has
  ([how](#csv)).
- Values no file can hold: `NaN` and `Infinity`, a `Date` that is none, text over 32,767
  characters or cut in the middle of an emoji, a sheet name over 31 characters, and an
  object with no JSON (one that holds itself or a `BigInt`).

**Edits that would break the file** are refused as well, where ExcelJS writes them:
merges that overlap, a value inside the range an array formula fills, a value in a
table's header that is not the column's name, removing a table that formulas name,
a formula with a parenthesis, a bracket or a quote left open.

## What behaves differently

### Files

- **A file can be named where there is a file system**: in `readFile` and
  `writeFile`, as the `filename` of a picture or a streaming writer, and to a
  streaming reader. In a browser that throws an error, which says what to use
  instead: the bytes or a stream.
- **`writeFile` keeps the file that is there** when the workbook cannot be written.
  ExcelJS has emptied it by then.
- **`ignoreNodes` leaves nothing out.** It is taken, and what it names is read and kept:
  a file read here is written back whole. ExcelJS leaves it out of the file it writes.
- **`addImage` reads the `filename` at once**, and throws if it is not there. ExcelJS
  reads it when the workbook is written.

### Rows, columns and sheets

- **Formulas follow.** Inserting, removing or splicing rows and columns moves what
  points at them, as Excel does: formulas, merges, data validation, conditional
  formats, notes, hyperlinks, tables, pictures, sparklines and defined names. ExcelJS
  moves the cells only, and a formula then reads the wrong one. If your code corrects formulas
  after a splice, take that out.
- **Renaming a sheet renames it in formulas**, and removing one leaves `#REF!`, as
  in Excel. ExcelJS leaves them pointing at a sheet that is not there.
- **Hiding a sheet leaves it hidden.** Excel shows one again where its tab is the one
  picked, and edits it together with the sheet you see where its tab was picked too, so
  another tab is picked for it. A workbook with every sheet hidden is refused when it is
  written. ExcelJS does neither.
- **Changing `ws.orderNo` moves the tab at once**, and what the file says by place moves
  with it. ExcelJS leaves the tab that is picked where it was, and Excel then opens two
  sheets picked together.
- `ws.columns` of an untouched sheet is `[]`, not `null`.

### Cells and styles

- **`cell.font` and the others say what the cell itself was given.** A part that is
  the workbook's default reads as `undefined`, whether or not the cell comes from a file.
- **The first cell of a shared formula cannot be given another formula or a value** while
  other cells read it. ExcelJS takes the write and then fails to save the workbook.
- **A colour has eight digits**, as in the file: `argb: 'FF0000'` is written, and reads,
  as `FFFF0000`. So is the `FFC0000` of ExcelJS's README, as `FFFC0000`, which is what
  Excel shows for it, and a `#` in front is dropped. Anything else, a name such as `red`
  too, is refused.
- **A control character in a text stays.** ExcelJS takes it out.
- **The rows of a table stay in place when its header row goes.** ExcelJS moves them up
  by one.
- **A table with no rows keeps one empty row**, as in Excel, which does not open the file
  ExcelJS writes for one. The first row you add takes its place. `addTable` refuses where
  something stands in the cells it would take.
- **Removing a table leaves its totals adding up the same cells**, by their addresses, as
  Excel's Convert to Range does. In ExcelJS they read `#REF!` from then on.
- **A picture with a size is held by one corner**: given `{ tl, ext }`, its `editAs` reads
  `oneCell` in a file that was read.
- **A data bar shows what you say.** ExcelJS writes nothing for
  `negativeBarColorSameAsPositive: true`, and Excel reads that as `false`. Of `minLength`
  and `maxLength` Excel keeps only 0 with 100; any others it reads as 10 and 90, whichever
  library wrote them.
- **The `numFmt` of a conditional format** reads as its code, `'0.00'`, not as
  `{ id, formatCode }`.
- **A conditional format over whole columns reads as the cells they hold**: `A:A` is
  `A1:A1048576`.
- **`row.font = …` reaches the cells the row has; `row.style = …` only those made
  later.** So it is in ExcelJS, for columns too.
- **An object that is no cell value is written as its JSON**, as in ExcelJS:
  `cell.value = { num: 7 }` saves the text `{"num":7}`. It reads as that text at once;
  ExcelJS gives the object back until the file is read again.
- **Formulas keep the spelling of the file** (`_xlfn.XLOOKUP`), as in ExcelJS. The
  core shows them as Excel does.
- **The cells of a block merged with `mergeCells` share their style**, as in ExcelJS:
  `B1.font = …` in a merged `A1:B1` changes `A1` too. They do not after
  `mergeCellsWithoutStyle`, after unmerging, or in a file that was read; assigning
  the whole `style` takes that one cell out.
- **Merging and unmerging** clear the cells the block covers and the styles they
  shared, as in ExcelJS. Growing a block with `cell.merge` clears those it takes in,
  too.

### What is written

- **Only what you say.** ExcelJS writes "Unknown" or its own name as the author when
  you give none; compat writes no author.
- **The file is checked first.** `writeBuffer` throws a `WriteError` for a file Excel
  would repair, or open with something missing. That is nearly always damage that was
  in the file you read, which ExcelJS would have dropped or passed on in silence.
  `writeBuffer({ check: 'fix' })` mends what can be mended, and `skip` lets a rule
  through by name. The options ExcelJS takes there (`useStyles` and others) have no
  effect.
- **What compat does not know, it keeps**: charts, pivot tables, macros and the rest
  of a file you read come out as they went in.
- **Conditional formats are numbered by their order**; the `priority` you give
  decides nothing.
- **The same data validation on cells side by side is written as one rule** over the
  range, as in ExcelJS. ExcelJS does so with a formula such as `ISNUMBER(A7)` too, and
  every cell but the first then checks another cell than you said. Compat joins rules only
  where each formula is a number, a literal list or an absolute reference (`$A$1:$A$9`),
  and writes one for each cell otherwise, for a name or a function too. Excel reads
  65,534 rules in a sheet, and a sheet holds no more before it is written either: over
  very many cells, give the range at once with `ws.dataValidations.add('B2:B20000', rule)`.

### CSV

- **Text stays text.** A field becomes a number only if writing the number gives the
  same text back, so `007`, `2.50`, `true` and `2026-11-27` stay as they are. Ask for
  dates with `dateFormats`, and for anything else with `map`.
- **Dates mean the day they say**, wherever the program runs. ExcelJS reads
  `27/11/2026` in Seoul as three in the afternoon of the 26th, UTC. When writing, give
  `dateUTC: false` for the time of the machine.
- **The bytes are what Excel reads**: a byte order mark, `\r\n`, `TRUE` and `FALSE`,
  and dates as `2026-11-27`.
- **A quote that is not closed properly is an error**, as in ExcelJS, and spaces around the
  quotes of a field are dropped, as there: `a, "b,c"` is `a` and `b,c`. The message names
  the row the quote was opened in. Up to 0.2.0 compat read such a file without an error,
  with several rows in one field. The core does not drop the spaces before an
  opening quote; give it `spaceBeforeQuote: true` to read as compat does.
- **Empty rows at the top stay.** ExcelJS loses the first of them.
- A CSV of values that others supplied should be written by the core, which can stop
  them from running as formulas:

```js
import { Workbook } from '@xcelljs/core';

const core = await Workbook.read(await wb.xlsx.writeBuffer());
const csv = core.sheet('Data').toCsv({ escapeFormulas: true });
```

- `csv.read` and `csv.write` hold the whole sheet. For a file too large for that, use
  `readCsvStream` and `CsvWriter` of `@xcelljs/core`.

### Streaming

- **`await row.commit()`** waits until the output has taken the row, which keeps
  memory flat. Without the `await` it works as in ExcelJS.
- **Errors arrive at the latest from `await wb.commit()`**, those of the output stream
  too.
- **Sheets are written one after another.** Rows for a sheet whose turn has not come
  wait in memory, so finish one sheet before starting the next.
- **What is committed is closed.** Setting views or columns after the first row has
  gone, or anything on a committed sheet, throws; ExcelJS drops it.
- Styles are always written, whatever `useStyles` says, and `zlib` and `store` of `zip` are
  taken and change nothing: the file holds the same either way.
- **The `entry` events come in the order things are read**, not the one the file holds them
  in, and the `rId` of a `hyperlink` event is the reading's own.

## Files ExcelJS has written

Some of them Excel cannot open, or repairs, or shows with something missing. The
command line finds those:

```bash
npx -p @xcelljs/cli xcell validate book.xlsx another.xlsx
npx -p @xcelljs/cli xcell validate --fix book.xlsx -o fixed.xlsx # mends what can be mended
```

Without `--fix` it exits with 0 when it finds nothing and 1 when it finds something.
**With `--fix` the code is about what is left**: 0 when `fixed.xlsx` was written, whatever
was found and mended on the way, and 1 when something cannot be mended, in which case
nothing is written. Either way, 2 means that the command was wrong or a file could not
be read or written.

Every rule was measured in Excel; `xcell validate --rules` lists them.

One thing it does not report: ExcelJS reads `<b val="0"/>`, which says "not bold", as
bold. A file that ExcelJS has read and written may hold bold text that was not bold
before.

## On to xcelljs itself

Compat is the way in, not the only way to stay. `wb.xcelljs` and `ws.core` are the
workbook and the sheet of the core, so code can move a sheet at a time.

`xcell-codemod --native src` rewrites the few calls that mean exactly the same on both
sides (`new Workbook()`, `addWorksheet`, `getWorksheet` with a name,
`xlsx.writeBuffer()`). A file with any other use stays on compat, and the places are
listed. The bytes are then a `Uint8Array` in Node.js too: for what only a `Buffer` does,
write `Buffer.from(bytes)`.

Cells are what differs most: the core reads a value as a tagged object
(`{ kind: 'number', value: 3 }`), takes dates only together with a time zone, and
merges a style into the one the cell has. The [README](../../README.md) shows it, and
[`llms.txt`](../../packages/xcelljs/llms.txt) says it in one page.
