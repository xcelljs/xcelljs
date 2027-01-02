# Changelog

Changes that can break code written for an earlier version, from 0.3.0 on. Everything else
is on the [Releases page](https://github.com/xcelljs/xcelljs/releases).

## 0.5.0

Most of these are in `@xcelljs/compat`, which now gives what ExcelJS 4.4.0 gives where it
gave something else. In the core:

- **Removing a table with a totals row leaves the totals** adding up the same cells by their
  addresses, where it was refused. A cell in the table that names it without a column, such
  as `ROWS(Sales)`, now stops the removal.
- **`ws.dataValidations` also lists the rules that read another sheet**, which Excel keeps
  apart from the others, so a file read may have more entries.

In compat:

- **`writeBuffer()`, `stream.read()` and a picture's `buffer` give a `Buffer` in Node.js**,
  where they gave a `Uint8Array`. It is one still, but `toString()` and a strict comparison
  tell them apart.
- **Options for reading a file do what they say.** `maxRows` and `maxCols` were dropped, and
  now refuse a file over them; an option compat does not know is refused.
- **Setting `ws.orderNo` moves the tab**, where it did nothing.
- **A change inside what a cell hands over reaches the sheet**: `cell.font.bold = true` threw
  in a module and was lost in a script. It is so for rows, columns, notes, views, data
  validations and conditional formats too.
- **A `null` written over the rest of a merge keeps the merged value**, which it emptied.
- **`eachCell` of a column hands over the cell of every row that holds something**, the
  empty ones too, and `ws.dimensions` leaves out empty cells at the edge.
- **`cell.text` of a boolean is `true`**, where it was `TRUE`, and of a date a formula gives
  the text of the `Date`. A date in a cell with no format gets `mm-dd-yy` with a time of day
  too.
- **Some values read otherwise.** A part of a format that was never given is `undefined`, not
  `null`; the first cell of a shared formula has `ref` and `shareType`; `ws.views` of a new
  sheet is `[]`; `tabColor` has only the keys it is given; a data bar has the fields of
  Excel 2010.
- **A row added to a table read from a file with one empty row takes that row.** It is how
  Excel keeps a table with no data. Up to 0.4.0 the row went below it.

## 0.4.0

- **The same data validation on cells side by side is written as one rule** over the range,
  where it was one for each cell. What each cell checks is the same, but a file read back
  has fewer entries in `ws.dataValidations`, each over more cells. Only rules whose formulas
  are numbers, literal lists or absolute references are joined; any other, and one read
  from a file, is written as before.
- **Taking a cell out of a rule such as `G2>Data!$B$2` is refused** where it would move the
  cell the rule counts from, as it was for `G2>$B$2`. Up to 0.3.0 the cells left went on to
  check another cell than before. This is so for conditional formats too.
- **The types need TypeScript 5.7 or later.** `write`, `toCsv`, `writeCsvBytes` and compat's
  `writeBuffer` say `Uint8Array<ArrayBuffer>`, which `new Blob([bytes])` takes without an
  assertion.

## 0.3.0

- **Reading a CSV refuses a quote that is not closed properly.** It throws an `XcellError`
  naming the row and the field the quote was opened in, where a quote is still open at the
  end of the file, or where anything but whitespace stands between a closing quote and the
  delimiter or the row end. Up to 0.2.0 such a file was read without an error, with several
  rows in one field. This is so for `CsvParser`, `Workbook.readCsv` and `readCsvStream`, for
  `csv.read` and `csv.readFile` of `@xcelljs/compat`, and for `xcell convert`, which exits
  with 2 and writes no file. There is no option for the old reading; `quote: false` reads
  every `"` as a character of its field.
- **Whitespace after a closing quote is dropped**, as in ExcelJS: `"A" ,b` is `A` and `b`.
  Up to 0.2.0 the first field was `A` with the space after it.
- **`@xcelljs/compat` drops whitespace before an opening quote too**, as ExcelJS does:
  `a, "b,c"` is `a` and `b,c`, where it was three fields. The core and `xcell convert` read
  it as before, unless given the new `spaceBeforeQuote: true` or `--space-before-quote`.
- `readCsvStream` gives every row before the one it refuses for its quotes, however the
  file was cut into chunks.
