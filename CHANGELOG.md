# Changelog

Changes that can break code written for an earlier version, from 0.3.0 on. Everything else
is on the [Releases page](https://github.com/xcelljs/xcelljs/releases).

## Unreleased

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
