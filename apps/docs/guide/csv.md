# CSV

## A whole file

`wb` is a workbook with a sheet called `Data`.

```ts
import { Workbook } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#csv{ts}

`toCsv` gives bytes, and `toCsvText` a string. Unless you say otherwise the bytes are
UTF-8 with a byte order mark (BOM), without which Excel may misread text that is not
ASCII. `bom: false` leaves it out.

**Reading does not change the text of a field.** It becomes a number only when writing
that number gives the same text back, so `007`, `12.50` and `=1+1` stay strings.

**A quote that is not closed properly is an error**, because the rows after it would run
together into one field. The message names the row and the field the quote was opened in.
Rows are counted as they are read: a field of two lines is in one row, and a `sep=` line
is none. Spaces after a closing quote are dropped, so `"A" ,b` is `A` and `b`. A `"`
inside a field that did not start with one, as in `5" pipe`, is a character like any
other, and with `quote: false` every `"` is.

**For a file with spaces after its commas, set `spaceBeforeQuote: true`.** Then `a, "b,c"`
is `a` and `b,c`. Without it a field with a space before the quote does not start with
one, and that line is three fields. The space in `a, b` is kept either way.

**Turn on `escapeFormulas` when the values came from other people.** Excel calculates
a field that says `=1+1`. With this option it is written with a `'` before it.

Other encodings:

- `encoding: 'cp949'` reads and writes what Korean Windows uses. It has no BOM, so say
  `cp949` when you read the file back too.
- `encoding: 'utf-16le'` is written with a BOM, and with tabs between fields, as Excel
  needs.

## A row at a time

```ts
import { CsvWriter, readCsvStream } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#csv-stream{ts}

`input` is text, bytes, a `Blob` or a stream, and `destination` is where the file goes: a
`WritableStream`, or `Writable.toWeb(createWriteStream('data.csv'))` in Node.js. As with
a workbook, something must read `writer.readable` while you write.

To convert files without writing code, see [the command line](cli.md).
