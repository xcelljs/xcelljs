# Security

## Reporting a vulnerability

Please do not open a public issue. On this repository's page on GitHub, open the
**Security** tab and choose **Report a vulnerability**. What you send is not public.

Tell us what happens, on which version and runtime, and attach the smallest file
and code that show it. If the file is private, say so and describe how to build
one like it instead.

xcelljs is maintained by few people, so we promise no deadline. We tell you
whether we could reproduce it, fix it before talking about it in public, and
credit you in the advisory unless you would rather we did not.

Before 1.0, only the latest release gets fixes.

## What counts

A workbook is untrusted input. These are vulnerabilities, whatever the file:

- reading, validating, editing or writing it never ends, crashes the process, or
  takes time or memory far out of proportion to the file and the limits in force;
- xcelljs fetches an address, runs code, or reads or writes a file it was not
  given;
- text from a file or a caller breaks out of its place in what xcelljs writes:
  XML markup, a part outside the package, or a formula in a CSV written with
  `escapeFormulas`;
- the `xcell` command acts on a control character a file put in its output.

These are not:

- an error thrown for a broken or hostile file: that is how one is refused;
- values passed on as the file has them, such as a `javascript:` hyperlink or a
  cell that says `=1+1` written to CSV without `escapeFormulas`;
- macros, external links and embedded objects still being there after a round
  trip: xcelljs preserves what it does not model, and runs none of it;
- sheet protection being easy to remove: it is not encryption, in Excel either.

A file that Excel has to repair is a bug, and an important one, and a public issue
is the place for it, **unless anything in the first list is also true**. Then report
it in private: when text from a file or a caller broke the XML, for example, the
repair message is only how it shows. If you cannot tell, report it in private.

## Using xcelljs on files you did not write

### Lower the limits

The defaults are there to let through files as large as Excel makes. They are not
a safe line for a server. In the example `upload` is the file as it arrived.

| Limit                 | Default    | What it bounds                                  |
| --------------------- | ---------- | ----------------------------------------------- |
| `maxCells`            | 16,777,216 | cells `Workbook.read` holds, all sheets counted |
| `maxRows`             | 1,048,576  | rows `Workbook.read` holds of one sheet         |
| `maxRowCells`         | 16,384     | cells it holds of one row                       |
| `maxTotalSize`        | 8 GiB      | all parts together, uncompressed                |
| `maxEntrySize`        | 2 GiB      | one part, uncompressed                          |
| `maxStreamSize`       | 1 GiB      | a `ReadableStream` given as input               |
| `maxCompressionRatio` | 1,000      | one part larger than 1 MiB                      |
| `maxEntries`          | 100,000    | entries in the archive                          |

```ts
const wb = await Workbook.read(upload, {
  limits: {
    maxCells: 1_000_000,
    maxEntrySize: 100 * 1024 ** 2,
    maxTotalSize: 200 * 1024 ** 2,
  },
});
```

`maxCells` does not count merged ranges or shared strings; `maxEntrySize` is what
bounds those. `WorkbookReader` takes the same option but does not count cells or
rows, as it holds one row at a time. `@xcelljs/compat` takes it in the options of
`xlsx.load`, `read` and `readFile`, beside ExcelJS's `maxRows` and `maxCols`; its
streaming reader, `validate`, `inspect` and the `xcell` command have no option for
limits and always use the defaults.

### A server that converts uploads

- Ask who is calling, and check for CSRF if a cookie says so. The work is done for
  whoever sends the file.
- Cap the size of the request before xcelljs sees it.
- Read in a worker or a process with a memory limit, and end it when it takes too
  long. There is no time limit to set in xcelljs, and a read cannot be cancelled.

### What comes out

Treat cell values, sheet names, notes and hyperlinks as any other user input:
escape them before HTML, bind them as parameters in SQL, and check a hyperlink's
scheme and host before linking to it or fetching it.

For a CSV that somebody will open in Excel, turn on `escapeFormulas`. It is an
option of the core (`toCsv`, `toCsvText`, `CsvWriter`) and, as `--escape-formulas`,
of `xcell convert`. **`@xcelljs/compat` does not have it**: its CSV writer refuses
the option, and without it a cell that says `=1+1` is written as it is. Write the
CSV with the core instead:

```ts
import { Workbook } from '@xcelljs/core';

// `wb` is the @xcelljs/compat workbook
const core = await Workbook.read(await wb.xlsx.writeBuffer());
const csv = core.sheet('Data')!.toCsv({ escapeFormulas: true });
```

### In a browser

xcelljs uses no `eval`, `new Function` or HTML sinks, so it needs nothing loosened
in a Content Security Policy. It has been run in Chromium, in a page and in a
worker, under `default-src 'none'; script-src 'self'` with Trusted Types required.
