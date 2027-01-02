# Benchmarks

xcelljs next to ExcelJS 4.4.0, the library most people would be moving from.
Measured on 2026-12-25, and the styled workbooks on 2026-12-27, with xcelljs as it
was on the day (before its first release), Node.js 24.23.0 and macOS 27.3.1, on an
Apple M1 Pro with 32 GB of memory.

In short: xcelljs streams a large file with dates or formats out in half the time and
under a third of the memory, and reads and edits faster. **Writing plain numbers and
text, and building a styled workbook from nothing, are no faster**, and the browser bundle is smaller but not small.

Your files and machine will give other numbers. The ratios are what to look at,
and [running them yourself](#running-them) is better still.

## Streaming a large file

1,000,000 rows of 10 columns: text, numbers, booleans and dates.

| Writing         | xcelljs | ExcelJS |             |
| --------------- | ------- | ------- | ----------- |
| Time            | 8.7 s   | 18.5 s  | 2.1x faster |
| Peak memory     | 193 MB  | 674 MB  | 0.29x       |
| Heap still held | 2.0 MB  | 11.8 MB |             |
| File            | 57 MB   | 68 MB   |             |

| Reading                | xcelljs       | ExcelJS        |             |
| ---------------------- | ------------- | -------------- | ----------- |
| The file ExcelJS wrote | 8.7 s, 172 MB | 12.0 s, 341 MB | 1.4x faster |
| The file xcelljs wrote | 9.5 s, 152 MB | 12.5 s, 342 MB | 1.3x faster |

"Heap still held" is what is left after garbage collection, at its highest while
the rows go by. For xcelljs it is about the same at 100,000 rows (1.8 MB) as at a
million; for ExcelJS it grows (2.0 MB to 11.8 MB). Most of the peak is room
Node.js takes for short-lived objects, not data either library keeps.

Without dates or formats the writing is even. ExcelJS then needs no `useStyles`, which is
what takes it the longer time above. At 100,000 rows of 10 columns, measured on 2027-01-02:

| No dates or formats        | xcelljs        | ExcelJS        |             |
| -------------------------- | -------------- | -------------- | ----------- |
| Writing                    | 0.76 s, 109 MB | 0.80 s, 164 MB | the same    |
| Reading what ExcelJS wrote | 0.92 s, 108 MB | 1.14 s, 156 MB | 1.2x faster |

With shared strings instead of text in each cell, both keep every distinct text in
memory. At 100,000 rows:

| Shared strings             | xcelljs       | ExcelJS       |
| -------------------------- | ------------- | ------------- |
| Writing                    | 1.1 s, 280 MB | 2.2 s, 335 MB |
| Reading what ExcelJS wrote | 1.1 s, 131 MB | 1.4 s, 311 MB |

## Small workbooks with many styles

2,000 rows of 20 columns, whole in memory. Every cell has a font, a fill, a border
and a number format, in 200 combinations. "First" is the first time a process does
the work, as in a script; "warm" is once it has done it a few times, as in a server.

| Job                             | Run   | xcelljs | ExcelJS |             |
| ------------------------------- | ----- | ------- | ------- | ----------- |
| Build and write                 | first | 175 ms  | 165 ms  | 0.9x        |
|                                 | warm  | 124 ms  | 121 ms  | the same    |
| Read every value and style      | first | 93 ms   | 110 ms  | 1.2x faster |
|                                 | warm  | 43 ms   | 71 ms   | 1.6x faster |
| Read, change 20 cells and write | first | 147 ms  | 262 ms  | 1.8x faster |
|                                 | warm  | 97 ms   | 189 ms  | 1.9x faster |

The files read here were written by ExcelJS; those written by xcelljs give much the
same. Each library is given ready-made style objects, shared between the cells,
which suits both best.

## Bundle size in a browser

Bundled and minified by Vite 8, then gzipped.

| Program                               | Minified | gzip   |
| ------------------------------------- | -------- | ------ |
| xcelljs: read, edit, write a workbook | 534 KB   | 165 KB |
| xcelljs: stream rows out              | 417 KB   | 131 KB |
| xcelljs: stream rows in               | 353 KB   | 110 KB |
| xcelljs: stream CSV in and out        | 44 KB    | 17 KB  |
| xcelljs: everything it exports        | 563 KB   | 173 KB |
| `@xcelljs/compat`: anything           | 770 KB   | 232 KB |
| ExcelJS: anything                     | 905 KB   | 248 KB |

ExcelJS gives bundlers one finished file, so its size does not depend on what is
used of it.

## Installed size

What `npm install` puts in the `node_modules` of an empty project.

| Installed       | Packages | Size   |
| --------------- | -------- | ------ |
| xcelljs         | 1        | 1.6 MB |
| `exceljs@4.4.0` | 193      | 35 MB  |

Measured on 2026-12-28 with npm 11.21.3, xcelljs from its packed 0.1.0. The size is that
of the files added up; on disk they take more, as small files do. ExcelJS's own files are
22 MB of its 35. What its dependencies bring changes with their releases, so another day
gives another number.

## How it is measured

- Every measurement is a new process, so neither library warms up or fills the
  memory for the next. The two take turns.
- The numbers are medians of three runs, which lay within 16% of each other.
- Peak memory is the most the operating system saw the process use. The heap still
  held comes from a run of its own, as asking for it costs time.
- Each reader reads both libraries' files, and the number of rows or of bold cells
  it finds is checked.
- Nothing here compares what the libraries keep of a file: ExcelJS drops the parts
  it does not know, and xcelljs carries them along.

## Running them

From a clone of the repository:

```bash
pnpm install
pnpm --filter @xcelljs/core build
pnpm --filter @xcelljs/bench compare 1000000   # about 5 minutes
pnpm --filter @xcelljs/bench compare 100000 --plain   # no dates or formats
pnpm --filter @xcelljs/bench styled 3          # about a minute
pnpm --filter @xcelljs/bench size
```

This installs newer dependencies than the numbers above were measured with, and
two of them show:

- ExcelJS read these files with `unzipper` 0.10.14, which is what installing
  ExcelJS gives you. That version has a known vulnerability, so the repository now
  puts 0.12.5 in its place, and ExcelJS streams a file in somewhat faster with it.
- The bundles were made with Vite 8.3.5. A newer one makes them a few KB larger or
  smaller, as do changes to xcelljs itself.

The programs are in [`apps/bench`](../apps/bench). If one of them treats ExcelJS
unfairly, that is a bug: please open an issue.
