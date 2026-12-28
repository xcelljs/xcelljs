# Large files

`Workbook` keeps the whole file in memory. For a file too large for that,
`WorkbookWriter` and `WorkbookReader` take one row at a time and do not keep it.

## Writing

```ts
import { WorkbookWriter } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#write{ts}

**Something must read `writer.readable` while you write.** If you await `close()`
before anything reads it, it never finishes. `records` is your data: an array, or
anything else you can loop over. In Node.js, `destination` is
`Writable.toWeb(createWriteStream('orders.xlsx'))`.

Rows go in order, one sheet at a time: `await out.commit()` before the next
`addSheet`. A row that has been written cannot be changed, and no row can be inserted
before it. Freezing, column widths and the like come before the first row.

## Reading

```ts
import { WorkbookReader } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#rows-of{ts}

`file` is a `Blob` or a `File`, such as one chosen in a browser. In Node.js, get it with
`await openAsBlob('orders.xlsx')` from `node:fs`, which reads the file in place.

## What stays in memory

- **Reading a `ReadableStream`**: the whole file, still compressed. Pass a `Blob` or a
  `File` to avoid that.
- **Reading anything**: the shared strings and the styles. A file with millions of
  different texts needs room for them.
- **Writing**: the styles, and a sheet's notes, links and pictures until it is
  committed. With `sharedStrings: true`, every different text too.

[Benchmarks](../benchmarks.md) has the numbers for a million rows.
