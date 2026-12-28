# Getting started

<!--@include: ../status.md-->

xcelljs is a TypeScript library for Excel workbooks (`.xlsx`, `.xlsm`, `.xltx`,
`.xltm`) and CSV. It is ESM only, and runs in Node.js 22.13 or later (22.x, or 24 and
up), Bun, Deno, browsers and edge runtimes.

## Install

```bash
npm install @xcelljs/core
```

`pnpm add`, `yarn add` and `bun add` work the same way. In Deno, import it as
`npm:@xcelljs/core`.

## Make a workbook

```ts
import { Workbook } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/llms.integration.test.ts#create{ts}

xcelljs does not touch the file system: `write` gives bytes, and `read` takes them.
In Node.js, save them with `writeFile('report.xlsx', bytes)` from `node:fs/promises`.
In a browser, wrap them in a `Blob`.

## Change a file

Read the file, change it, and write it again, rather than building a new workbook from
its values. What xcelljs does not model, such as charts and macros, is kept that way.
`bytes` is what is in the file, from `readFile('report.xlsx')` for example.

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#edit{ts}

## Things to know

- **A value is read as an object with a `kind`**, such as
  `{ kind: 'number', value: 3 }`. See [Cells and styles](cells-and-styles.md).
- **Rows and columns count from 1.** `ws.cell('B2')` is `ws.cell(2, 2)`.
- **Formulas are written, not calculated.** Excel works them out when it opens the
  file.
- **What xcelljs cannot do right, it refuses.** It throws an
  [`XcellError`](../api/classes/XcellError.md) that names the cause, and leaves the
  workbook as it was.

xcelljs does not calculate formulas, draw or convert to PDF or HTML, open encrypted
files, or read `.xls`, `.xlsb` and `.ods`. It keeps charts and pivot tables but does
not create them.
