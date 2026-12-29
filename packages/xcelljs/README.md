# xcelljs

Read, edit, write and stream Excel workbooks (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`) and CSV in TypeScript, **without
breaking them**. No runtime dependencies. Runs in Node.js, Bun, Deno, browsers and edge runtimes.

**Coming from ExcelJS?** [`@xcelljs/compat`](https://www.npmjs.com/package/@xcelljs/compat) has its API, so for most code
the import is the whole change: [Moving from ExcelJS](https://xcelljs.github.io/xcelljs/migration).

**[Documentation](https://xcelljs.github.io/xcelljs/)** · **[Demo](https://xcelljs.github.io/xcelljs/demo)** · **[한국어](https://xcelljs.github.io/xcelljs/ko/)**

> **This is an early release.** xcelljs has not had much testing in the field yet, which is why it is 0.x. The files it
> writes have been opened in Excel for Mac 16.118 and in Excel for Windows version 2612 (build 20729.20116). It becomes
> 1.0.0 once it has proved itself in real use. Until then a minor version may change the API.

```bash
npm install @xcelljs/core
```

```ts
import { Workbook } from '@xcelljs/core';
import { readFile, writeFile } from 'node:fs/promises';

const wb = await Workbook.read(await readFile('report.xlsx'));
const ws = wb.sheet('Data');
if (!ws) throw new Error('no sheet called Data');
ws.cell('B2').value = 120;
ws.cell('B3').formula = 'SUM(B1:B2)';
await writeFile('report.xlsx', await wb.write());
```

- **Keeps what it does not know.** Charts, pivot tables and macros are still in the file after an edit.
- **Refuses what Excel would have to repair**, with an error that names the cause.
- **Streams** a million rows with the same cells and styles as in memory.

It is ESM only, and needs Node.js 22.13 or later (22.x, or 24 and up). CommonJS code can `require` it on those versions.
[`llms.txt`](https://xcelljs.github.io/xcelljs/llms.txt) in this package is a guide for coding agents.

## Related packages

- [`@xcelljs/compat`](https://www.npmjs.com/package/@xcelljs/compat): the ExcelJS API on top of xcelljs
- [`@xcelljs/codemod`](https://www.npmjs.com/package/@xcelljs/codemod): changes ExcelJS imports to compat
- [`@xcelljs/cli`](https://www.npmjs.com/package/@xcelljs/cli): inspect, validate and convert files

[Report a bug](https://github.com/xcelljs/xcelljs/issues) ·
[Report a vulnerability](https://github.com/xcelljs/xcelljs/security/policy) · MIT
