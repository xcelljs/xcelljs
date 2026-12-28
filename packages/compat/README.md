# @xcelljs/compat

The ExcelJS 4.4.0 API on top of [xcelljs](https://www.npmjs.com/package/@xcelljs/core). For most code the import is the whole
change:

```bash
npm install @xcelljs/compat
```

```diff
-import ExcelJS from 'exceljs';
+import ExcelJS from '@xcelljs/compat';
```

[`@xcelljs/codemod`](https://www.npmjs.com/package/@xcelljs/codemod) does it for a whole project.

What compat cannot do, it refuses with an error rather than ignoring it.
**[Moving from ExcelJS](https://xcelljs.github.io/xcelljs/migration)** ([한국어](https://xcelljs.github.io/xcelljs/ko/migration)) says what to change by hand, what is missing
and what behaves differently.

> **This is an early release**, not yet proved in real use and never tried with Excel for Windows. See
> [xcelljs](https://www.npmjs.com/package/@xcelljs/core).

MIT. `NOTICE` names what comes from ExcelJS.
