# @xcelljs/cli

`xcell`: inspect, validate and convert Excel workbooks from the command line.

```bash
npx -p @xcelljs/cli xcell validate report.xlsx
npx -p @xcelljs/cli xcell validate --fix broken.xlsx -o fixed.xlsx
npx -p @xcelljs/cli xcell inspect report.xlsx
npx -p @xcelljs/cli xcell convert report.xlsx -o report.csv
```

Do not shorten that to `npx xcell`: unless `@xcelljs/cli` is installed, it fetches an unrelated package.

**[Documentation](https://xcelljs.github.io/xcelljs/guide/cli)** ([한국어](https://xcelljs.github.io/xcelljs/ko/guide/cli))

> **This is an early release**, not yet proved in real use and never tried with Excel for Windows. See
> [xcelljs](https://www.npmjs.com/package/@xcelljs/core).

MIT
