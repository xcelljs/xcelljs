# @xcelljs/codemod

Changes ExcelJS imports to [`@xcelljs/compat`](https://www.npmjs.com/package/@xcelljs/compat), and reports the ones it
will not touch.

```bash
npx -p @xcelljs/codemod xcell-codemod --check src # writes nothing; exits 1 if there is something to change
npx -p @xcelljs/codemod xcell-codemod src
```

It is a development tool, and the only xcelljs package with a dependency from elsewhere: TypeScript, which it reads your
code with.

**[Moving from ExcelJS](https://xcelljs.github.io/xcelljs/migration)** ([한국어](https://xcelljs.github.io/xcelljs/ko/migration)) says what is left to do by hand.

> **This is an early release**, not yet proved in real use. See [xcelljs](https://www.npmjs.com/package/@xcelljs/core).

MIT
