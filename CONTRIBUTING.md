# Contributing

Thank you for helping. Security problems go [another way](SECURITY.md), and
everyone here follows the [code of conduct](CODE_OF_CONDUCT.md).

## Reporting a bug

A report needs **a file and the code that shows the problem**. Most bugs in this
field live in one odd corner of one file, and without it there is nothing to look
at, so a report with neither is closed until they arrive.

- Make the file as small as you can, and take out anything private: an attachment
  on a public issue is public.
- If no file is involved, code that builds the workbook from nothing is enough.
- Say what Excel itself does. When Excel and the specification disagree, xcelljs
  follows Excel.

## Suggesting a feature

Look at [what xcelljs does not do](README.md#what-xcelljs-does-not-do) first:
requests for those are closed, however good. For the rest, describe what you are
trying to get done rather than the API you have in mind.

## Changing the code

Talk about anything larger than a fix in an issue first.

You need Node.js 22.13 or later (or 24) and pnpm.

```bash
pnpm install
pnpm build   # compat, cli and codemod are tested against the built core
pnpm check   # format, lint, types, tests, 100% coverage
```

[AGENTS.md](AGENTS.md) holds the rules of the code and how it is laid out. They
are the same for people and for coding agents. The ones a change most often meets:

- `packages/xcelljs` has no runtime dependencies.
- What the code does not model is preserved, never dropped.
- xcelljs never writes a file Excel must repair. What cannot be written right is
  refused with an error that names it.
- ExcelJS's behaviour belongs in `packages/compat`, not in the core.
- Every source file has a test beside it, and coverage stays at 100%. A fix comes
  with a test that fails without it.

If a change writes something new into a file, open the result in Excel and say in
the pull request which version you used. If you could not, say that instead.

### Test files

Workbooks for tests go in `fixtures/xlsx`, each with an entry in
`fixtures/manifest.json` saying what made it. Prefer a generated one
(`scripts/fixtures/generate.py`). Add a file from the real world only if you may
publish it under this repository's licence and nobody's data is in it.

### Code from elsewhere

Write your own where you can. Code or tests taken from ExcelJS (MIT) say so where
they stand and in [NOTICE](NOTICE). Do not copy from Documonster (Apache-2.0), or
from anything whose licence you have not checked.

Contributions are under the [MIT licence](LICENSE) of the project.
