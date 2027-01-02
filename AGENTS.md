# AGENTS.md

This file is the canonical repository guidance for all coding agents. `CLAUDE.md` delegates to it.

## Response Language

- Answer in the language the user's message is written in: Korean to Korean, English to English. When the user switches,
  switch too.
- This is about replies. Code, comments, commit messages and English documents stay in English.

## Project Overview

xcelljs is a zero-dependency TypeScript library for reading, writing and streaming Excel workbooks
(xlsx/xlsm/xltx/xltm + CSV) without breaking them. It aims to be the practical successor to ExcelJS.

## Hard Rules

Code comments cite these by number: `(P2)` is rule 2.

1. **No runtime dependencies in `packages/xcelljs`.** Its `dependencies` field stays empty.
2. **Preserve by default.** Never drop parts, elements or attributes the code does not model.
3. **Never write a file Excel must repair.** Validate at write time; refuse unsupported content by default.
4. **One model.** Streaming and in-memory modes share the same cell/style/reference model.
5. **CSP-safe.** No `eval`, `new Function`, or implied eval (enforced by ESLint).
6. **No top-level await.** The package is ESM-only and CommonJS users load it via `require(esm)`, which fails on top-level await.
7. **ExcelJS compatibility lives in `packages/compat`.** The core API must not bend to ExcelJS design.
8. **Respect non-goals** (formula evaluation, rendering, other document formats, MCP).
9. **Code from ExcelJS (MIT)** must keep attribution. **Do not copy code from Documonster (Apache-2.0).**
10. **Refuse rather than guess.** Where an edit cannot be carried out as Excel would, or has more than one valid outcome,
    throw an error naming the cause and leave the workbook as it was.
11. **A `validate` rule comes from a measurement.** Add one only for something seen to happen in Excel, and record the
    version and date in the rule's `measured`.

## Commands

```bash
pnpm install
pnpm check          # format:check + lint + typecheck + test policy + test + 100% coverage
pnpm build
pnpm test
pnpm format
pnpm docs:dev      # documentation site and demo at http://localhost:7175/xcelljs/ (demo: /demo, /ko/demo)
pnpm docs:preview  # build and check it, then serve it at http://localhost:7176/xcelljs/
pnpm exceljs:suite # ExcelJS's own tests against compat (after pnpm build); `known-failures.json` lists what fails, and the docs say how many pass
pnpm smoke:packages # pack the built packages, install them outside the workspace and use them
pnpm --filter @xcelljs/bench stream    # streaming benchmark (after pnpm build)
pnpm --filter @xcelljs/bench csv       # CSV streaming benchmark (after pnpm build)
pnpm --filter @xcelljs/bench compare   # xcelljs vs exceljs, streaming (after pnpm build)
pnpm --filter @xcelljs/bench styled    # xcelljs vs exceljs, small files with many styles
pnpm --filter @xcelljs/bench files <folder>  # edit every workbook of a folder, validate and count what was lost; `--library exceljs` to compare
pnpm --filter @xcelljs/bench size      # xcelljs vs exceljs, bundled for a browser
```

## Layout

```
packages/xcelljs   core (npm: @xcelljs/core)
packages/cli       CLI (npm: @xcelljs/cli, bin: xcell)
packages/compat    ExcelJS-compatible API (npm: @xcelljs/compat)
packages/codemod   ExcelJS -> xcelljs source rewrite (npm: @xcelljs/codemod)
apps/docs          documentation site and browser demo (private; VitePress, API reference by TypeDoc)
apps/bench         benchmarks (private; exceljs is a devDependency here only, for comparison)
README.ko.md       mirrors README.md: change both
scripts/           release, version and packaging scripts
fixtures/          test workbooks + manifest.json; values/ holds the openpyxl value oracle (scripts/fixtures/dump_values.py)
scripts/exceljs-suite/  runs ExcelJS's own tests, fetched and not kept here, with packages of its own outside the workspace
scripts/fixtures/  fixture generator (python3, needs openpyxl and XlsxWriter)
.github/           workflows, issue forms and the pull request template (CONTRIBUTING.md, SECURITY.md and CODE_OF_CONDUCT.md are at the root)
.agents/skills/    agent skills (canonical; `.claude/skills` is a symlink to it)
```

## Core Source Layout (packages/xcelljs/src)

```
util/   bytes, errors
zip/    ZipReader (central directory, ZIP64, safety limits), ZipWriter (streaming, raw copy)
xml/    incremental SAX parser (no DOCTYPE), element tree, XmlWriter
opc/    OpcPackage: parts, content types, relationships, preservation policy
model/  cell values, ExcelDate (1900/1904, leap bug), addresses, number formats, style records, formula.ts (formula tokens; stored ↔ displayed text: _xlfn/_xlws/_xlpm, @, #), shift.ts (row/column insert-delete rules; moving references in formulas)
codec/  workbook, worksheet (sheetData), styles, shared strings; splice-based writing; SpreadsheetDocument glue;
        sections.ts (worksheet children in schema order), fragment.ts (namespace-aware element edits), range-index.ts (overlap index), merges.ts, hyperlinks.ts, validations.ts, conditional-formats.ts, tables.ts (table parts, <tableParts>), comments.ts (comments part: note text and authors), vml.ts (legacy VML drawing: note boxes, shape-id blocks), notes.ts (a sheet's notes across both parts and <legacyDrawing>), drawing.ts (pictures in the sheet's drawing part, <drawing>), metadata.ts (metadata.xml: dynamic array cell metadata), image-info.ts (image format and size from headers), names.ts (names resolved by namespace for VML/DrawingML), relationship-ids.ts (one id allocator per sheet .rels), ranges.ts (sqref helpers), sheet-settings.ts (panes, filter, outline, sheetPr children), print.ts (page setup, header/footer), protection.ts (sheet protection, password hash), tag.ts (start-tag attribute edits), skim.ts (sheet markup without rows);
        bindings.ts (namespace declarations laid over those above), raw-markup.ts (checks markup written as it was given), scope.ts (namespace bindings inside an element's markup);
        cells.ts (CellEncoder) and SheetDecoder are shared by the in-memory and streaming paths (P4)
csv/      CSV reading and writing, whole and streaming; encodings (UTF-8, UTF-16LE, CP949)
inspect/  `inspect`: what a file holds
validate/ `validate`, the check before a save, `RULES` and repairs
api/    public API: Workbook, Worksheet, Cell, Row, Column; WorkbookWriter/WorkbookReader (streaming); input normalization
```

The public API is object-oriented: `Workbook`, `Worksheet` and `Cell` in `api/`, exported from `src/index.ts`.
Handles hold no data; state lives in the model and codec layers. Styles and cell values are returned frozen and changed by assignment
(copy-on-write), so a shared style object can never be mutated. ZIP/OPC/XML/codec layers stay internal; the demo reaches
them only through `apps/docs/playground/core.ts`.

## Documentation Site (apps/docs)

- **Take text and code from where they are kept; do not copy them.** `SECURITY.md` and the `#region`
  blocks of `README.md` are included as they stand. Examples are the `#region` blocks of
  `packages/xcelljs/src/guide.integration.test.ts` and `llms.integration.test.ts`, which run them.
- `scripts/finish.mjs` ends the build: it adds `/llms.txt`, and fails on a missing region, page or
  `#anchor`, on an example using a name its page neither imports nor explains in backticks, and on a private address.
- The API reference is generated from doc comments, so those of exported members are written for users: no
  rule numbers. The build fails when a signature mentions a type the package does not export: export it.
- **English and Korean.** Each page has a translation under `apps/docs/ko/`; change both together. Korean headings carry
  the English `{#id}`, examples are the same code with comments from `.vitepress/korean-comments.ts`, and the build
  compares headings, code, names in backticks and the numbers in tables. The prose itself it cannot compare. The Korean
  page of `SECURITY.md` lives only on the site; the API reference is English in both.
- **Write the Korean, do not translate it.** Start from what the paragraph means and say it as a Korean developer would,
  with the usual words: 수정·편집, 삽입·삭제, 텍스트·문자열, 참조하다, 측정, 가이드, 마이그레이션. For Excel's features use the
  names of Korean Excel (데이터 유효성 검사, 조건부 서식, 요약 행). Read the finished page without the English beside it.

### Demo (apps/docs/playground)

- `/demo` and `/ko/demo` are pages of the site. `Playground.vue` loads `mount.ts` in the browser only; the rest is plain
  TypeScript, with no UI framework and no dependency but the core's source.
- Everything it says is in `words.ts`, in both languages.
- Its styles are all under `.playground` in `style.css`, and dark mode follows the site's `.dark` class.
- Samples come from `fixtures/` through `samples.ts` and the plugin in `.vitepress/config.ts`, at `/samples/`; do not copy
  fixture files into the app.
- Render workbook content with `textContent`/DOM nodes (the `h()` helper), never `innerHTML` or `v-html`: file contents
  are untrusted.

## Pull Requests and Releases

- `main` takes changes by pull request only; `ci.yml` checks each one. The release bot is the one exception.
- The root, the four published packages and `VERSION` in the core share one version. `scripts/version.mjs` changes them;
  never edit one by hand.
- `pnpm release:patch` (or `:minor`, `:major`) pushes a trigger tag from an up-to-date `main`. `packages-release.yml` then
  builds, commits the version, tags it and **stages** the packages on npm; a maintainer approves them with 2FA. Only
  maintainers release: an agent never runs these commands unasked.
- In `packages-release.yml` the job that holds the credentials installs and builds nothing. Keep it so: the scripts it
  runs use Node builtins only.
- Packages ship no source maps: they were most of the size, and the code in `dist` is not minified.
- Tests run on Windows too. A path that goes through `node:path` comes back with `\`, and there are no file permissions.
- `docs.yml` deploys the site to GitHub Pages, by hand from the Actions tab, once the packages it describes are on npm.
- The site is served under `/xcelljs/` (`apps/docs/scripts/base.mjs`), in development too.
- Before 1.0 a minor version may change the API. A new `validate` rule that stops a save goes in a minor version, and its
  pull request says so.

## Testing

- **Every source file has a sibling unit test**: `packages/*/src/**/foo.ts` → `foo.test.ts`. Exempt: `index.ts` barrels
  that only re-export, and test-only helpers in `src/testing/`. `pnpm check:tests` enforces this.
- Tests that span files, use fixtures or call external tools are named `*.integration.test.ts`.
- **Coverage is 100%** — statements, branches, functions and lines, in every package (`pnpm test:coverage`,
  thresholds in each `vitest.config.ts`). The coverage run skips tests that need Python/openpyxl/unzip
  (`src/testing/external.ts`), so 100% must come from tests that run anywhere.
- **A slow test is given room, not hurried.** Some tests are slow where they mean to be — a password hashed Excel's
  own 100,000 times, a budget test working through tens of thousands of rows — and what they watch is their own CPU
  time, not the clock. With a worker per file the machine is shared, so the clock runs on while they wait their turn:
  the per-test limit is 30s in each `vitest.config.ts`, there to catch something that never finishes. Where the cost
  is not the point of the test (a password going on and coming off, say), it is kept down instead (`spinCount: 10`).
- Unreachable code is deleted, not ignored. `/* v8 ignore next -- reason */` is only for lines that genuinely cannot run
  in the test environment, and the reason is mandatory (`pnpm check:tests` rejects it otherwise).
- `packages/xcelljs/llms.txt` ships to users' coding agents. Its examples are the `#region` blocks of
  `src/llms.integration.test.ts`, which must match it line for line: change both together, and update it when the public API changes.
- `apps/docs/playground` is UI code verified in a browser; the policy covers `packages/` only.

## Agent Files

- `AGENTS.md` (this file) is the single source of truth. `CLAUDE.md` only points here — never add guidance to it.
- Skills live in `.agents/skills/<name>/SKILL.md`. `.claude/skills` is a symlink to `../.agents/skills`, so add or
  edit skills only under `.agents/skills`.
