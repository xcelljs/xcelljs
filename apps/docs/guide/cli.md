# Command line

<!--@include: ../status.md-->

`@xcelljs/cli` has one command, `xcell`. This runs it without installing it:

```bash
npx -p @xcelljs/cli xcell --help
```

Do not shorten that to `npx xcell`: unless `@xcelljs/cli` is installed, it fetches an
unrelated package. To have the short form, as the examples below do, install it with
`npm install --save-dev @xcelljs/cli`.

## validate

```bash
xcell validate report.xlsx
xcell validate --fix broken.xlsx -o fixed.xlsx
```

Reports what would make Excel refuse or repair the file. `--fix` puts right what has one
right answer and writes the file to `-o`. `--rules` lists what it looks for.

`validate` and `inspect` take several files, or a pattern such as `*.xlsx`. The shells of
Windows do not expand a pattern, so there `xcell` does, in the last part of the path.

The exit code can stop a build. **With `--fix` it is about what is left, not what was
found**: a file with problems gives 1 without it, and 0 once all of them are fixed.

| Exit code | `validate`                                 | `validate --fix`                                   |
| --------- | ------------------------------------------ | -------------------------------------------------- |
| 0         | nothing found                              | the file was written: all fixed, or nothing to fix |
| 1         | something found                            | something could not be fixed; nothing is written   |
| 2         | wrong command, or a file could not be read | the same, or the file could not be written         |

## inspect

```bash
xcell inspect --json report.xlsx
```

Says what the file holds: tabs, ranges, cell formats and parts. It only reports, so it
exits with 0 whatever is in a file it can read.

## convert

```bash
xcell convert book.xlsx -o book.csv --sheet Data --escape-formulas
xcell convert data.csv -o data.xlsx --encoding cp949
xcell convert spaced.csv -o spaced.xlsx --space-before-quote
```

The name after `-o` says which way it goes. A CSV holds the values of one tab: number
formats, styles and the other tabs are not carried over, and a formula goes out as the
result saved in the file. A CSV with a quote that is not closed properly is refused: the
command says which row it was opened in, writes no file and exits with 2. With
`--space-before-quote`, `a, "b,c"` is read as two fields, `a` and `b,c`; without it, as
three ([more](csv.md#a-whole-file)).
