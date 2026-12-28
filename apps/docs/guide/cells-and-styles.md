# Cells and styles

`wb` and `ws` below are a workbook and one of its sheets, as in
[Getting started](getting-started.md).

## Setting values

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#values{ts}

A `Date` cannot be assigned as a value. A cell holds a date and a time with no time
zone, so `setDate` asks which one to read the `Date` in.

## Reading values

`cell.value` is an object. Look at its `kind` first:

| `kind`                        | What it holds                                                    |
| ----------------------------- | ---------------------------------------------------------------- |
| `empty`                       | nothing                                                          |
| `number`, `string`, `boolean` | `value`                                                          |
| `date`                        | `value`, a date and time with no zone; `toJsDate` makes a `Date` |
| `error`                       | `code`, such as `#N/A`                                           |
| `richText`                    | `runs`, each with its `text` and font                            |
| `formula`                     | `formula`, and `result` if the file has one saved                |

`cell.text` is the value as plain text, without the number format applied.

This reads a whole sheet into arrays. `bytes` is what is in the file:

```ts
import { Workbook, toJsDate } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/llms.integration.test.ts#read{ts}

## Styles

Assigning a style merges it into the one the cell has, and changes that cell only.

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#styles{ts}

What you read is frozen: `cell.style.font.bold = true` throws. Assign instead.

A style on a row or a column is what new cells in it start with. Set it before you
fill the cells.

Every part of a style is listed in the reference: [Font](../api/interfaces/Font.md),
[Fill](../api/type-aliases/Fill.md), [Border](../api/interfaces/Border.md) and
[Alignment](../api/interfaces/Alignment.md).
