# Checking files

## While you edit

Edits that would make Excel repair the file are refused where you make them. `ws` is a
sheet of a workbook:

```ts
import { XcellError } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#refuse{ts}

`write` looks once more at the finished file. If something is wrong with it, usually
because it was wrong when it was read, `write` throws. Its `check` option can fix what
has one right answer, or report and write anyway: see
[`WriteOptions`](../api/interfaces/WriteOptions.md).

## Any file

`validate` looks for the known causes of a repair in a file from any library.
`bytes` is what is in the file:

```ts
import { validate } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/llms.integration.test.ts#check{ts}

An empty list means that none of those was found. It does not mean that Excel has
opened the file. [`RULES`](../api/variables/RULES.md) lists what it looks for, with how
Excel behaved when we tried each one.

`inspect` says what a file holds:

```ts
import { inspect } from '@xcelljs/core';
```

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#inspect{ts}

Both are also [commands](cli.md).
