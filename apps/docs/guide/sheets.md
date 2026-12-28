# Tables, rules, pictures and printing

`ws` below is a sheet of a workbook. Everything here is a member of
[`Worksheet`](../api/classes/Worksheet.md), which has the rest.

## Tables

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#tables{ts}

A new column takes its name from its header cell, or a name such as `Column1` if that
is empty. A table can grow and shrink, but its top left cell stays where it is.

## Validation and conditional formats

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#rules{ts}

There are also color scales, data bars, icon sets and more: see
[`ConditionalFormat`](../api/type-aliases/ConditionalFormat.md) and
[`DataValidation`](../api/interfaces/DataValidation.md).

## Notes, links, pictures and merges

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#extras{ts}

A note is what older versions of Excel call a comment. `logo` is the bytes of an image
file.

## Printing and protection

<<< ../../../packages/xcelljs/src/guide.integration.test.ts#print{ts}

Protecting a sheet stops people changing it by accident. It is not encryption, and is
easy to remove.
