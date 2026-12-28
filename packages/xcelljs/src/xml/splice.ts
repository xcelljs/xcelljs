export interface Edit {
  readonly start: number;
  readonly end: number;
  readonly text: string;
}

/**
 * Applies non-overlapping edits to `source`, copying everything outside them
 * verbatim. Insertions are edits with `start === end`; several at the same
 * position keep their given order, and come before a replacement starting there.
 */
export function splice(source: string, edits: readonly Edit[]): string {
  const sorted = edits
    .map((edit, order) => ({ edit, order }))
    .sort(
      (a, b) =>
        a.edit.start - b.edit.start ||
        a.edit.end - b.edit.end ||
        a.order - b.order,
    )
    .map((e) => e.edit);
  const parts: string[] = [];
  let pos = 0;
  for (const edit of sorted) {
    if (edit.start < pos || edit.end < edit.start || edit.end > source.length) {
      throw new RangeError(`overlapping or invalid edit at ${edit.start}`);
    }
    parts.push(source.slice(pos, edit.start), edit.text);
    pos = edit.end;
  }
  parts.push(source.slice(pos));
  return parts.join('');
}
