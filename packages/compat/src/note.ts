import type { Note, NoteBox, NoteBoxInput } from '@xcelljs/core';
import type { NoteInput } from '@xcelljs/core';

import type { DeepReadonly } from './frozen';

import { XcellError } from '@xcelljs/core';

import { fromCoreFont, toCoreFont } from './font';
import { deepFreeze } from './frozen';
import { type CompatRichText } from './value';

/**
 * The note box's insets, as ExcelJS reads them out of the VML drawing.
 * `insetmode` `'auto'` means Excel's own spacing, which is what every note
 * compat writes gets.
 */
export interface CompatNoteMargins {
  insetmode?: 'auto' | 'custom' | undefined;
  /**
   * ExcelJS 4.4.0's own type says `Number[]`, the boxed kind, and what it
   * reads is not always numbers at all, so whatever it holds is taken
   * here and judged when the note is written.
   */
  inset?: readonly unknown[] | undefined;
}

/** Whether the note box and its text are locked when the sheet is protected. */
export interface CompatNoteProtection {
  locked?: string | undefined;
  lockText?: string | undefined;
}

/** A note as ExcelJS writes one (ExcelJS 4.4.0 `Comment`). */
export interface CompatNoteObject {
  /**
   * The runs the note is written in. ExcelJS's own type has this
   * optional, and the note it reads for an empty box has none, so a note
   * with nothing in it is a note with no text.
   */
  texts?: readonly CompatRichText[] | undefined;
  margins?: CompatNoteMargins | undefined;
  protection?: CompatNoteProtection | undefined;
  editAs?: 'twoCells' | 'oneCells' | 'absolute' | undefined;
  /** Where the box sits, which ExcelJS reads and then works out again itself. */
  anchor?: string | undefined;
}

/** A note, as text or as the object ExcelJS hands over. */
export type CompatNote = string | CompatNoteObject;

/**
 * A note as compat reads one: a copy of what the sheet holds, frozen all
 * the way down, so that changing it says so rather than looking as
 * though the cell had changed.
 */
export type CompatNoteRead = string | DeepReadonly<CompatNoteObject>;

/**
 * What ExcelJS reads for a note nobody shaped. ExcelJS code that carries
 * a note of its own around — one read out of a real ExcelJS workbook, or
 * one written with ExcelJS's own defaults spelled out — hands this over
 * without asking for anything, so compat takes it rather than refusing a
 * box it would have drawn that way anyhow.
 */
const PLAIN_BOX = {
  margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
  protection: { locked: 'True', lockText: 'True' },
  editAs: 'absolute',
} as const satisfies CompatNoteObject;

/** The note the core is to store, from what ExcelJS would have been given. */
export function toCoreNote(note: CompatNote): NoteInput {
  // One run, not plain text: the file may hold a note's text either way,
  // but ExcelJS reads only the runs — a `<text><t>` note comes back with
  // no text at all (measured 4.4.0, 2026-11-27). Excel reads both.
  if (typeof note === 'string') return { text: runs(note) };
  if (typeof note !== 'object' || note === null)
    throw new XcellError(
      `a note is text or { texts }, not ${JSON.stringify(note)}`,
    );
  for (const [key, value] of Object.entries(note)) {
    if (key === 'texts' || key === 'anchor') continue;
    // Nothing given is nothing asked for, as in a page setup.
    if (value === undefined || value === null) continue;
    if (!Object.hasOwn(PLAIN_BOX, key))
      throw new XcellError(
        `@xcelljs/compat does not support \`${key}\` in a note yet; see https://xcelljs.github.io/xcelljs/migration`,
      );
  }
  const box = toCoreBox(note);
  const { texts } = note;
  // ExcelJS takes `{}` and the `{texts: []}` it reads for an empty box,
  // and writes a note with nothing in it (measured 4.4.0, 2026-11-27).
  if (texts === undefined || (Array.isArray(texts) && texts.length === 0))
    return { text: runs(''), ...box };
  if (!Array.isArray(texts))
    throw new XcellError('a note needs `texts`: the runs of its text');
  return {
    ...box,
    text: texts.map((run) => {
      if (typeof run !== 'object' || run === null || !('text' in run))
        throw new XcellError(
          `a note's run is { text, font? }, not ${JSON.stringify(run)}`,
        );
      return {
        text: run.text,
        ...(run.font === undefined ? {} : { font: toCoreFont(run.font) }),
      };
    }),
  };
}

/** The three names ExcelJS spells its `editAs` with, by how many of the
 * two `WithCells` elements it writes. ExcelJS's own writer puts out
 * `<x:SizeWithCells/>` alone for `oneCells`, so that is the one shape
 * the name stands for. */
const POSITION_TYPE = ['twoCells', 'oneCells', 'absolute'] as const;

/**
 * The box the core is to shape, from the `margins`, `protection` and
 * `editAs` ExcelJS would have been given. A group holding nothing but
 * what ExcelJS reads for a box nobody shaped asks for nothing, so code
 * that carries ExcelJS's own defaults around leaves the file's box as
 * it was.
 */
function toCoreBox(note: CompatNoteObject): { box?: NoteBoxInput } {
  const box: {
    -readonly [K in keyof NoteBoxInput]: NoteBoxInput[K];
  } = {};
  const { margins, protection, editAs } = note;
  if (margins != null && !same(margins, PLAIN_BOX.margins)) {
    if (margins.insetmode !== undefined && margins.insetmode !== null)
      box.insetMode = margins.insetmode;
    const { inset } = margins;
    // A box whose `<v:textbox>` says nothing about its insets reads as
    // `[NaN]`, so that is what code handing back what it read gives:
    // numbers that are no numbers ask for nothing.
    if (inset != null && !blank(inset)) {
      if (!Array.isArray(inset) || inset.length === 0 || inset.length > 4)
        throw new XcellError("a note's `margins.inset` is one to four numbers");
      box.inset = inset
        .map((margin) => {
          if (typeof margin !== 'number' || !isFinite(margin))
            throw new XcellError(
              `a note's \`margins.inset\` holds numbers, not ${String(margin)}`,
            );
          // ExcelJS's own arithmetic: its numbers are tenths of what VML
          // is told in millimetres. Rounded, since `0.07 * 10` is
          // `0.7000000000000001` and a box put back as it was read must
          // leave the file as it was.
          return `${Number((margin * 10).toPrecision(12))}mm`;
        })
        .join(',');
    }
  }
  if (protection != null && !same(protection, PLAIN_BOX.protection)) {
    for (const name of ['locked', 'lockText'] as const) {
      const said = protection[name];
      if (said == null) continue;
      if (typeof said !== 'string')
        throw new XcellError(
          `a note's \`protection.${name}\` is 'True' or 'False'`,
        );
      // VML's `ST_TrueFalseBlank`, which is what ExcelJS writes straight
      // into the element.
      box[name] = !/^(f|false|0)$/i.test(said.trim());
    }
  }
  if (editAs != null && editAs !== 'absolute') {
    const count = POSITION_TYPE.indexOf(editAs);
    if (count === -1)
      throw new XcellError(
        `a note's \`editAs\` is ${POSITION_TYPE.map((name) => `'${name}'`).join(', ')}, not ${JSON.stringify(editAs)}`,
      );
    // Excel reverses the two elements: a box that moves with its cells
    // is one whose `<x:MoveWithCells/>` is left out.
    box.movesWithCells = count < 2;
    box.sizesWithCells = count < 1;
  }
  return Object.keys(box).length > 0 ? { box } : {};
}

/** A note's text as the one run compat writes it in. */
function runs(text: string): NoteInput['text'] {
  return [{ text }];
}

/**
 * The note as ExcelJS reads one: plain text when it has no runs of its
 * own, which is what ExcelJS gives for a note of one unformatted run.
 */
export function fromCoreNote(note: Note): CompatNoteRead {
  // One run in the sheet's own font says no more than the text does, and
  // that is the note ExcelJS gives as text (measured 2026-11-27).
  if (note.runs === undefined) return note.text;
  if (note.runs.length === 1 && note.runs[0]!.font === undefined)
    return note.runs[0]!.text;
  // Frozen all the way down: what compat reads is a copy, and ExcelJS's
  // `note.margins = {…}` does reach the file there (measured 4.4.0,
  // 2026-11-27), so changing any of it here must say so rather than do
  // nothing.
  return deepFreeze({
    texts: note.runs.map((run) => ({
      text: run.text,
      ...(run.font === undefined ? {} : { font: fromCoreFont(run.font) }),
    })),
    ...(note.box === undefined ? {} : fromCoreBox(note.box)),
  });
}

/** The box as ExcelJS reads one out of the VML drawing. */
function fromCoreBox(box: NoteBox): CompatNoteObject {
  // Each name is given whatever the drawing says, `undefined` and all:
  // that is what ExcelJS reads for a box that says nothing.
  return {
    margins: {
      insetmode: box.insetMode as 'auto' | 'custom' | undefined,
      // A box whose `<v:textbox>` says nothing about its insets is the
      // `[NaN]` ExcelJS reads (measured 4.4.0, 2026-11-27) — unless Excel
      // spaces it itself, which is what ExcelJS's own default stands for
      // and {@link toCoreBox} reads it as.
      inset:
        box.inset === undefined
          ? box.insetMode === 'auto'
            ? [...PLAIN_BOX.margins.inset]
            : [NaN]
          : box.inset
              .split(',')
              .map((margin) => Number((parseFloat(margin) * 0.1).toFixed(2))),
    },
    protection: {
      locked: said(box.locked),
      lockText: said(box.lockText),
    },
    // Named for what Excel does with the box, which is what its three
    // names stand for — not for how many elements are written, which
    // is all ExcelJS looks at. Measured in Excel 16.115.2 (2026-12-05):
    // a box that sizes with its cells is `move and size` whether or not
    // it also moves, and one that only moves is `move`.
    editAs: box.sizesWithCells
      ? 'twoCells'
      : box.movesWithCells
        ? 'oneCells'
        : 'absolute',
  };
}

/** A flag as VML's `ST_TrueFalseBlank` spells it, which is what ExcelJS reads. */
function said(flag: boolean | undefined): string | undefined {
  return flag === undefined ? undefined : flag ? 'True' : 'False';
}

/**
 * Whether a list of insets says nothing: a box Excel wrote says nothing
 * about its own, which ExcelJS reads as `[NaN]` (measured 4.4.0,
 * 2026-11-27).
 */
function blank(inset: unknown): boolean {
  return (
    Array.isArray(inset) &&
    inset.length > 0 &&
    inset.every((margin) => typeof margin === 'number' && !isFinite(margin))
  );
}

/** Whether a value is the one ExcelJS reads for a box nobody shaped. */
function same(value: unknown, plain: unknown): boolean {
  if (Array.isArray(plain))
    return (
      blank(value) ||
      (Array.isArray(value) &&
        value.length === plain.length &&
        value.every((item, i) => same(item, plain[i])))
    );
  if (typeof plain === 'object' && plain !== null)
    return (
      typeof value === 'object' &&
      value !== null &&
      // A key given nothing asks for nothing: ExcelJS reads
      // `protection: {locked: undefined, lockText: undefined}` for a box
      // whose VML says neither (measured 4.4.0, 2026-11-27).
      Object.entries(value).every(
        ([key, item]) =>
          item === undefined ||
          item === null ||
          same(item, (plain as Record<string, unknown>)[key]),
      )
    );
  return value === plain;
}

/** A note as a cell's model holds it (ExcelJS `Note.model`). */
export interface CompatComment {
  note: CompatNoteObject;
  type: 'note';
}

/**
 * The note as a cell's model says it: always the object form, with
 * ExcelJS's own box defaults filled in where the note says nothing.
 * ExcelJS merges {@link PLAIN_BOX} under the note (`Note.DEFAULT_CONFIGS`
 * through `deepMerge`), which skips what is `undefined` and fills an
 * array one place at a time, so a box that says only its first inset
 * keeps the default for the other three.
 */
export function toComment(note: CompatNoteRead): CompatComment {
  const held: CompatNoteObject =
    typeof note === 'string' ? { texts: [{ text: note }] } : note;
  const { margins, protection } = held;
  return {
    note: {
      margins: {
        insetmode: margins?.insetmode ?? PLAIN_BOX.margins.insetmode,
        inset: PLAIN_BOX.margins.inset.map((plain, at) => {
          const said = margins?.inset?.[at];
          return said === undefined ? plain : said;
        }),
      },
      protection: {
        locked: protection?.locked ?? PLAIN_BOX.protection.locked,
        lockText: protection?.lockText ?? PLAIN_BOX.protection.lockText,
      },
      editAs: held.editAs ?? PLAIN_BOX.editAs,
      ...(held.texts === undefined ? {} : { texts: held.texts }),
      ...(held.anchor === undefined ? {} : { anchor: held.anchor }),
    },
    type: 'note',
  };
}

/**
 * The note a cell's model stands for. ExcelJS's `Note.fromModel` reads a
 * single run that says nothing but its text back as plain text, and
 * takes everything else as the object it was given.
 */
export function fromComment(comment: unknown): CompatNote {
  if (typeof comment !== 'object' || comment === null)
    throw new XcellError(
      `a cell’s comment is { note, type: 'note' }, not ${JSON.stringify(comment)}`,
    );
  const { note, type } = comment as { note?: unknown; type?: unknown };
  // ExcelJS makes a note only for `'note'` and ignores anything else,
  // which leaves the cell saying it has a comment that is not there.
  if (type !== 'note')
    throw new XcellError(
      `@xcelljs/compat writes a comment of type 'note', not ${JSON.stringify(type)}`,
    );
  if (typeof note !== 'object' || note === null)
    throw new XcellError('a comment needs a `note`');
  const { texts } = note as { texts?: unknown };
  if (!Array.isArray(texts))
    throw new XcellError('a comment’s note needs its `texts`');
  const only = texts.length === 1 ? (texts[0] as object) : undefined;
  if (only !== undefined && Object.keys(only).length === 1 && 'text' in only)
    return (only as { text: string }).text;
  return note as CompatNoteObject;
}
