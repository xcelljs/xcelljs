import type { NoteModel } from '../codec/notes';
import type { SharedString } from '../codec/shared-strings';
import type { NoteBox, NoteBoxInput } from '../codec/vml';
import type { WorksheetPart } from '../codec/worksheet';
import type { RichTextRun } from '../model/value';

import { formatAddress } from '../model/address';
import { assertXmlText } from '../xml';
import { toCellValue } from './input';

/** A note to put on a cell. */
export interface NoteInput {
  /** Plain text, or rich-text runs (each with its own font). */
  readonly text: string | readonly RichTextRun[];
  /**
   * Shown as the note's author. A note being replaced keeps its own when
   * left out — and `undefined` is left out, so a note read back from a
   * cell can be given to another one as it stands.
   */
  readonly author?: string | undefined;
  /**
   * Whether the note is always shown rather than only on hover. A note being
   * replaced keeps its setting when left out; a new one is hidden.
   */
  readonly visible?: boolean | undefined;
  /**
   * The note's box: where it follows its cell, how its text is inset and
   * whether it is locked. Each field left out keeps what the note's box
   * says (a new one gets Excel's own), so a note read back from a cell
   * can be given to another one as it stands.
   */
  readonly box?: NoteBoxInput | undefined;
}

/** A cell's note (Excel's "Note"; threaded comments are not read). */
export interface Note {
  /** The text, with the runs joined when it is rich text. */
  readonly text: string;
  /** The runs, when the text is rich text. */
  readonly runs: readonly RichTextRun[] | undefined;
  /** `undefined` when the file names no author. */
  readonly author: string | undefined;
  /**
   * Whether the note is always shown rather than only on hover, or
   * `undefined` when the sheet has no VML drawing to say — one it does
   * not hold, or one xcelljs could not read.
   */
  readonly visible: boolean | undefined;
  /**
   * What the note's box says, or `undefined` when the sheet has no VML
   * drawing to say — the same cases as {@link Note.visible}.
   */
  readonly box: NoteBox | undefined;
}

/** A note with its cell, as listed by {@link Worksheet.notes}. */
export interface NoteEntry extends Note {
  readonly address: string;
}

/** Checks a note input and returns what the sheet stores. */
export function toNote(input: string | NoteInput): {
  text: SharedString;
  author?: string;
  visible?: boolean;
  box?: NoteBoxInput;
} {
  if (
    typeof input !== 'string' &&
    (typeof input !== 'object' || input === null)
  )
    throw new TypeError('a note must be text or { text, author?, visible? }');
  const { text, author, visible, box }: NoteInput =
    typeof input === 'string' ? { text: input } : input;
  // The same length and run checks as a cell's text.
  const value =
    typeof text === 'string'
      ? toCellValue(text)
      : Array.isArray(text)
        ? toCellValue({ kind: 'richText', runs: text })
        : undefined;
  if (!value)
    throw new TypeError('a note needs text: a string or rich-text runs');
  if (author !== undefined) {
    if (typeof author !== 'string')
      throw new TypeError('a note author must be a string');
    assertXmlText(author);
  }
  if (visible !== undefined && typeof visible !== 'boolean')
    throw new TypeError('visible must be true or false');
  return {
    text: value as SharedString,
    ...(author !== undefined ? { author } : {}),
    ...(visible !== undefined ? { visible } : {}),
    ...(box !== undefined ? { box: toNoteBox(box) } : {}),
  };
}

/** One VML length: a number with an optional unit, as `inset` takes them. */
const VML_LENGTH = /^[+-]?(\d+(\.\d*)?|\.\d+)(in|cm|mm|pt|pc|px|em|ex)?$/;

/**
 * Checks a box input. The insets are kept as VML spells them — a list of
 * one to four lengths — so a file's own units survive being read and
 * written back.
 */
export function toNoteBox(box: NoteBoxInput): NoteBoxInput {
  if (typeof box !== 'object' || box === null)
    throw new TypeError('a note box must be an object');
  for (const name of ['movesWithCells', 'sizesWithCells'] as const)
    if (box[name] !== undefined && typeof box[name] !== 'boolean')
      throw new TypeError(`${name} must be true or false`);
  for (const name of ['locked', 'lockText'] as const)
    if (box[name] !== undefined && typeof box[name] !== 'boolean')
      throw new TypeError(`${name} must be true or false`);
  const { inset, insetMode } = box;
  if (insetMode !== undefined && insetMode !== 'auto' && insetMode !== 'custom')
    throw new TypeError("insetMode must be 'auto' or 'custom'");
  if (inset !== undefined) {
    if (typeof inset !== 'string')
      throw new TypeError('inset must be a string of VML lengths');
    const parts = inset.split(',');
    if (parts.length > 4 || !parts.every((p) => VML_LENGTH.test(p.trim())))
      throw new TypeError(
        'inset must be one to four lengths, as in "1.3mm,0.5mm,1.3mm,0.5mm"',
      );
  }
  return box;
}

/** The notes of a sheet with their cells, as both readers list them. */
export function readNotes(part: WorksheetPart): NoteEntry[] {
  return part.notes.list().map(([row, col, note]) => ({
    address: formatAddress({ row, col }),
    ...fromNote(note),
  }));
}

export function fromNote(note: NoteModel): Note {
  const text = note.text;
  return text.kind === 'string'
    ? {
        text: text.value,
        runs: undefined,
        author: note.author,
        visible: note.visible,
        box: note.box,
      }
    : {
        text: text.runs.map((r) => r.text).join(''),
        runs: text.runs,
        author: note.author,
        visible: note.visible,
        box: note.box,
      };
}
