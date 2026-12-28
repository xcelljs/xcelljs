import { describe, expect, it } from 'vitest';

import { fromComment, fromCoreNote, toComment, toCoreNote } from './note';

/** What ExcelJS reads back for a note whose box nobody shaped. */
const PLAIN_BOX = {
  margins: { insetmode: 'auto' as const, inset: [0.13, 0.13, 0.25, 0.25] },
  protection: { locked: 'True', lockText: 'True' },
  editAs: 'absolute' as const,
  anchor: '1, 6, 0, 14, 3, 2, 4, 16',
};

describe('the note compat gives the core', () => {
  it('takes text as one run, which is what ExcelJS reads', () => {
    // A note's text may sit in `<text><t>` or in `<text><r><t>`; ExcelJS
    // reads only the runs, so a plain one comes back empty there
    // (measured 4.4.0, 2026-11-27). Excel reads both.
    expect(toCoreNote('hello')).toEqual({ text: [{ text: 'hello' }] });
    // ExcelJS keeps an empty note (measured 4.4.0, 2026-11-27), and so does
    // the core: it is a box with nothing written in it yet.
    expect(toCoreNote('')).toEqual({ text: [{ text: '' }] });
  });

  it('takes the empty note ExcelJS gives for an empty box', () => {
    // `{}` is what ExcelJS takes, and `{texts: []}` is what it reads back
    // for the note it then writes (measured 4.4.0, 2026-11-27). Code
    // carrying one over must not hit a refusal.
    expect(toCoreNote({} as never)).toEqual({ text: [{ text: '' }] });
    expect(toCoreNote({ texts: [] })).toEqual({ text: [{ text: '' }] });
  });

  it('takes the runs ExcelJS writes', () => {
    expect(
      toCoreNote({
        texts: [
          { font: { bold: true, size: 12 }, text: 'bold ' },
          { text: 'rest' },
        ],
      }),
    ).toEqual({
      text: [
        { text: 'bold ', font: { bold: true, size: 12 } },
        { text: 'rest' },
      ],
    });
  });

  it('takes a box whose insets ExcelJS could not read', () => {
    // Excel's own note box says nothing about its insets, and ExcelJS
    // reads that as `[NaN]` (measured 4.4.0, 2026-11-27). Numbers that
    // are no numbers ask for nothing.
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { insetmode: 'auto', inset: [Number.NaN] },
      }),
    ).toEqual({ text: [{ text: 'x' }] });
    expect(() =>
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { inset: [Number.NaN, 0.5] },
      }),
    ).toThrow(/`margins.inset` holds numbers, not NaN/);
  });

  it('takes the box ExcelJS reads back, which asks for nothing', () => {
    // `b.note = a.note` is the common way to copy one, and what a note read
    // out of a file carries is this box. It says what Excel does anyway.
    expect(toCoreNote({ texts: [{ text: 'x' }], ...PLAIN_BOX })).toEqual({
      text: [{ text: 'x' }],
    });
    expect(
      toCoreNote({ texts: [{ text: 'x' }], protection: { locked: 'True' } }),
    ).toEqual({ text: [{ text: 'x' }] });
  });

  it('draws the box ExcelJS asks for', () => {
    // `editAs` counts the two `WithCells` elements ExcelJS writes, and
    // Excel reverses their sense: `twoCells` writes neither, so the box
    // follows its cell both ways.
    expect(toCoreNote({ texts: [{ text: 'x' }], editAs: 'twoCells' })).toEqual({
      text: [{ text: 'x' }],
      box: { movesWithCells: true, sizesWithCells: true },
    });
    // `oneCells` is `<x:SizeWithCells/>` alone, which is the one ExcelJS
    // itself writes for it.
    expect(toCoreNote({ texts: [{ text: 'x' }], editAs: 'oneCells' })).toEqual({
      text: [{ text: 'x' }],
      box: { movesWithCells: true, sizesWithCells: false },
    });
    expect(
      toCoreNote({ texts: [{ text: 'x' }], protection: { locked: 'False' } }),
    ).toEqual({ text: [{ text: 'x' }], box: { locked: false } });
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        protection: { locked: 'False', lockText: 'True' },
      }),
    ).toEqual({
      text: [{ text: 'x' }],
      box: { locked: false, lockText: true },
    });
    // A box that asks only for its inset mode leaves the insets alone.
    expect(
      toCoreNote({ texts: [{ text: 'x' }], margins: { insetmode: 'custom' } }),
    ).toEqual({ text: [{ text: 'x' }], box: { insetMode: 'custom' } });
    // ExcelJS's numbers are tenths of the millimetres VML is told.
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { insetmode: 'custom', inset: [0.1, 0.1, 0.1, 0.1] },
      }),
    ).toEqual({
      text: [{ text: 'x' }],
      box: { insetMode: 'custom', inset: '1mm,1mm,1mm,1mm' },
    });
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { inset: [0.13, 0.13, 0.25, 0.3] },
      }),
    ).toEqual({
      text: [{ text: 'x' }],
      box: { inset: '1.3mm,1.3mm,2.5mm,3mm' },
    });
    // Rounded: `0.07 * 10` is `0.7000000000000001`, which would rewrite
    // a box put back exactly as it was read.
    expect(
      toCoreNote({ texts: [{ text: 'x' }], margins: { inset: [0.07] } }),
    ).toEqual({ text: [{ text: 'x' }], box: { inset: '0.7mm' } });
  });

  it('takes back the insets it says a box has none of', () => {
    // A box whose `<v:textbox>` says nothing about its insets reads as
    // `[NaN]`, so handing that back must ask only for the inset mode.
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { insetmode: 'custom', inset: [NaN] },
      }),
    ).toEqual({ text: [{ text: 'x' }], box: { insetMode: 'custom' } });
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { insetmode: 'custom', inset: [Infinity, NaN] },
      }),
    ).toEqual({ text: [{ text: 'x' }], box: { insetMode: 'custom' } });
  });

  it('refuses a box it cannot draw', () => {
    expect(() =>
      toCoreNote({ texts: [{ text: 'x' }], editAs: 'sideways' as never }),
    ).toThrow(/`editAs` is 'twoCells', 'oneCells', 'absolute'/);
    expect(() =>
      toCoreNote({
        texts: [{ text: 'x' }],
        protection: { locked: 1 as never },
      }),
    ).toThrow(/`protection.locked` is 'True' or 'False'/);
    expect(() =>
      toCoreNote({ texts: [{ text: 'x' }], margins: { inset: [] } }),
    ).toThrow(/one to four numbers/);
    expect(() =>
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { inset: [1, 2, 3, 4, 5] },
      }),
    ).toThrow(/one to four numbers/);
    expect(() =>
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: { inset: 'wide' as never },
      }),
    ).toThrow(/one to four numbers/);
    expect(() =>
      toCoreNote({ texts: [{ text: 'x' }], nope: 1 } as never),
    ).toThrow(/`nope` in a note/);
  });

  it('takes a box key that was given nothing', () => {
    // `{...note, margins: undefined}` asks for no box at all.
    expect(
      toCoreNote({
        texts: [{ text: 'x' }],
        margins: undefined,
        editAs: null,
      } as never),
    ).toEqual({ text: [{ text: 'x' }] });
  });

  it('refuses what is no note at all', () => {
    expect(() => toCoreNote(42 as never)).toThrow(/a note is text or/);
    // ExcelJS takes `null` and then breaks when it writes the file
    // ("Cannot read properties of null (reading 'margins')", measured
    // 4.4.0, 2026-11-27); compat refuses it where it is given.
    expect(() => toCoreNote(null as never)).toThrow(/a note is text or/);
    expect(() => toCoreNote({ texts: 'no' } as never)).toThrow(/needs `texts`/);
    expect(() => toCoreNote({ texts: [null] } as never)).toThrow(
      /a note's run is/,
    );
    expect(() => toCoreNote({ texts: [{ font: {} }] } as never)).toThrow(
      /a note's run is/,
    );
  });
});

describe('the note compat reads out of the core', () => {
  const core = (text: string, runs?: { text: string; font?: object }[]) => ({
    text,
    runs: runs as never,
    author: undefined,
    visible: undefined,
    box: undefined,
  });

  it('gives text when the note holds no font of its own', () => {
    expect(fromCoreNote(core('plain'))).toBe('plain');
    // One run in the sheet's font is the note ExcelJS gives as text.
    expect(fromCoreNote(core('one', [{ text: 'one' }]))).toBe('one');
  });

  it('gives a copy, frozen all the way down', () => {
    // ExcelJS's own getter hands back the note it holds, so the README's
    // `note.margins = {…}` reaches the file there (measured 4.4.0,
    // 2026-11-27). Here it must not look as though it did.
    const read = fromCoreNote(core('x', [{ text: 'x', font: { bold: true } }]));
    if (typeof read === 'string') throw new Error('a note with a font');
    expect(() => {
      // @ts-expect-error the same, at run time
      read.margins = { insetmode: 'custom' };
    }).toThrow(TypeError);
    expect(() => {
      // @ts-expect-error the type says so too: `tsc` turns this down
      read.texts = [];
    }).toThrow(TypeError);
    const inner = read as unknown as {
      texts: { text: string; font: { bold: boolean } }[];
    };
    expect(() => {
      inner.texts[0]!.text = 'other';
    }).toThrow(TypeError);
    expect(() => {
      inner.texts[0]!.font.bold = false;
    }).toThrow(TypeError);
    expect(() =>
      inner.texts.push({ text: 'more', font: { bold: true } }),
    ).toThrow(TypeError);
  });

  it('gives the runs when there is more than the text', () => {
    expect(
      fromCoreNote(
        core('bold rest', [
          { text: 'bold ', font: { bold: true } },
          { text: 'rest' },
        ]),
      ),
    ).toEqual({
      texts: [{ text: 'bold ', font: { bold: true } }, { text: 'rest' }],
    });
    expect(
      fromCoreNote(core('one', [{ text: 'one', font: { italic: true } }])),
    ).toEqual({
      texts: [{ text: 'one', font: { italic: true } }],
    });
  });

  it('names `editAs` for what the box does, not for what is written', () => {
    const boxed = (
      movesWithCells: boolean,
      sizesWithCells: boolean,
    ): string | object =>
      fromCoreNote({
        ...core('x', [{ text: 'x', font: { bold: true } }]),
        box: {
          movesWithCells,
          sizesWithCells,
          inset: undefined,
          insetMode: undefined,
          locked: undefined,
          lockText: undefined,
        },
      });
    expect(boxed(false, false)).toMatchObject({ editAs: 'absolute' });
    expect(boxed(true, false)).toMatchObject({ editAs: 'oneCells' });
    // A box that sizes with its cells but does not move is `move and
    // size` in Excel too, so it gets the name that says so. ExcelJS
    // counts one element and says `oneCells`.
    expect(boxed(false, true)).toMatchObject({ editAs: 'twoCells' });
    // A box written `<x:SizeWithCells>False</x:SizeWithCells>` alone
    // sizes and moves with its cells, since Excel reverses the sense of
    // the element — measured in Excel 16.115.2 (2026-12-05), which puts
    // that note at `move and size`. ExcelJS counts the elements written
    // and calls the same file `oneCells`; compat names what the box
    // does, so it says `twoCells`. See apps/docs/migration.md.
    expect(boxed(true, true)).toMatchObject({ editAs: 'twoCells' });
  });
});

describe('a note as a cell’s model says it', () => {
  it('fills in the box ExcelJS would have drawn', () => {
    // ExcelJS merges `Note.DEFAULT_CONFIGS` under the note, which skips
    // what is `undefined` and fills an array one place at a time
    // (`deepMerge`, 4.4.0 measured 2026-12-07).
    expect(toComment('hi')).toEqual({
      note: {
        margins: { insetmode: 'auto', inset: [0.13, 0.13, 0.25, 0.25] },
        protection: { locked: 'True', lockText: 'True' },
        editAs: 'absolute',
        texts: [{ text: 'hi' }],
      },
      type: 'note',
    });
    expect(
      toComment({
        margins: { inset: [1] },
        protection: { locked: 'False' },
        editAs: 'twoCells',
        anchor: '1,2',
      }).note,
    ).toEqual({
      margins: { insetmode: 'auto', inset: [1, 0.13, 0.25, 0.25] },
      protection: { locked: 'False', lockText: 'True' },
      editAs: 'twoCells',
      anchor: '1,2',
    });
  });

  it('is read back as the note it came from', () => {
    expect(fromComment(toComment('hi'))).toBe('hi');
    const runs = { texts: [{ text: 'a' }, { text: 'b' }] };
    expect(fromComment({ type: 'note', note: runs })).toEqual(runs);
    // One run that says more than its text is not plain text.
    const fancy = { texts: [{ text: 'a', font: { bold: true } }] };
    expect(fromComment({ type: 'note', note: fancy })).toEqual(fancy);
  });
});

describe('a name every object answers to', () => {
  it('is no part of a note', () => {
    expect(() => toCoreNote({ toString: 'a' } as never)).toThrow(
      'does not support `toString` in a note yet',
    );
  });
});
