import type { ImageEntry } from '@xcelljs/core';

import { describe, expect, it } from 'vitest';

import {
  extensionOf,
  fromCoreImage,
  listedImage,
  nameOfPart,
  planImage,
  planPlacement,
} from './image';

/** The first bytes of a PNG, which is all a type check reads. */
const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

/** A sheet where no column and no row has a size of its own. */
const plain = { columnWidth: () => undefined, rowHeight: () => undefined };

describe('the picture a workbook is given', () => {
  it('takes bytes or base64', () => {
    expect(planImage({ buffer: png, extension: 'png' })).toEqual({
      data: png,
      extension: 'png',
    });
    // The bytes are copied: the caller may write over the buffer before
    // the workbook is written.
    const given = new Uint8Array(png);
    const held = planImage({ buffer: given, extension: 'png' }).data!;
    given[0] = 0;
    expect(held[0]).toBe(0x89);
    expect(
      planImage({ buffer: png.buffer as ArrayBuffer, extension: 'png' }).data,
    ).toEqual(png);
    // ExcelJS cuts everything up to the first comma off, so a data URL
    // and the base64 on its own both work.
    expect(planImage({ base64: 'AQID', extension: 'png' }).data).toEqual(
      new Uint8Array([1, 2, 3]),
    );
    expect(
      planImage({ base64: 'data:image/png;base64,AQID', extension: 'png' })
        .data,
    ).toEqual(new Uint8Array([1, 2, 3]));
  });

  it('names what it cannot take', () => {
    expect(() => planImage(null as never)).toThrow(/must be an object/);
    expect(() => planImage({ filename: 'p.png', extension: 'png' })).toThrow(
      'File not found: p.png',
    );
    expect(() => planImage({ filename: 'p.png' })).toThrow(
      /needs its extension/,
    );
    expect(() => planImage({ buffer: png })).toThrow(/needs its extension/);
    expect(() => planImage({ extension: 'png' })).toThrow(
      /needs a filename, a buffer or base64/,
    );
    expect(() =>
      planImage({ buffer: 'bytes' as never, extension: 'png' }),
    ).toThrow(/buffer must be bytes/);
    expect(() => planImage({ base64: '!!', extension: 'png' })).toThrow(
      /base64 cannot be read/,
    );
    expect(() =>
      planImage({ buffer: png, extension: 'png', type: 'image' } as never),
    ).toThrow(/`type` in an image/);
  });
});

describe('what a media part says it holds', () => {
  it('reads the kind off the name, which is where a package writes it', () => {
    expect(extensionOf('/xl/media/image1.png')).toBe('png');
    expect(extensionOf('/xl/media/image10.jpeg')).toBe('jpeg');
    // A package types an image part by its extension, so one without
    // says nothing about its kind.
    expect(extensionOf('/xl/media/image1')).toBe('');
  });

  it('says what the file calls a picture, which is the name without it', () => {
    // What ExcelJS puts in `media[i].name` (4.4.0 measured, 2026-12-08).
    expect(nameOfPart('/xl/media/image1.png')).toBe('image1');
    expect(nameOfPart('/xl/media/image10.jpeg')).toBe('image10');
    expect(nameOfPart('/xl/media/image1')).toBe('image1');
    // A name that is nothing but an extension keeps it: there is no
    // name on the other side of the dot to give instead.
    expect(nameOfPart('/xl/media/.png')).toBe('.png');
  });
});

describe('where a picture goes', () => {
  it('covers a range as ExcelJS covers one', () => {
    // ExcelJS writes a picture over a range as moving with its cells but
    // not sizing with them (`editAs="oneCell"`, measured 4.4.0,
    // 2026-11-27), where the core's own default is `twoCell`.
    expect(planPlacement('B2:D6', plain)).toEqual({
      at: 'B2:D6',
      editAs: 'oneCell',
    });
  });

  it('turns a fraction of a column into an offset, as ExcelJS does', () => {
    // Half of a column with no width of its own is half of 640000 EMUs,
    // and half of a row with no height is half of 180000 — ExcelJS's own
    // units (`lib/doc/anchor.js`). The core takes pixels and rounds them
    // back to the same EMUs.
    expect(
      planPlacement(
        { tl: { col: 1.5, row: 1.5 }, br: { col: 3.5, row: 5.5 } },
        plain,
      ),
    ).toEqual({
      at: {
        from: { cell: 'B2', x: 320_000 / 9525, y: 90_000 / 9525 },
        to: { cell: 'D6', x: 320_000 / 9525, y: 90_000 / 9525 },
      },
      editAs: 'oneCell',
    });
    // A column with a width of its own counts `width × 10000` instead.
    expect(
      planPlacement(
        { tl: { col: 0.5, row: 0 }, br: { col: 1, row: 1 } },
        { columnWidth: () => 20, rowHeight: () => undefined },
      ),
    ).toMatchObject({ at: { from: { cell: 'A1', x: 100_000 / 9525 } } });
  });

  it('takes the corners back as the file writes them', () => {
    // What `getImages()` gives: ExcelJS holds the file's own EMUs and
    // works `col` out from them, so the native numbers are the exact ones.
    expect(
      planPlacement(
        {
          tl: {
            nativeCol: 1,
            nativeColOff: 320_000,
            nativeRow: 1,
            nativeRowOff: 90_000,
          },
          br: { nativeCol: 3, nativeColOff: 0, nativeRow: 5, nativeRowOff: 0 },
          editAs: 'absolute',
        },
        plain,
      ),
    ).toEqual({
      at: {
        from: { cell: 'B2', x: 320_000 / 9525, y: 90_000 / 9525 },
        to: { cell: 'D6', x: 0, y: 0 },
      },
      editAs: 'absolute',
    });
  });

  it('takes a native corner that says only its cell', () => {
    // A corner written by hand, with no offset in it.
    expect(
      planPlacement(
        {
          tl: { nativeCol: 1, nativeRow: 1 },
          br: { nativeCol: 3, nativeRow: 5 },
        },
        plain,
      ),
    ).toEqual({
      at: { from: { cell: 'B2', x: 0, y: 0 }, to: { cell: 'D6', x: 0, y: 0 } },
      editAs: 'oneCell',
    });
    // Nothing given is nothing asked for, here as everywhere.
    expect(
      planPlacement(
        {
          tl: { col: 0, row: 0 },
          br: { col: 1, row: 1 },
          editAs: undefined,
          hyperlinks: null,
        } as never,
        plain,
      ),
    ).toMatchObject({ editAs: 'oneCell' });
  });

  it('refuses a single cell, which ExcelJS reads as no cells at all', () => {
    // `ws.addImage(id, 'B2')` wrote a picture from A1 to A1 — no size at
    // all (measured 4.4.0, 2026-11-27).
    expect(() => planPlacement('B2', plain)).toThrow(
      /a picture covers two cells/,
    );
  });

  it('counts a cell the way ExcelJS counts it', () => {
    // A row with a height of its own is `height × 10000` EMUs, and one
    // of height 0 is the default 180000: ExcelJS asks whether the height
    // is truthy (`anchor.js`, 4.4.0).
    const sized = { columnWidth: () => 9, rowHeight: () => 20 };
    expect(
      planPlacement(
        { tl: { col: 0.5, row: 0.5 }, ext: { width: 1, height: 1 } },
        sized,
      ),
    ).toMatchObject({ offset: { x: 320_000 / 9525, y: 100_000 / 9525 } });
    // A column set to the default width (9) is no custom width to it.
    const zero = { columnWidth: () => 9, rowHeight: () => 0 };
    expect(
      planPlacement(
        { tl: { col: 0.5, row: 0.5 }, ext: { width: 1, height: 1 } },
        zero,
      ),
    ).toMatchObject({ offset: { x: 320_000 / 9525, y: 90_000 / 9525 } });
  });

  it('takes a corner and a size', () => {
    expect(
      planPlacement(
        { tl: { col: 0, row: 0 }, ext: { width: 500, height: 200 } },
        plain,
      ),
    ).toEqual({ at: 'A1', width: 500, height: 200 });
    expect(
      planPlacement(
        { tl: { col: 1.5, row: 0 }, ext: { width: 50, height: 20 } },
        plain,
      ),
    ).toEqual({
      at: 'B1',
      width: 50,
      height: 20,
      offset: { x: 320_000 / 9525, y: 0 },
    });
  });

  it('names what it cannot place', () => {
    expect(() => planPlacement(null as never, plain)).toThrow(
      /needs a range or a position/,
    );
    expect(() =>
      planPlacement({ tl: { col: 0, row: 0 }, hyperlinks: {} }, plain),
    ).toThrow(/needs a `hyperlink` address/);
    expect(() =>
      planPlacement(
        { tl: { col: 0, row: 0 }, hyperlinks: 'http://x.test' } as never,
        plain,
      ),
    ).toThrow(/hyperlinks must be an object/);
    expect(() =>
      planPlacement(
        {
          tl: { col: 0, row: 0 },
          hyperlinks: { hyperlink: 'http://x.test', nope: 1 },
        } as never,
        plain,
      ),
    ).toThrow(/`nope`/);
    expect(() =>
      planPlacement(
        {
          tl: { col: 0, row: 0 },
          ext: { width: 1, height: 1 },
          br: { col: 1, row: 1 },
        },
        plain,
      ),
    ).toThrow(/a size \(`ext`\) or a far corner \(`br`\)/);
    expect(() =>
      planPlacement({ tl: { col: 0, row: 0 }, ext: { width: 1 } }, plain),
    ).toThrow(/needs a width and a height/);
    expect(() => planPlacement({ br: { col: 1, row: 1 } }, plain)).toThrow(
      /needs its `tl` corner/,
    );
    expect(() => planPlacement({ tl: { col: 0, row: 0 } }, plain)).toThrow(
      /needs its `br` corner/,
    );
    expect(() =>
      planPlacement({ tl: { col: -1, row: 0 }, br: { col: 1, row: 1 } }, plain),
    ).toThrow(/tl\.col must be zero or more/);
    expect(() =>
      planPlacement(
        { tl: { col: 0, row: 0 }, br: { col: 1, row: 1 }, editAs: 'nowhere' },
        plain,
      ),
    ).toThrow(/does not support `nowhere` as an image's editAs/);
    expect(() =>
      planPlacement(
        {
          tl: { col: 0, row: 0, hidden: true } as never,
          br: { col: 1, row: 1 },
        },
        plain,
      ),
    ).toThrow(/`hidden` in an image's tl/);
    expect(() =>
      planPlacement(
        { tl: { col: 0, row: 0 }, br: { col: 1, row: 1 }, name: 'x' } as never,
        plain,
      ),
    ).toThrow(/`name` in an image range/);
  });
});

describe('the pictures a sheet gives back', () => {
  const entry = (anchor: ImageEntry['anchor']): ImageEntry => ({
    id: 2,
    name: 'Picture 2',
    description: undefined,
    anchor,
    part: '/xl/media/image1.png',
  });

  it('gives a two-cell anchor both corners', () => {
    expect(
      fromCoreImage(
        entry({
          type: 'twoCell',
          from: { cell: 'B2', x: 320_000 / 9525, y: 90_000 / 9525 },
          to: { cell: 'D6', x: 0, y: 0 },
          editAs: 'oneCell',
        }),
        () => 3,
        plain,
      ),
    ).toEqual({
      type: 'image',
      imageId: 3,
      range: {
        tl: {
          nativeCol: 1,
          nativeColOff: 320_000,
          nativeRow: 1,
          nativeRowOff: 90_000,
          col: 1.5,
          row: 1.5,
        },
        br: {
          nativeCol: 3,
          nativeColOff: 0,
          nativeRow: 5,
          nativeRowOff: 0,
          col: 3,
          row: 5,
        },
        editAs: 'oneCell',
      },
    });
  });

  it('reads a corner in a column of no width at all', () => {
    // A column of width 0 is a custom width to ExcelJS, which then
    // divides by nothing; here the corner is the cell itself.
    expect(
      fromCoreImage(
        entry({
          type: 'oneCell',
          from: { cell: 'B2', x: 10, y: 0 },
          width: 1,
          height: 1,
        }),
        () => 0,
        { columnWidth: () => 0, rowHeight: () => undefined },
      ).range.tl,
    ).toMatchObject({ nativeCol: 1, col: 1 });
  });

  it('gives a one-cell anchor its size', () => {
    expect(
      fromCoreImage(
        entry({
          type: 'oneCell',
          from: { cell: 'A1', x: 0, y: 0 },
          width: 500,
          height: 200,
        }),
        () => 0,
        plain,
      ).range,
    ).toMatchObject({ ext: { width: 500, height: 200 } });
  });

  it('is frozen, as the model ExcelJS hands back is not', () => {
    const read = fromCoreImage(
      entry({
        type: 'oneCell',
        from: { cell: 'A1', x: 0, y: 0 },
        width: 1,
        height: 1,
      }),
      () => 0,
      plain,
    );
    expect(() => {
      (read.range.tl as unknown as Record<string, number>)['col'] = 9;
    }).toThrow(TypeError);
  });

  it('leaves a picture pinned to the sheet out of the list', () => {
    // ExcelJS has nowhere to read an `<xdr:absoluteAnchor>` from, so it
    // does not list such a picture at all (4.4.0, measured 2026-12-16).
    const pinned = entry({
      type: 'absolute',
      x: 100,
      y: 40,
      width: 1,
      height: 1,
    });
    expect(listedImage(pinned)).toBe(false);
    // A group pinned there is pinned there too.
    expect(
      listedImage(
        entry({
          type: 'group',
          group: { type: 'absolute', x: 0, y: 0, width: 1, height: 1 },
          box: { x: 0, y: 0, width: 1, height: 1 },
        }),
      ),
    ).toBe(false);
    // Asked for one all the same, it says so rather than guessing: the
    // EMUs it sits at cannot be turned into cells from the file alone.
    expect(() => fromCoreImage(pinned, () => 0, plain)).toThrow(
      /pinned to the sheet/,
    );
  });

  it('places a picture inside a group by the anchor the group hangs on', () => {
    // Which is what ExcelJS reports for it, group box and all (4.4.0,
    // measured 2026-12-16).
    const grouped = fromCoreImage(
      entry({
        type: 'group',
        group: {
          type: 'twoCell',
          from: { cell: 'B2', x: 0, y: 0 },
          to: { cell: 'E6', x: 0, y: 0 },
          editAs: 'oneCell',
        },
        box: { x: 0.25, y: 0.25, width: 0.2, height: 0.2 },
      }),
      () => 0,
      plain,
    );
    expect(
      listedImage(
        entry({
          type: 'oneCell',
          from: { cell: 'A1', x: 0, y: 0 },
          width: 1,
          height: 1,
        }),
      ),
    ).toBe(true);
    expect(grouped.range).toEqual({
      tl: {
        nativeCol: 1,
        nativeColOff: 0,
        nativeRow: 1,
        nativeRowOff: 0,
        col: 1,
        row: 1,
      },
      br: {
        nativeCol: 4,
        nativeColOff: 0,
        nativeRow: 5,
        nativeRowOff: 0,
        col: 4,
        row: 5,
      },
      editAs: 'oneCell',
      hyperlinks: undefined,
    });
  });

  it('reads the id where it is read, for a picture that has none', () => {
    const linked = fromCoreImage(
      entry({
        type: 'oneCell',
        from: { cell: 'A1', x: 0, y: 0 },
        width: 1,
        height: 1,
      }),
      () => {
        throw new Error('only linked');
      },
      plain,
    );
    // The range is there whatever the id says.
    expect(linked.range).toMatchObject({ ext: { width: 1, height: 1 } });
    expect(() => linked.imageId).toThrow(/only linked/);
  });
});
