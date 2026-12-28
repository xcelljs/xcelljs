/**
 * `wb.model` against a file, where the parts a workbook only carries
 * (its theme, its pictures) are the ones the model has to answer for.
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { corrupt, pack, unpack } from './testing/package';

/** A 1 × 1 PNG. */
const PNG = new Uint8Array([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48,
  0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0, 0x1f, 0x15, 0xc4, 0x89, 0,
  0, 0, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x60, 0, 0, 0, 2, 0, 1,
  0xff, 0xff, 0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
]);

/** What a theme part holds, cut to what a reader needs to find it. */
const THEME =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office">' +
  '<a:themeElements/></a:theme>';

/** A written file, with a theme part put in as Excel’s files carry one. */
async function withTheme(): Promise<Uint8Array> {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), 'B2:C3');
  wb.creator = 'Me';
  wb.title = 'T';
  const entries = unpack(
    new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
  );
  return pack([
    ...entries,
    { name: 'xl/theme/theme1.xml', bytes: new TextEncoder().encode(THEME) },
  ]);
}

describe('the model of a workbook read from a file', () => {
  it('hands over the theme the file carries, by its own name', async () => {
    const wb = new Workbook();
    await wb.xlsx.load(await withTheme());
    const model = wb.model;
    // ExcelJS keeps the theme parts as text, by the name without the
    // extension, and hands that map over in the model (4.4.0 measured,
    // 2026-12-08).
    expect(model.themes).toEqual({ theme1: THEME });
    // Everything else the file says comes with it, and the whole thing
    // can be written down — the part a theme used to break.
    expect([model.creator, model.title]).toEqual(['Me', 'T']);
    expect(model.media.map((image) => image.name)).toEqual(['image1']);
    expect(model.worksheets.map((sheet) => sheet.name)).toEqual(['S']);
    expect(JSON.parse(JSON.stringify(model)).themes).toEqual({ theme1: THEME });
  });

  it('says nothing about a theme a file does not carry', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    const back = new Workbook();
    await back.xlsx.load(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    expect(back.model.themes).toBeUndefined();
    // A file read over a workbook that had one leaves none behind.
    const again = new Workbook();
    await again.xlsx.load(await withTheme());
    expect(again.model.themes).toBeDefined();
    await again.xlsx.load(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    expect(again.model.themes).toBeUndefined();
  });

  it('counts only the theme names ExcelJS reads', async () => {
    const entries = unpack(await withTheme());
    const wb = new Workbook();
    await wb.xlsx.load(
      pack([
        ...entries,
        {
          name: 'xl/theme/theme_2.xml',
          bytes: new TextEncoder().encode('<a:other/>'),
        },
      ]),
    );
    // ExcelJS's reader takes `xl/theme/<letters and digits>.xml` and
    // walks past the rest: the same file gave it `theme1` alone (4.4.0
    // measured, 2026-12-08).
    expect(Object.keys(wb.model.themes!)).toEqual(['theme1']);
  });

  it('is a theme to read, not one to write over', async () => {
    const wb = new Workbook();
    await wb.xlsx.load(await withTheme());
    expect(() => {
      (wb.model.themes as Record<string, string>).theme1 = 'gone';
    }).toThrow(TypeError);
    expect(wb.model.themes).toEqual({ theme1: THEME });
  });

  it('says what went wrong with a theme where the theme is read', async () => {
    const broken = corrupt(await withTheme(), 'xl/theme/theme1.xml');
    const wb = new Workbook();
    // The core reads and writes such a file back untouched, so compat
    // opens it too: only the one key that cannot be answered says so.
    await wb.xlsx.load(broken);
    const model = wb.model;
    expect(model.worksheets.map((sheet) => sheet.name)).toEqual(['S']);
    expect(model.media).toHaveLength(1);
    expect(() => model.themes).toThrow(/theme1\.xml/);
  });

  it('reads the sheets of the file as their own models', async () => {
    const wb = new Workbook();
    await wb.xlsx.load(await withTheme());
    const model = wb.model;
    const [sheet] = model.worksheets;
    expect(sheet!.rows[0]!.cells[0]!.value).toBe(1);
    expect(sheet!.media).toEqual([
      { type: 'image', imageId: 0, range: expect.anything() },
    ]);
  });
  it('leaves a big name alone until the name is asked for', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    // One name over a whole column stands for a quarter of a million
    // cells: building them to answer `model.creator` costs a workbook
    // its memory, so the key is read where it is read.
    wb.definedNames.add('S!$A$1:$A$250000', 'wide');
    const back = new Workbook();
    await back.xlsx.load(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    const model = back.model;
    expect(Object.getOwnPropertyDescriptor(model, 'definedNames')?.get).toEqual(
      expect.any(Function),
    );
    expect(model.creator).toBe('Unknown');
    // Asked for, it is the name the file carries, and the same answer
    // twice over — a model is read many times.
    expect(model.definedNames.map((name) => name.name)).toEqual(['wide']);
    expect(model.definedNames).toBe(model.definedNames);
  });

  it('keeps saying what the file it was read from said', async () => {
    const other = new Workbook();
    other.addWorksheet('Second').getCell('A1').value = 2;
    other.definedNames.add('Second!$A$1', 'two');
    const second = new Uint8Array(
      (await other.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const wb = new Workbook();
    await wb.xlsx.load(await withTheme());
    const model = wb.model;
    // Reading another file over the workbook does not reach back into a
    // model somebody is still holding, whichever key they read first:
    // ExcelJS builds every key there and then, so its model says the
    // first file too (4.4.0 measured, 2026-12-08).
    await wb.xlsx.load(second);
    expect(model.worksheets.map((sheet) => sheet.name)).toEqual(['S']);
    expect(model.sheets.map((sheet) => sheet.name)).toEqual(['S']);
    expect(model.definedNames).toEqual([]);
    expect(model.themes).toEqual({ theme1: THEME });
    // And the workbook itself has moved on.
    expect(wb.model.worksheets.map((sheet) => sheet.name)).toEqual(['Second']);
    expect(wb.model.themes).toBeUndefined();
  });

  it('reads a theme the file carries as UTF-16 as its own words', async () => {
    const units = [...THEME].map((c) => c.charCodeAt(0));
    const wide = (big: boolean): Uint8Array => {
      const bytes = new Uint8Array(2 + units.length * 2);
      const view = new DataView(bytes.buffer);
      // The byte-order mark, then the letters the same way round.
      view.setUint16(0, 0xfeff, !big);
      units.forEach((unit, at) => view.setUint16(2 + at * 2, unit, !big));
      return bytes;
    };
    const read = async (bytes: Uint8Array): Promise<unknown> => {
      const wb = new Workbook();
      await wb.xlsx.load(
        pack([
          ...unpack(await withTheme()).filter(
            (entry) => entry.name !== 'xl/theme/theme1.xml',
          ),
          { name: 'xl/theme/theme1.xml', bytes },
        ]),
      );
      return wb.model.themes;
    };
    // XML says its own encoding by the mark at the front (XML 1.0
    // §4.3.3), either way round; read as UTF-8 those bytes come back
    // with a NUL between every letter, which is what ExcelJS hands over
    // (4.4.0 measured, 2026-12-08).
    expect(await read(wide(false))).toEqual({ theme1: THEME });
    expect(await read(wide(true))).toEqual({ theme1: THEME });
  });
  it('names the pictures of its own file after another is read', async () => {
    /** A file whose one picture is both shown and put behind the cells. */
    const once = async (): Promise<Uint8Array> => {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      ws.getCell('A1').value = 1;
      const id = wb.addImage({ buffer: PNG, extension: 'png' });
      ws.addImage(id, 'B2:C3');
      ws.addBackgroundImage(id);
      return new Uint8Array(
        (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
      );
    };
    const plain = new Workbook();
    plain.addWorksheet('T').getCell('A1').value = 1;
    const empty = new Uint8Array(
      (await plain.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const first = await once();
    // A file whose media parts are the same but counted from one
    // further along: `extra.png` comes before `image1.png`, so the
    // picture this workbook knows as 0 is 1 over there.
    const shifted = pack([
      { name: 'xl/media/extra.png', bytes: PNG },
      ...unpack(await once()),
    ]);
    for (const next of [shifted, empty]) {
      const wb = new Workbook();
      await wb.xlsx.load(first);
      const model = wb.model;
      const sheet = wb.getWorksheet('S')!;
      // Nothing of the pictures has been read yet: the file read over
      // this one must not be the one those ids are counted in.
      await wb.xlsx.load(next);
      expect(model.worksheets[0]!.media).toEqual([
        { type: 'image', imageId: 0, range: expect.anything() },
        { type: 'background', imageId: 0 },
      ]);
      expect(model.media).toHaveLength(1);
      // The sheet handle itself says the same, as ExcelJS's does: its
      // model and its old sheets keep the first file's numbers (4.4.0
      // measured, 2026-12-08).
      expect(sheet.getImages().map((image) => image.imageId)).toEqual([0]);
      expect(sheet.getBackgroundImageId()).toBe(0);
    }
  });

  it('counts a picture added after it was built', async () => {
    const wb = new Workbook();
    await wb.xlsx.load(await withTheme());
    const model = wb.model;
    const sheet = wb.getWorksheet('S')!;
    sheet.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), 'E5:F6');
    // The model is a reading of one workbook: a picture put on a sheet
    // after it was built shows up in both lists or in neither, never in
    // one alone — an id in a sheet model with no picture of that number
    // in `media` would be a number pointing at nothing.
    expect(model.worksheets[0]!.media.map((image) => image.imageId)).toEqual([
      0, 1,
    ]);
    expect(model.media).toHaveLength(2);
  });
});
