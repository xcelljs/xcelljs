/**
 * Pictures through the compat surface, against what ExcelJS 4.4.0 wrote
 * for the same code (measured 2026-11-27).
 */
import { PassThrough } from 'node:stream';
import { inflateRawSync } from 'node:zlib';
import { describe, expect, it } from 'vitest';

import { Workbook, stream } from './index';
import { corrupt, pack, repack, unpack } from './testing/package';

/** One part out of a written package, by name. */
async function partOf(wb: Workbook, name: string): Promise<string | undefined> {
  const bytes = new Uint8Array(
    (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
  );
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const text = new TextDecoder();
  for (let i = 0; i + 4 <= bytes.length; i++) {
    if (view.getUint32(i, true) !== 0x04034b50) continue;
    const method = view.getUint16(i + 8, true);
    const compressed = view.getUint32(i + 18, true);
    const nameLength = view.getUint16(i + 26, true);
    const extraLength = view.getUint16(i + 28, true);
    const start = i + 30 + nameLength + extraLength;
    if (text.decode(bytes.subarray(i + 30, i + 30 + nameLength)) !== name)
      continue;
    const data = bytes.subarray(start, start + compressed);
    return text.decode(method === 0 ? data : inflateRawSync(data));
  }
  return undefined;
}

/** A 100 × 50 PNG, enough for a reader to size it. */
const PNG = Buffer.from([
  0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0x0d, 0x49, 0x48,
  0x44, 0x52, 0, 0, 0, 0x64, 0, 0, 0, 0x32, 8, 6, 0, 0, 0, 0x1f, 0x3f, 0x0e,
  0xc5, 0, 0, 0, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x60, 0, 0, 0,
  2, 0, 1, 0xff, 0xff, 0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60,
  0x82,
]);

/** A 1 × 1 GIF, so a second image is a part of its own. */
const GIF = Buffer.from([
  0x47, 0x49, 0x46, 0x38, 0x39, 0x61, 1, 0, 1, 0, 0x80, 0, 0, 0xff, 0, 0, 0xff,
  0xff, 0xff, 0x21, 0xf9, 4, 1, 0, 0, 0, 0, 0x2c, 0, 0, 0, 0, 1, 0, 1, 0, 0, 2,
  2, 0x44, 1, 0, 0x3b,
]);

/** The anchor a drawing part opens with, which is what both sides write. */
function anchorOf(xml: string): string {
  return xml
    .replace(/xmlns[^=]*="[^"]*"\s*/g, '')
    .match(
      /<xdr:(?:twoCell|oneCell)Anchor[^>]*>.*?(?:<xdr:ext[^>]*\/>|<\/xdr:to>)/s,
    )![0];
}

/** The same picture a pixel narrower, so that a copy is recognisable. */
function other(width: number): Uint8Array {
  const bytes = Buffer.from(PNG);
  bytes[19] = width; // the low byte of the PNG's width
  return bytes;
}

/** The package again with its parts written in the order given first. */
function reorder(zip: Uint8Array, first: readonly string[]): Uint8Array {
  const held = new Map(unpack(zip).map((entry) => [entry.name, entry.bytes]));
  const names = [
    ...first,
    ...[...held.keys()].filter((name) => !first.includes(name)),
  ];
  return pack(names.map((name) => ({ name, bytes: held.get(name)! })));
}

function sheet(): { wb: Workbook; id: number } {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S');
  ws.getCell('A1').value = 1;
  return { wb, id: wb.addImage({ buffer: PNG, extension: 'png' }) };
}

describe('putting a picture on a sheet', () => {
  it('covers a range as ExcelJS covers one', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    // ExcelJS wrote exactly this (measured 4.4.0, 2026-11-27). The far
    // corner is the start of the cell after the range, and `editAs` says
    // the picture moves with its cells but keeps its size — the core's
    // own default is to size with them too, so compat says it.
    expect(anchorOf((await partOf(wb, 'xl/drawings/drawing1.xml'))!)).toBe(
      '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>1</xdr:col>' +
        '<xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff>' +
        '</xdr:from><xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>' +
        '<xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
    );
  });

  it('writes a fraction of a cell as the offset ExcelJS writes', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, {
      tl: { col: 1.5, row: 1.5 },
      br: { col: 3.5, row: 5.5 },
    });
    // Half of a column with no width of its own is 320000 EMUs there, and
    // half of such a row is 90000 (measured 4.4.0, 2026-11-27).
    expect(anchorOf((await partOf(wb, 'xl/drawings/drawing1.xml'))!)).toBe(
      '<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>1</xdr:col>' +
        '<xdr:colOff>320000</xdr:colOff><xdr:row>1</xdr:row>' +
        '<xdr:rowOff>90000</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col>' +
        '<xdr:colOff>320000</xdr:colOff><xdr:row>5</xdr:row>' +
        '<xdr:rowOff>90000</xdr:rowOff></xdr:to>',
    );
  });

  it('sizes a picture at a corner, without the editAs ExcelJS adds', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, {
      tl: { col: 0, row: 0 },
      ext: { width: 500, height: 200 },
    });
    // ExcelJS writes `editAs="oneCell"` on this anchor too; the core
    // writes it only on a two-cell anchor, where it says something. The
    // size is the same: 500 pixels at 96 DPI is 4762500 EMUs.
    expect(anchorOf((await partOf(wb, 'xl/drawings/drawing1.xml'))!)).toBe(
      '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col>' +
        '<xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff>' +
        '</xdr:from><xdr:ext cx="4762500" cy="1905000"/>',
    );
  });

  it('counts a column with a width of its own in that width', async () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getColumn(1).width = 20;
    ws.addImage(id, {
      tl: { col: 0.5, row: 0 },
      ext: { width: 10, height: 10 },
    });
    // ExcelJS counts such a column as `width × 10000` EMUs, so half of a
    // 20-wide column is 100000 (`lib/doc/anchor.js`, 4.4.0).
    expect(await partOf(wb, 'xl/drawings/drawing1.xml')).toContain(
      '<xdr:colOff>100000</xdr:colOff>',
    );
  });

  it('measures a hidden column as a column with no width of its own', async () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.getColumn(2).hidden = true;
    // A `<col>` must carry a width, so the core writes the sheet's
    // default on a column given only `hidden`; nobody asked for it, and
    // ExcelJS has no such column — it counts half of one as half of its
    // own 640000 EMUs (measured 4.4.0, 2026-11-27).
    expect(ws.getColumn(2).width).toBeUndefined();
    ws.addImage(id, {
      tl: { col: 1.5, row: 0 },
      ext: { width: 10, height: 10 },
    });
    expect(await partOf(wb, 'xl/drawings/drawing1.xml')).toContain(
      '<xdr:colOff>320000</xdr:colOff>',
    );

    // And again after a round trip: the file carries that width without
    // the `customWidth` flag, which is how it says nobody asked for it.
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const sheetBack = back.getWorksheet('S')!;
    expect(sheetBack.getColumn(2).width).toBeUndefined();
    expect(sheetBack.getImages()[0]!.range.tl).toMatchObject({ col: 1.5 });
    sheetBack.addImage(back.addImage({ buffer: PNG, extension: 'png' }), {
      tl: { col: 1.5, row: 3 },
      ext: { width: 10, height: 10 },
    });
    expect(
      (await partOf(back, 'xl/drawings/drawing1.xml'))!.match(
        /<xdr:colOff>\d+<\/xdr:colOff>/g,
      ),
    ).toEqual([
      '<xdr:colOff>320000</xdr:colOff>',
      '<xdr:colOff>320000</xdr:colOff>',
    ]);
  });

  it('links a picture, and reads the link back as ExcelJS names it', async () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addImage(id, {
      tl: { col: 0, row: 0 },
      ext: { width: 50, height: 20 },
      hyperlinks: { hyperlink: 'http://www.somewhere.com', tooltip: 'tip' },
    });
    // The far-corner form takes one too, and leaves the tip out.
    ws.addImage(id, {
      tl: { col: 4, row: 0 },
      br: { col: 6, row: 2 },
      hyperlinks: { hyperlink: 'http://other.example/' },
    });
    const drawing = (await partOf(wb, 'xl/drawings/drawing1.xml'))!;
    expect(drawing).toContain('<a:hlinkClick r:id="rId2" tooltip="tip"/>');
    // The second picture holds the same image, which takes rId3 of its own.
    expect(drawing).toContain('<a:hlinkClick r:id="rId4"/>');
    const bytes = await wb.xlsx.writeBuffer();
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const images = back.getWorksheet('S')!.getImages();
    expect(images[0]!.range.hyperlinks).toEqual({
      hyperlink: 'http://www.somewhere.com',
      tooltip: 'tip',
    });
    expect(images[1]!.range.hyperlinks).toEqual({
      hyperlink: 'http://other.example/',
    });
  });

  it('leaves the key there with nothing in it for a picture not linked', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const bytes = await wb.xlsx.writeBuffer();
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const range = back.getWorksheet('S')!.getImages()[0]!.range;
    // ExcelJS carries the key and leaves it undefined (measured 4.4.0).
    expect('hyperlinks' in range).toBe(true);
    expect(range.hyperlinks).toBeUndefined();
  });

  it('says what it cannot place, and writes nothing', async () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    const before = await partOf(wb, 'xl/worksheets/sheet1.xml');
    expect(() =>
      ws.addImage(id, {
        tl: { col: 0, row: 0 },
        ext: { width: 1, height: 1 },
        hyperlinks: { hyperlink: '' },
      }),
    ).toThrow(/hyperlink address must have/);
    expect(() => ws.addImage(7, 'A1:B2')).toThrow(/has no image 7/);
    expect(ws.getImages()).toEqual([]);
    expect(await partOf(wb, 'xl/drawings/drawing1.xml')).toBeUndefined();
    expect(await partOf(wb, 'xl/worksheets/sheet1.xml')).toBe(before);
  });
});

describe('which picture an id names', () => {
  it('counts the parts in the order the package holds them', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    const first = wb.addImage({ buffer: PNG, extension: 'png' });
    const second = wb.addImage({ buffer: other(2), extension: 'png' });
    ws.addImage(first, 'A1:B2');
    ws.addImage(second, 'D1:E2');
    // A package may hold `image2.png` before `image1.png`, and ExcelJS
    // numbers what it finds in the order it finds it — its `getImage(0)`
    // gave the second picture for such a file (measured 4.4.0,
    // 2026-11-27).
    const written = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const back = new Workbook();
    await back.xlsx.load(
      reorder(written, ['xl/media/image2.png', 'xl/media/image1.png']),
    );
    expect(back.getImage(0).buffer).toEqual(other(2));
    expect(back.getImage(1).buffer).toEqual(PNG);
    expect(
      back
        .getWorksheet('S')!
        .getImages()
        .map((i) => i.imageId),
    ).toEqual([1, 0]);
  });

  it('has no id for a picture the workbook was never given', () => {
    const { wb } = sheet();
    const ws = wb.getWorksheet('S')!;
    // Straight through the core, which knows nothing of these ids: a
    // number here would name somebody else's picture.
    ws.core.addImage({ data: other(2), at: 'B2:D6' });
    expect(() => ws.getImages()[0]!.imageId).toThrow(
      /was not added through this workbook/,
    );
    // Where it is is still readable.
    expect(ws.getImages()[0]!.range).toMatchObject({ editAs: 'twoCell' });
  });
});

describe('a load that cannot be finished', () => {
  it('leaves the workbook it was called on alone', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const written = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const broken = corrupt(written, 'xl/media/image1.png');
    const held = new Workbook();
    const keep = held.addWorksheet('Keep');
    keep.getCell('A1').value = 'keep';
    // The file is read to the end before anything here changes: half of
    // one workbook and half of another is no workbook at all.
    await expect(held.xlsx.load(broken)).rejects.toThrow();
    expect(held.worksheets.map((s) => s.name)).toEqual(['Keep']);
    expect(held.getWorksheet('Keep')!.getCell('A1').value).toBe('keep');
  });
});

describe('a file whose pictures neither library wrote', () => {
  it('reads a picture linked to a file outside the workbook', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const away = 'file:///pictures/away.png';
    const image =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
    const linked = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        // What Excel's "Link to File" writes, which neither library
        // writes itself: the bytes stay outside the package.
        'xl/drawings/drawing1.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(/<a:blip [^/]*\/>/, '<a:blip r:link="rId2"/>'),
          ),
        'xl/drawings/_rels/drawing1.xml.rels': () =>
          new TextEncoder().encode(
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
              '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
              `<Relationship Id="rId2" Type="${image}" Target="${away}" TargetMode="External"/>` +
              '</Relationships>',
          ),
        'xl/media/image1.png': () => undefined,
      },
    );
    const back = new Workbook();
    await back.xlsx.load(linked);
    const read = back.getWorksheet('S')!.getImages()[0]!;
    // Where the picture is is in the file; which picture it is is not.
    expect(read.range).toMatchObject({ editAs: 'oneCell' });
    expect(() => read.imageId).toThrow(/only linked to a file/);
  });

  it('gives one media part one id, however many sheets show it', async () => {
    const wb = new Workbook();
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    a.getCell('A1').value = 1;
    const id = wb.addImage({ buffer: PNG, extension: 'png' });
    a.addImage(id, 'A1:B2');
    b.addImage(id, 'A1:B2');
    // Two sheets sharing a part is what ExcelJS writes; the core writes
    // one part for each picture, so the file is patched to share them.
    const shared = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      {
        'xl/drawings/_rels/drawing2.xml.rels': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder().decode(bytes).replace('image2.png', 'image1.png'),
          ),
        'xl/media/image2.png': () => undefined,
      },
    );
    const back = new Workbook();
    await back.xlsx.load(shared);
    expect(back.getWorksheet('A')!.getImages()[0]!.imageId).toBe(0);
    expect(back.getWorksheet('B')!.getImages()[0]!.imageId).toBe(0);
    // And `addImage` counts on from the file's own, as ExcelJS does.
    expect(back.addImage({ buffer: PNG, extension: 'png' })).toBe(1);
  });

  /** The drawing of `sheet()` again, with its one picture put inside `body`. */
  const drawn = async (
    wb: Workbook,
    body: (picture: string) => string,
  ): Promise<Workbook> => {
    const bytes = new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const rewritten = repack(bytes, {
      'xl/drawings/drawing1.xml': (part) => {
        const xml = new TextDecoder().decode(part);
        const picture = /<xdr:pic>[\s\S]*?<\/xdr:pic>/u
          .exec(xml)![0]
          .replace(
            '<xdr:spPr>',
            '<xdr:spPr><a:xfrm><a:off x="500000" y="250000"/>' +
              '<a:ext cx="400000" cy="200000"/></a:xfrm>',
          );
        const head = /^[\s\S]*?<xdr:wsDr[^>]*>/u.exec(xml)![0];
        return new TextEncoder().encode(`${head}${body(picture)}</xdr:wsDr>`);
      },
    });
    const back = new Workbook();
    await back.xlsx.load(rewritten);
    return back;
  };

  const FROM =
    '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>' +
    '<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>';
  const TO =
    '<xdr:to><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff>' +
    '<xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>';
  const group = (inside: string, turn = '') =>
    '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="G"/>' +
    `<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm${turn}>` +
    '<a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/>' +
    '<a:chOff x="0" y="0"/><a:chExt cx="2000000" cy="1000000"/>' +
    `</a:xfrm></xdr:grpSpPr>${inside}</xdr:grpSp>`;

  /** The one picture of a drawing whose group is written by `wrap`. */
  const onlyPicture = async (wrap: (picture: string) => string) => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const back = await drawn(
      wb,
      (picture) =>
        `<xdr:twoCellAnchor editAs="oneCell">${FROM}${TO}` +
        `${wrap(picture)}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    return back.getWorksheet('S')!.getImages();
  };

  it('lists the picture of a group that turns or mirrors its children', async () => {
    // ExcelJS reads no geometry, so it gives the outer anchor whatever
    // the group does with its children (4.4.0, measured 2026-12-16, on a
    // group turned a quarter turn and a group mirrored left to right).
    // The core used to stop at such a group and drop the picture.
    for (const turn of [' rot="5400000"', ' flipH="1"', ' flipV="true"']) {
      const read = await onlyPicture((picture) => group(picture, turn));
      expect(read).toHaveLength(1);
      expect(read[0]!.range).toMatchObject({
        editAs: 'oneCell',
        tl: { nativeCol: 1, nativeRow: 1 },
        br: { nativeCol: 4, nativeRow: 5 },
      });
    }
  });

  it('lists the picture of a group that places it by nothing', async () => {
    // A group with no child space, one of no size to divide by, and a
    // picture with no box of its own: ExcelJS lists all three the same
    // way (4.4.0, measured 2026-12-16).
    const bare =
      '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="G"/>' +
      '<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>';
    const zero =
      '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="G"/>' +
      '<xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr><a:xfrm>' +
      '<a:off x="0" y="0"/><a:ext cx="2000000" cy="1000000"/>' +
      '<a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></xdr:grpSpPr>';
    for (const open of [bare, zero]) {
      const read = await onlyPicture(
        (picture) => `${open}${picture}</xdr:grpSp>`,
      );
      expect(read).toHaveLength(1);
      expect(read[0]!.range).toMatchObject({ tl: { nativeCol: 1 } });
    }
    // And a picture carrying no box of its own, in an ordinary group.
    const read = await onlyPicture((picture) =>
      group(picture.replace(/<a:xfrm>[\s\S]*?<\/a:xfrm>/u, '')),
    );
    expect(read).toHaveLength(1);
    expect(read[0]!.range).toMatchObject({ tl: { nativeCol: 1 } });
  });

  it('reads a two-cell anchor with no `editAs` as `twoCell`, where ExcelJS says `oneCell`', async () => {
    // ExcelJS reads a missing attribute as `oneCell`
    // (`base-cell-anchor-xform.js`, and measured 4.4.0, 2026-12-16, on a
    // plain anchor as well as a grouped one). The schema's own default is
    // `twoCell`, which is what the core reads and what compat passes on:
    // handing this `range` back to `addImage` must not turn a picture
    // that grows with its cells into one that only moves.
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const back = await drawn(
      wb,
      (picture) =>
        `<xdr:twoCellAnchor>${FROM}${TO}${picture}` +
        '<xdr:clientData/></xdr:twoCellAnchor>',
    );
    const read = back.getWorksheet('S')!.getImages()[0]!;
    expect(read.range).toMatchObject({ editAs: 'twoCell' });
    // And putting it back writes what it read.
    const again = new Workbook();
    const sheet2 = again.addWorksheet('S');
    sheet2.addImage(
      again.addImage({ buffer: PNG, extension: 'png' }),
      read.range as never,
    );
    expect(await partOf(again, 'xl/drawings/drawing1.xml')).toContain(
      'editAs="twoCell"',
    );
  });

  it('places a picture inside a group by its group, as ExcelJS does', async () => {
    // 4.4.0, measured 2026-12-16: the group's own anchor comes back as
    // the picture's range, group box and all.
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const back = await drawn(
      wb,
      (picture) =>
        `<xdr:twoCellAnchor editAs="oneCell">${FROM}${TO}` +
        `${group(picture)}<xdr:clientData/></xdr:twoCellAnchor>`,
    );
    const read = back.getWorksheet('S')!.getImages()[0]!;
    expect(read.imageId).toBe(0);
    expect(read.range).toMatchObject({
      editAs: 'oneCell',
      tl: { nativeCol: 1, nativeRow: 1 },
      br: { nativeCol: 4, nativeRow: 5 },
    });
  });

  it('lists every picture of a group, where ExcelJS lists one', async () => {
    // ExcelJS parses each `<xdr:pic>` into the anchor's single picture,
    // so the last one wins and the rest are lost (4.4.0, measured
    // 2026-12-16). compat gives one entry per picture, each placed by
    // the group they share.
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const back = await drawn(
      wb,
      (picture) =>
        `<xdr:twoCellAnchor editAs="oneCell">${FROM}${TO}` +
        `${group(picture + picture.replace(/ id="\d+"/u, ' id="77"'))}` +
        '<xdr:clientData/></xdr:twoCellAnchor>',
    );
    const read = back.getWorksheet('S')!.getImages();
    expect(read).toHaveLength(2);
    expect(read.map((one) => one.imageId)).toEqual([0, 0]);
    for (const one of read)
      expect(one.range).toMatchObject({ tl: { nativeCol: 1 } });
  });

  it('leaves a picture pinned to the sheet out, and keeps it in the file', async () => {
    // ExcelJS gives an empty list for such a file (4.4.0, measured
    // 2026-12-16). The part is preserved all the same, so writing the
    // workbook back out still holds the anchor.
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const back = await drawn(
      wb,
      (picture) =>
        '<xdr:absoluteAnchor><xdr:pos x="914400" y="457200"/>' +
        `<xdr:ext cx="952500" cy="476250"/>${picture}` +
        '<xdr:clientData/></xdr:absoluteAnchor>',
    );
    expect(back.getWorksheet('S')!.getImages()).toEqual([]);
    expect(back.getWorksheet('S')!.model.media).toEqual([]);
    // The workbook still counts its media parts, so ids do not shift:
    // ExcelJS gives `media` 1 and the next `addImage` 1 here too (4.4.0,
    // measured 2026-12-16, on a sheet holding a pinned and a placed
    // picture as well as on this one).
    expect(back.media).toHaveLength(1);
    expect(back.addImage({ buffer: PNG, extension: 'png' })).toBe(1);
    const written = await partOf(back, 'xl/drawings/drawing1.xml');
    expect(written).toContain('<xdr:absoluteAnchor>');
    expect(written).toContain('x="914400"');
  });

  it('keeps a picture whose bytes are not in the package', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, 'B2:D6');
    const broken = repack(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
      { 'xl/media/image1.png': () => undefined },
    );
    const back = new Workbook();
    await back.xlsx.load(broken);
    // The picture is still on the sheet and still says where it is and
    // which id it is; only its bytes are gone, and asking for those says
    // so rather than handing over nothing.
    const read = back.getWorksheet('S')!.getImages()[0]!;
    expect(read.imageId).toBe(0);
    expect(read.range).toMatchObject({ editAs: 'oneCell' });
    expect(() => back.getImage(0)).toThrow(
      /bytes of image 0 are not in this file/,
    );
    // It is in the media list all the same, with no bytes to show.
    expect(back.media).toEqual([
      { type: 'image', name: 'image1', extension: 'png', index: 0 },
    ]);
  });
});

describe('the pictures a workbook holds, read from a file', () => {
  /** A written file with one picture on a sheet (`xl/media/image1.png`). */
  async function written(): Promise<Uint8Array> {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), 'A1:B2');
    return new Uint8Array(
      (await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
  }

  /** The same package with a media part before it that no sheet shows. */
  function orphan(entries: readonly { name: string; bytes: Uint8Array }[]) {
    const at = entries.findIndex((e) => e.name === 'xl/media/image1.png');
    const extra = { name: 'xl/media/image0.png', bytes: other(3) };
    return pack([...entries.slice(0, at), extra, ...entries.slice(at)]);
  }

  it('says what the file calls each one and where it sits', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), 'A1:B2');
    ws.addImage(wb.addImage({ buffer: GIF, extension: 'gif' }), 'D1:E2');
    const back = new Workbook();
    await back.xlsx.load(
      new Uint8Array((await wb.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    // The shape ExcelJS gives for a file it read (4.4.0 measured,
    // 2026-12-08), down to the order of the keys.
    expect(back.media.map((image) => Object.keys(image))).toEqual([
      ['type', 'name', 'extension', 'buffer', 'index'],
      ['type', 'name', 'extension', 'buffer', 'index'],
    ]);
    expect(back.media).toEqual([
      {
        type: 'image',
        name: 'image1',
        extension: 'png',
        buffer: PNG,
        index: 0,
      },
      {
        type: 'image',
        name: 'image2',
        extension: 'gif',
        buffer: GIF,
        index: 1,
      },
    ]);
    expect(back.getImage(1)).toEqual(back.media[1]);
    // A picture added after the file was read is one of its own again.
    back.addImage({ buffer: PNG, extension: 'png' });
    expect(back.media[2]).toEqual({
      buffer: PNG,
      extension: 'png',
      type: 'image',
    });
  });

  it('counts a picture of the file that no sheet shows', async () => {
    // A media part before the one a sheet shows, which is what a file
    // written by ExcelJS carries when a picture was added and never
    // placed: it reads them straight out of `xl/media` and numbers them
    // all, so the placed one is 1 there (4.4.0 measured, 2026-12-08).
    const back = new Workbook();
    await back.xlsx.load(orphan(unpack(await written())));
    // The picture the sheet shows is the second one of the file now.
    expect(back.getWorksheet('S')!.getImages()[0]!.imageId).toBe(1);
    expect(back.getImage(0).buffer).toEqual(other(3));
    expect(back.media.map((image) => image.name)).toEqual(['image0', 'image1']);
    // And `addImage` counts on from everything the file holds.
    expect(back.addImage({ buffer: GIF, extension: 'gif' })).toBe(2);
  });

  it('puts a picture of the file no sheet shows on a sheet', async () => {
    const back = new Workbook();
    await back.xlsx.load(orphan(unpack(await written())));
    const ws = back.getWorksheet('S')!;
    // Id 0 is the part nothing claimed until now.
    ws.addImage(0, 'D1:E2');
    const out = new Uint8Array(
      (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const again = new Workbook();
    await again.xlsx.load(out);
    const shown = again
      .getWorksheet('S')!
      .getImages()
      .map((image) => again.getImage(image.imageId as number).buffer);
    expect(shown).toEqual([PNG, other(3)]);
  });

  it('says no to showing a media part that holds no picture', async () => {
    const entries = unpack(await written());
    const at = entries.findIndex((e) => e.name === 'xl/media/image1.png');
    // A package may keep anything under `xl/media`, and ExcelJS's own
    // reader counts `extra.xml` among the pictures (its names are
    // letters and digits with a 3–4 letter extension). Counting it is
    // one thing; writing a file whose background points at XML is
    // another, and Excel would have to repair that one.
    const xml = {
      name: 'xl/media/extra.xml',
      bytes: new TextEncoder().encode('<a/>'),
    };
    const back = new Workbook();
    await back.xlsx.load(
      pack([...entries.slice(0, at), xml, ...entries.slice(at)]),
    );
    // ExcelJS counts it too, and leaves the picture at 1 (4.4.0
    // measured, 2026-12-08).
    expect(back.media.map((image) => image.name)).toEqual(['extra', 'image1']);
    expect(back.getWorksheet('S')!.getImages()[0]!.imageId).toBe(1);
    const ws = back.getWorksheet('S')!;
    expect(() => ws.addBackgroundImage(0)).toThrow(/not an image/);
    expect(() => ws.addImage(0, 'D1:E2')).toThrow(/unsupported image format/);
    // The picture of the file is untouched by any of that.
    expect(back.getImage(1).buffer).toEqual(PNG);
  });

  it('says no to showing a part the package says nothing about', async () => {
    const entries = unpack(await written());
    // A package may hold a part without declaring its kind; our own
    // writer asks for one, so such a part only ever arrives in a file
    // from elsewhere. ExcelJS counts it among the pictures all the same
    // (4.4.0 measured, 2026-12-08) — showing it is what is refused.
    const back = new Workbook();
    await back.xlsx.load(
      pack([
        ...entries,
        { name: 'xl/media/extra.bin', bytes: new Uint8Array([1, 2, 3]) },
      ]),
    );
    expect(back.media.map((image) => image.name)).toEqual(['image1', 'extra']);
    expect(() => back.getWorksheet('S')!.addBackgroundImage(1)).toThrow(
      /does not say it holds an image/,
    );
  });

  it('copies a picture’s bytes where they are asked for', async () => {
    const back = new Workbook();
    await back.xlsx.load(await written());
    const entry = back.media[0]!;
    // Reading the list does not copy every picture in it: the bytes are
    // read where they are read, and then held (as the sheet model holds
    // its validation rules).
    const of = Object.getOwnPropertyDescriptor(entry, 'buffer')!;
    expect([of.get !== undefined, of.enumerable]).toEqual([true, true]);
    expect(entry.buffer).toBe(entry.buffer);
    expect(entry.buffer).toEqual(PNG);
  });

  it('reads a picture the file keeps outside `xl/media`', async () => {
    const away = repack(await written(), {
      'xl/media/image1.png': () => undefined,
      'xl/drawings/_rels/drawing1.xml.rels': (bytes) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(bytes)
            .replace('../media/image1.png', '../pictures/image1.png'),
        ),
    });
    const entries = unpack(away);
    const back = new Workbook();
    await back.xlsx.load(
      pack([...entries, { name: 'xl/pictures/image1.png', bytes: PNG }]),
    );
    // The package holds the bytes, wherever it keeps them, so the
    // picture is one this workbook can hand over and put somewhere.
    expect(back.media).toEqual([
      {
        type: 'image',
        name: 'image1',
        extension: 'png',
        buffer: PNG,
        index: 0,
      },
    ]);
    expect(back.getImage(0).buffer).toEqual(PNG);
    back.addWorksheet('T').addImage(0, 'A1:B2');
    const again = new Workbook();
    await again.xlsx.load(
      new Uint8Array((await back.xlsx.writeBuffer()) as unknown as ArrayBuffer),
    );
    expect(
      again.getImage(again.getWorksheet('T')!.getImages()[0]!.imageId as number)
        .buffer,
    ).toEqual(PNG);
  });

  it('matches a part name the way a package does, without case', async () => {
    const cased = repack(await written(), {
      'xl/drawings/_rels/drawing1.xml.rels': (bytes) =>
        new TextEncoder().encode(
          new TextDecoder()
            .decode(bytes)
            .replace('../media/image1.png', '../media/Image1.png'),
        ),
    });
    const back = new Workbook();
    await back.xlsx.load(cased);
    // One part, one picture: a drawing spelling it another way names
    // the same bytes, and a package matches its names without case.
    expect(back.media.map((image) => image.name)).toEqual(['image1']);
    expect(back.getWorksheet('S')!.getImages()[0]!.imageId).toBe(0);
    expect(back.getImage(0).buffer).toEqual(PNG);
  });

  it('hands over the bytes without letting go of its own', async () => {
    const back = new Workbook();
    await back.xlsx.load(await written());
    const buffer = back.media[0]!.buffer!;
    buffer[0] = 0;
    // The list is there to read: what it gave is the caller's own copy.
    expect(back.media[0]!.buffer![0]).toBe(PNG[0]);
    expect(back.getImage(0).buffer).toEqual(PNG);
    const out = new Uint8Array(
      (await back.xlsx.writeBuffer()) as unknown as ArrayBuffer,
    );
    const again = new Workbook();
    await again.xlsx.load(out);
    expect(again.getImage(0).buffer).toEqual(PNG);
  });

  it('counts the media parts ExcelJS counts, and the rest after them', async () => {
    const entries = unpack(await written());
    const at = entries.findIndex((e) => e.name === 'xl/media/image1.png');
    // ExcelJS's reader takes `xl/media/<letters and digits>.<3–4>` and
    // walks past anything else there: a file with `image_0.png` in
    // front of `image1.png` gave it `media` of just `image1` and left
    // the placed picture at 0 (4.4.0 measured, 2026-12-08).
    const odd = { name: 'xl/media/image_0.png', bytes: other(4) };
    const back = new Workbook();
    await back.xlsx.load(
      pack([...entries.slice(0, at), odd, ...entries.slice(at)]),
    );
    expect(back.getWorksheet('S')!.getImages()[0]!.imageId).toBe(0);
    // compat keeps the odd one too, counted after the ones ExcelJS
    // knows, so its bytes can still be asked for — which is where the
    // two part company: `addImage` here counts on from a longer list.
    expect(back.media.map((image) => image.name)).toEqual([
      'image1',
      'image_0',
    ]);
    expect(back.getImage(1).buffer).toEqual(other(4));
    expect(back.addImage({ buffer: GIF, extension: 'gif' })).toBe(2);
  });
});

describe('the pictures a sheet lists', () => {
  it('gives each picture the id it was added under', async () => {
    const wb = new Workbook();
    const a = wb.addWorksheet('A');
    const b = wb.addWorksheet('B');
    a.getCell('A1').value = 1;
    const first = wb.addImage({ buffer: PNG, extension: 'png' });
    const second = wb.addImage({ buffer: PNG, extension: 'png' });
    a.addImage(second, 'D1:E2');
    a.addImage(first, 'A1:B2');
    b.addImage(first, 'A1:B2');
    // The id a picture was added under, not the order it was placed in.
    expect(a.getImages().map((image) => image.imageId)).toEqual([1, 0]);
    expect(b.getImages().map((image) => image.imageId)).toEqual([0]);

    // Read back, the ids are the file's media parts, counted as a reader
    // meets them — which is how ExcelJS numbers the pictures of a file it
    // reads. One image of the workbook is one part, as ExcelJS writes it,
    // so the same picture on two sheets reads back with one id. The parts
    // come in the order the pictures were **placed** though, not the
    // order `addImage` gave the ids out, so where those differ the
    // numbers are the same set read in another order: ExcelJS answers
    // `[1, 0]` and `[0]` for this one (measured 4.4.0, 2026-12-03).
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(
      back
        .getWorksheet('A')!
        .getImages()
        .map((i) => i.imageId),
    ).toEqual([0, 1]);
    expect(
      back
        .getWorksheet('B')!
        .getImages()
        .map((i) => i.imageId),
    ).toEqual([1]);
  });

  it('gives back a picture that goes straight onto another sheet', async () => {
    const { wb, id } = sheet();
    wb.getWorksheet('S')!.addImage(id, {
      tl: { col: 1.5, row: 1.5 },
      br: { col: 3.5, row: 5.5 },
    });
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    const read = back.getWorksheet('S')!.getImages()[0]!;
    expect(read.range.tl).toEqual({
      nativeCol: 1,
      nativeColOff: 320_000,
      nativeRow: 1,
      nativeRowOff: 90_000,
      // ExcelJS works these out from the native ones, and so do these.
      col: 1.5,
      row: 1.5,
    });
    const copy = new Workbook();
    const into = copy.addWorksheet('T');
    into.getCell('A1').value = 1;
    into.addImage(
      copy.addImage({ buffer: PNG, extension: 'png' }),
      JSON.parse(JSON.stringify(read.range)) as never,
    );
    expect(into.getImages()[0]!.range).toEqual(read.range);
  });

  it('takes the id back in whatever ExcelJS says its type is', () => {
    // Its `getImages()` declares `imageId` as a string where it hands
    // back the number `addImage` gave out (4.4.0), so a picture read
    // there goes in here without a cast.
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addImage(String(id), 'B2:D6');
    expect(ws.getImages()).toHaveLength(1);
    expect(() => ws.addImage('one', 'B2:D6')).toThrow(/has no image/);
    expect(() => ws.addImage(0.5, 'B2:D6')).toThrow(/has no image/);
  });

  it('is frozen, where ExcelJS hands back what it writes from', () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    ws.addImage(id, 'B2:D6');
    const read = ws.getImages()[0]!;
    expect(() => {
      (read as unknown as Record<string, unknown>)['imageId'] = 4;
    }).toThrow(TypeError);
  });
});

describe('the picture behind the cells', () => {
  it('sets a background and reads its id back, as ExcelJS does', async () => {
    const { wb, id } = sheet();
    const ws = wb.getWorksheet('S')!;
    expect(ws.getBackgroundImageId()).toBeUndefined();
    ws.addBackgroundImage(id);
    expect(ws.getBackgroundImageId()).toBe(id);
    const xml = (await partOf(wb, 'xl/worksheets/sheet1.xml'))!;
    expect(xml).toContain('<picture r:id="rId1"/>');

    const bytes = await wb.xlsx.writeBuffer();
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.getWorksheet('S')!.getBackgroundImageId()).toBe(0);
  });

  it('counts a background among the workbook’s images, as ExcelJS does', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const background = wb.addImage({ buffer: GIF, extension: 'gif' });
    const picture = wb.addImage({ buffer: PNG, extension: 'png' });
    ws.addBackgroundImage(background);
    ws.addImage(picture, 'B2:D6');
    const bytes = await wb.xlsx.writeBuffer();
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const read = back.getWorksheet('S')!;
    // ExcelJS numbers by the media parts a reader meets, the background
    // among them: the picture is 1, not 0 (4.4.0 measured, 2026-12-03).
    expect(read.getBackgroundImageId()).toBe(0);
    expect(read.getImages()[0]!.imageId).toBe(1);
  });

  it('shows the last background it was given', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const first = wb.addImage({ buffer: PNG, extension: 'png' });
    const second = wb.addImage({ buffer: GIF, extension: 'gif' });
    ws.addBackgroundImage(first);
    ws.addBackgroundImage(second);
    // ExcelJS writes the last `<picture>` too, but its own getter keeps
    // answering with the first (4.4.0 measured, 2026-12-03).
    expect(ws.getBackgroundImageId()).toBe(second);
    const xml = (await partOf(wb, 'xl/worksheets/sheet1.xml'))!;
    expect(xml).toContain('<picture r:id="rId2"/>');
  });

  it('shows one image behind the cells and on them, in one part', async () => {
    for (const backgroundFirst of [false, true]) {
      const wb = new Workbook();
      const ws = wb.addWorksheet('S');
      const id = wb.addImage({ buffer: PNG, extension: 'png' });
      if (backgroundFirst) {
        ws.addBackgroundImage(id);
        ws.addImage(id, 'B2:D6');
      } else {
        ws.addImage(id, 'B2:D6');
        ws.addBackgroundImage(id);
      }
      const bytes = await wb.xlsx.writeBuffer();
      // ExcelJS holds a workbook's images once, so this is one media
      // part and one id either way (4.4.0 measured, 2026-12-03).
      expect(
        unpack(new Uint8Array(bytes))
          .map((entry) => entry.name)
          .filter((name) => name.startsWith('xl/media/')),
      ).toEqual(['xl/media/image1.png']);
      const back = new Workbook();
      await back.xlsx.load(bytes);
      const read = back.getWorksheet('S')!;
      expect(read.getBackgroundImageId()).toBe(0);
      expect(read.getImages()[0]!.imageId).toBe(0);
    }
  });

  it('numbers images across the sheets by the order they were added', async () => {
    const wb = new Workbook();
    const one = wb.addWorksheet('one');
    const two = wb.addWorksheet('two');
    // The background is given first but lands on the second sheet, so
    // the order the images are written cannot follow the sheets.
    const background = wb.addImage({ buffer: GIF, extension: 'gif' });
    two.addBackgroundImage(background);
    const picture = wb.addImage({ buffer: PNG, extension: 'png' });
    one.addImage(picture, 'B2:D6');
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(back.getWorksheet('two')!.getBackgroundImageId()).toBe(0);
    expect(back.getWorksheet('one')!.getImages()[0]!.imageId).toBe(1);
  });

  it('writes an id again where the part it was in has gone', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    const first = wb.addImage({ buffer: PNG, extension: 'png' });
    const second = wb.addImage({ buffer: GIF, extension: 'gif' });
    ws.addBackgroundImage(first);
    ws.addBackgroundImage(second);
    await wb.xlsx.writeBuffer();
    // The first image's part went with the replacement, so asking for
    // that id again writes the bytes out afresh.
    ws.addBackgroundImage(first);
    const bytes = await wb.xlsx.writeBuffer();
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const read = back.getWorksheet('S')!;
    expect(read.getBackgroundImageId()).toBe(0);
    expect(wb.getImage(read.getBackgroundImageId()!).buffer).toEqual(PNG);
  });

  it('shows an image the file came with, in the part it came in', async () => {
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    sheet.addImage(made.addImage({ buffer: PNG, extension: 'png' }), 'B2:D6');
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    // The picture the file holds, now behind the cells as well: one part.
    ws.addBackgroundImage(ws.getImages()[0]!.imageId);
    const bytes = await wb.xlsx.writeBuffer();
    expect(
      unpack(new Uint8Array(bytes))
        .map((entry) => entry.name)
        .filter((name) => name.startsWith('xl/media/')),
    ).toEqual(['xl/media/image1.png']);
    const back = new Workbook();
    await back.xlsx.load(bytes);
    expect(back.getWorksheet('S')!.getBackgroundImageId()).toBe(0);
  });

  it('writes a loaded image again where its part was swept', async () => {
    const made = new Workbook();
    const sheet = made.addWorksheet('S');
    sheet.getCell('A1').value = 1;
    sheet.addBackgroundImage(made.addImage({ buffer: PNG, extension: 'png' }));
    const wb = new Workbook();
    await wb.xlsx.load(await made.xlsx.writeBuffer());
    const ws = wb.getWorksheet('S')!;
    expect(ws.getBackgroundImageId()).toBe(0);
    // Replacing it sweeps the part the file came with.
    ws.addBackgroundImage(wb.addImage({ buffer: GIF, extension: 'gif' }));
    await wb.xlsx.writeBuffer();
    // Asking for the loaded id again writes those bytes out afresh.
    ws.addBackgroundImage(0);
    const back = new Workbook();
    await back.xlsx.load(await wb.xlsx.writeBuffer());
    expect(await back.getWorksheet('S')!.getBackgroundImageId()).toBe(0);
  });

  it('names an id the workbook does not have', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => ws.addBackgroundImage(7)).toThrow(/has no image 7/);
  });
});

describe('a picture behind a streamed sheet', () => {
  it('takes the image and writes it, as ExcelJS streams one', async () => {
    const out = new PassThrough();
    const chunks: Buffer[] = [];
    out.on('data', (chunk: Buffer) => chunks.push(chunk));
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    // ExcelJS's streaming writer takes `wb.addImage` and
    // `ws.addBackgroundImage`, and no other picture: it has no
    // `ws.addImage` (4.4.0, 2026-12-04).
    const id = writer.addImage({ buffer: PNG, extension: 'png' });
    expect(id).toBe(0);
    const ws = writer.addWorksheet('S');
    ws.addBackgroundImage(id);
    ws.addRow([42]).commit();
    await ws.commit();
    await writer.commit();
    const bytes = new Uint8Array(Buffer.concat(chunks));
    const back = new Workbook();
    await back.xlsx.load(bytes);
    const sheet = back.getWorksheet('S')!;
    expect(sheet.getCell('A1').value).toBe(42);
    expect(sheet.getBackgroundImageId()).toBe(0);
    expect(await sheet.core.backgroundImageData()).toEqual(new Uint8Array(PNG));
  });

  it('writes one part however many sheets show it', async () => {
    const out = new PassThrough();
    const chunks: Buffer[] = [];
    out.on('data', (chunk: Buffer) => chunks.push(chunk));
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const id = writer.addImage({ buffer: PNG, extension: 'png' });
    for (const name of ['A', 'B']) {
      const sheet = writer.addWorksheet(name);
      sheet.addBackgroundImage(id);
      expect(sheet.getBackgroundImageId()).toBe(id);
      sheet.addRow([1]).commit();
      await sheet.commit();
    }
    await writer.commit();
    const bytes = new Uint8Array(Buffer.concat(chunks));
    const back = new Workbook();
    await back.xlsx.load(bytes);
    // One part, named by both sheets.
    expect(back.getWorksheet('A')!.core.backgroundImage).toBe(
      '/xl/media/image1.png',
    );
    expect(back.getWorksheet('B')!.core.backgroundImage).toBe(
      '/xl/media/image1.png',
    );
    // One image, so one id on both sheets — as ExcelJS gives it
    // (4.4.0, 2026-12-04).
    expect(back.getWorksheet('A')!.getBackgroundImageId()).toBe(0);
    expect(back.getWorksheet('B')!.getBackgroundImageId()).toBe(0);
  });

  it('hands back a picture it was given, and says no to a committed sheet', async () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const id = writer.addImage({ buffer: PNG, extension: 'png' });
    expect(writer.getImage(id)).toEqual({
      type: 'image',
      buffer: PNG,
      extension: 'png',
    });
    // Nothing is read here, so every picture is one somebody handed
    // over: the list says what it was given and no file's name.
    expect(writer.media).toEqual([writer.getImage(id)]);
    // And what it gave is the caller's own copy here too.
    writer.media[0]!.buffer![0] = 0;
    expect(writer.getImage(id).buffer).toEqual(PNG);
    const ws = writer.addWorksheet('S');
    expect(ws.getBackgroundImageId()).toBeUndefined();
    ws.addRow([1]).commit();
    await ws.commit();
    // ExcelJS writes what the sheet said when it was committed; saying
    // it afterwards changes nothing there, so it is refused here.
    expect(() => ws.addBackgroundImage(id)).toThrow(/already committed/);
    await writer.commit();
  });

  it('is done once the workbook finished it, told or not', async () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const id = writer.addImage({ buffer: PNG, extension: 'png' });
    const ws = writer.addWorksheet('S');
    ws.addBackgroundImage(id);
    ws.addRow([1]).commit();
    // No `ws.commit()`: the workbook's own finishes the sheet. It is
    // done from the moment that is called, not once it is awaited —
    // a caller that does not wait is still too late.
    const commit = writer.commit();
    expect(() => ws.addBackgroundImage(id)).toThrow(/already committed/);
    await commit;
    expect(ws.committed).toBe(true);
    expect(() => ws.addBackgroundImage(id)).toThrow(/already committed/);
    expect(() => ws.addRow([2])).toThrow(/already committed/);
  });

  it('turns down bytes that are no picture where they are given', () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const good = writer.addImage({ buffer: PNG, extension: 'png' });
    const bad = writer.addImage({
      buffer: new Uint8Array([1, 2, 3]),
      extension: 'png',
    });
    const ws = writer.addWorksheet('S');
    ws.addBackgroundImage(good);
    // Not at the commit, where the caller is long gone.
    expect(() => ws.addBackgroundImage(bad)).toThrow();
    expect(ws.getBackgroundImageId()).toBe(good);
  });

  it('says so for an id the workbook never handed out', () => {
    const out = new PassThrough();
    out.resume();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    const ws = writer.addWorksheet('S');
    expect(() => ws.addBackgroundImage(7)).toThrow(/has no image 7/);
  });
});

describe('the corner of a picture', () => {
  it('says how large its cell is, without listing it', () => {
    // As ExcelJS 4.4.0 says it (2027-01-02).
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getColumn(2).width = 20;
    ws.getRow(2).height = 40;
    ws.addImage(wb.addImage({ buffer: PNG, extension: 'png' }), {
      tl: { col: 1.5, row: 1.5 },
      ext: { width: 9, height: 9 },
    });
    const { range } = ws.getImages()[0]!;
    expect(range.editAs).toBe('oneCell');
    expect(range.tl!.colWidth).toBe(200_000);
    expect(range.tl!.rowHeight).toBe(400_000);
    expect(Object.keys(range.tl!)).not.toContain('colWidth');
  });
});
