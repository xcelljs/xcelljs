import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { NS_MAIN } from '../codec/namespace';
import { OpcPackage } from '../opc';
import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { WriteError, XmlError } from '../util/errors';
import { ZipReader, zipToBytes } from '../zip';
import { type GroupedImageAnchor, planImage } from './image';
import { WorkbookReader } from './stream-reader';
import { WorkbookWriter } from './stream-writer';
import { Workbook } from './workbook';

const FIXTURE = new URL(
  '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
  import.meta.url,
);

/** A PNG header of w × h pixels (enough for xcelljs; not a whole image). */
function png(w: number, h: number): Uint8Array {
  const data = new Uint8Array(24);
  data.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]);
  data.set([0x49, 0x48, 0x44, 0x52], 12);
  new DataView(data.buffer).setUint32(16, w);
  new DataView(data.buffer).setUint32(20, h);
  return data;
}

async function part(bytes: Uint8Array, name: string): Promise<string> {
  return utf8Decode(await (await OpcPackage.open(bytes)).read(name));
}

describe('image input', () => {
  it('places a picture at a cell, at its size or a given one', () => {
    expect(planImage({ data: png(100, 50), at: 'B2' })).toEqual({
      image: { data: png(100, 50), type: 'png' },
      anchor: {
        kind: 'oneCell',
        from: { col: 2, row: 2, colOff: 0, rowOff: 0 },
        cx: 952500,
        cy: 476250,
      },
      name: undefined,
      description: undefined,
    });
    // One size keeps the proportions; an offset moves into the cell.
    const plan = planImage({
      data: png(100, 50),
      at: 'C3',
      height: 10,
      offset: { x: 1.5 },
      name: 'n',
      description: 'd',
    });
    expect(plan.anchor).toEqual({
      kind: 'oneCell',
      from: { col: 3, row: 3, colOff: 14288, rowOff: 0 },
      cx: 190500,
      cy: 95250,
    });
    expect(plan).toMatchObject({ name: 'n', description: 'd' });
    expect(
      planImage({ data: png(100, 50), at: 'A1', width: 10 }).anchor,
    ).toMatchObject({
      cx: 95250,
      cy: 47625,
    });
    expect(
      planImage({
        data: png(1, 1),
        at: 'A1',
        width: 3,
        height: 4,
        offset: { y: 2 },
      }).anchor,
    ).toMatchObject({ from: { rowOff: 19050 }, cx: 28575, cy: 38100 });
  });

  it('stretches a picture over a range', () => {
    expect(planImage({ data: png(1, 1), at: 'B2:D5' }).anchor).toEqual({
      kind: 'twoCell',
      from: { col: 2, row: 2, colOff: 0, rowOff: 0 },
      to: { col: 5, row: 6, colOff: 0, rowOff: 0 },
    });
  });

  it.each([
    [null, TypeError, /an image must be an object/],
    [{ data: [1], at: 'A1' }, TypeError, /Uint8Array/],
    [
      { data: new Uint8Array([1, 2]), at: 'A1' },
      WriteError,
      /unsupported image format/,
    ],
    [
      { data: png(1, 1), at: 'A1', name: 1 },
      TypeError,
      /name must be a string/,
    ],
    [{ data: png(1, 1), at: 'A1', description: '\u0001' }, Error, /U\+0001/],
    [{ data: png(1, 1), at: 1 }, TypeError, /at must be a cell/],
    [{ data: png(1, 1), at: 'nowhere' }, Error, /invalid cell or range/],
    [{ data: png(1, 1), at: 'A1:B2', width: 5 }, WriteError, /cell only/],
    [{ data: png(1, 1), at: 'A1:XFD2' }, WriteError, /past the sheet's last/],
    [
      { data: png(1, 1), at: 'A1:B1048576' },
      WriteError,
      /past the sheet's last/,
    ],
    [
      { data: png(1, 1), at: 'A1', width: 0 },
      TypeError,
      /width must be a positive/,
    ],
    [
      { data: png(1, 1), at: 'A1', height: Infinity },
      TypeError,
      /height must be a positive/,
    ],
    [{ data: png(1, 1), at: 'A1', offset: 3 }, TypeError, /offset must be/],
    [{ data: png(1, 1), at: 'A1', offset: null }, TypeError, /offset must be/],
    [
      { data: png(1, 1), at: 'A1', offset: { x: -1 } },
      TypeError,
      /offset.x must be zero or more/,
    ],
    [
      { data: png(1, 1), at: 'A1', width: 1e308 },
      WriteError,
      /width is too large/,
    ],
    [
      { data: png(1, 1), at: 'A1', width: 1, height: 3e9 },
      WriteError,
      /height is too large/,
    ],
    [
      { data: png(1, 1), at: 'A1', offset: { x: 1e308 } },
      WriteError,
      /offset.x is too large/,
    ],
    // A natural size that large is refused too.
    [
      { data: png(0x7fffffff, 2), at: 'A1', height: 1e4 },
      WriteError,
      /width is too large/,
    ],
  ])('refuses %j', (input, type, message) => {
    expect(() => planImage(input as never)).toThrow(type);
    expect(() => planImage(input as never)).toThrow(message);
  });
});

describe('images API', () => {
  it('stops at a drawing part whose bytes are no text it reads', async () => {
    // The document writes every part it reads back, so one it cannot
    // read it cannot keep — the drawing and its own relationships
    // alike. (The streaming reader's `info()`, which only looks, lists
    // no picture and reads the rest of the sheet.)
    for (const name of [
      '/xl/drawings/drawing1.xml',
      '/xl/drawings/_rels/drawing1.xml.rels',
    ]) {
      const pkg = await OpcPackage.open(readFileSync(FIXTURE));
      pkg.setPart(name, new Uint8Array([0x3c, 0xff, 0xfe]));
      await expect(Workbook.read(await pkg.write())).rejects.toThrow(XmlError);
    }
  });

  it('reads the pictures of a file and keeps them untouched', async () => {
    const bytes = readFileSync(FIXTURE);
    const wb = await Workbook.read(bytes);
    const ws = wb.sheets[0]!;
    expect(ws.images).toEqual([
      {
        id: 2,
        name: 'Picture 1',
        description: 'red.png',
        anchor: {
          type: 'twoCell',
          from: { cell: 'F20', x: 0, y: 0 },
          to: { cell: 'F20', x: 2, y: 2 },
          editAs: 'oneCell',
        },
        link: undefined,
        part: '/xl/media/image1.png',
      },
    ]);
    expect((await ws.imageData(2))?.length).toBe(73);
    expect(await ws.imageData(3)).toBeUndefined(); // the chart is no picture
    expect(wb.sheets[1]!.images).toEqual([]);
  });

  it('lists every kind of anchor', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({ data: png(10, 20), at: 'B2', offset: { x: 3 } });
    ws.addImage({ data: png(10, 20), at: 'C3:D4' });
    expect(ws.images.map((i) => i.anchor)).toEqual([
      {
        type: 'oneCell',
        from: { cell: 'B2', x: 3, y: 0 },
        width: 10,
        height: 20,
      },
      {
        type: 'twoCell',
        from: { cell: 'C3', x: 0, y: 0 },
        to: { cell: 'E5', x: 0, y: 0 },
        editAs: 'twoCell',
      },
    ]);
    // An absolute anchor, read from a file.
    const pkg = await OpcPackage.open(await wb.write());
    const xml = utf8Decode(await pkg.read('/xl/drawings/drawing1.xml'));
    pkg.setPart(
      '/xl/drawings/drawing1.xml',
      utf8Encode(
        xml.replace(
          /<xdr:oneCellAnchor><xdr:from>.*?<\/xdr:from><xdr:ext cx="95250" cy="190500"\/>(.*?)<\/xdr:oneCellAnchor>/,
          '<xdr:absoluteAnchor><xdr:pos x="19050" y="9525"/><xdr:ext cx="95250" cy="190500"/>$1</xdr:absoluteAnchor>',
        ),
      ),
    );
    const back = await Workbook.read(await pkg.write());
    expect(back.sheets[0]!.images[0]!.anchor).toEqual({
      type: 'absolute',
      x: 2,
      y: 1,
      width: 10,
      height: 20,
    });
  });

  it('writes an SVG beside the picture, as Excel does', async () => {
    const svg = utf8Encode(
      '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"/>',
    );
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const id = ws.addImage({ data: png(8, 8), svg, at: 'B2', name: 'Vector' });
    const out = await wb.write();
    const pkg = await OpcPackage.open(out);
    // The raster image is what everything else shows; the SVG sits beside
    // it, named by an extension of the blip — the uri and the namespace
    // are Office's own (PowerPoint's Axis theme writes them).
    expect(pkg.contentTypeOf('/xl/media/image1.png')).toBe('image/png');
    expect(pkg.contentTypeOf('/xl/media/image2.svg')).toBe('image/svg+xml');
    expect(await pkg.read('/xl/media/image2.svg')).toEqual(svg);
    const drawing = await part(out, '/xl/drawings/drawing1.xml');
    expect(drawing).toContain(
      '<a:blip r:embed="rId1"><a:extLst>' +
        '<a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">' +
        '<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/' +
        'drawing/2016/SVG/main" r:embed="rId2"/></a:ext></a:extLst></a:blip>',
    );
    const rels = await part(out, '/xl/drawings/_rels/drawing1.xml.rels');
    expect(rels).toContain('Id="rId2"');
    expect(rels).toContain('Target="../media/image2.svg"');
    // The picture's own bytes are the raster ones.
    expect(await ws.imageData(id)).toEqual(png(8, 8));

    // Removing it takes both parts.
    expect(ws.removeImage(id)).toBe(true);
    const gone = await OpcPackage.open(await wb.write());
    expect(gone.has('/xl/media/image1.png')).toBe(false);
    expect(gone.has('/xl/media/image2.svg')).toBe(false);
  });

  it('writes an SVG from the streaming writer too', async () => {
    const svg = utf8Encode(
      '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"/>',
    );
    const writer = new WorkbookWriter();
    const [bytes] = await Promise.all([
      collectStream(writer.readable),
      (async () => {
        const ws = writer.addSheet('S');
        ws.addImage({ data: png(8, 8), svg, at: 'B2' });
        await ws.addRow(['a']);
        await ws.commit();
        await writer.close();
      })(),
    ]);
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.contentTypeOf('/xl/media/image2.svg')).toBe('image/svg+xml');
    expect(await part(bytes, '/xl/drawings/drawing1.xml')).toContain(
      'asvg:svgBlip',
    );
  });

  it('copies a picture with its SVG', async () => {
    const svg = utf8Encode(
      '<svg xmlns="http://www.w3.org/2000/svg" width="8" height="8"/>',
    );
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const id = ws.addImage({ data: png(8, 8), svg, at: 'B2', name: 'Vector' });
    ws.insertCopiedRows(10, 2);
    const out = await wb.write();
    const drawing = await part(out, '/xl/drawings/drawing1.xml');
    // Both the original and its copy name the SVG.
    expect(drawing.match(/asvg:svgBlip/g)).toHaveLength(2);
    // The copy keeps it when the original goes.
    expect(ws.removeImage(id)).toBe(true);
    const left = await OpcPackage.open(await wb.write());
    expect(left.has('/xl/media/image2.svg')).toBe(true);
    expect(await part(await wb.write(), '/xl/drawings/drawing1.xml')).toContain(
      'asvg:svgBlip',
    );
  });

  it('refuses an svg that is not one', () => {
    const ws = new Workbook().addSheet('S');
    expect(() =>
      ws.addImage({ data: png(8, 8), svg: png(8, 8), at: 'B2' }),
    ).toThrow(/must be an SVG document/);
    expect(() =>
      ws.addImage({
        data: png(8, 8),
        svg: '<svg/>' as unknown as Uint8Array,
        at: 'B2',
      }),
    ).toThrow(/must be a Uint8Array/);
  });

  it('adds and removes pictures on a file with a chart', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const ws = wb.sheets[0]!;
    const id = ws.addImage({ data: png(8, 8), at: 'B22', name: 'New' });
    expect(await ws.imageData(id)).toEqual(png(8, 8));
    expect(ws.removeImage(2)).toBe(true);
    expect(ws.removeImage(2)).toBe(false);
    const out = await wb.write();
    const pkg = await OpcPackage.open(out);
    // The old image went with its picture; the new one is png by default.
    expect(pkg.has('/xl/media/image1.png')).toBe(false);
    expect(pkg.has('/xl/media/image2.png')).toBe(true);
    expect(pkg.contentTypeOf('/xl/media/image2.png')).toBe('image/png');
    const drawing = await part(out, '/xl/drawings/drawing1.xml');
    expect(drawing).toContain('name="Chart 2"');
    expect(drawing).not.toContain('Picture 1');
    expect(await part(out, '/xl/drawings/_rels/drawing1.xml.rels')).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image2.png"/>' +
        '</Relationships>',
    );
    const back = await Workbook.read(out);
    expect(back.sheets[0]!.images.map((i) => [i.id, i.name])).toEqual([
      [4, 'New'],
    ]);
    expect(await back.sheets[0]!.imageData(4)).toEqual(png(8, 8));
  });

  it('keeps an image another drawing still uses', async () => {
    // The Notes sheet gets a drawing of its own showing the same image.
    const pkg = await OpcPackage.open(readFileSync(FIXTURE));
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        sheet.replace('</worksheet>', '<drawing r:id="rId1"/></worksheet>'),
      ),
    );
    await pkg.setRelationships('/xl/worksheets/sheet2.xml', [
      {
        id: 'rId1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing',
        target: '../drawings/drawing9.xml',
      },
    ]);
    const drawing = utf8Decode(await pkg.read('/xl/drawings/drawing1.xml'));
    pkg.setPart(
      '/xl/drawings/drawing9.xml',
      utf8Encode(
        drawing.replace(
          /<xdr:twoCellAnchor><xdr:from><xdr:col>5<\/xdr:col>.*<\/xdr:twoCellAnchor>/,
          '',
        ),
      ),
      'application/vnd.openxmlformats-officedocument.drawing+xml',
    );
    await pkg.setRelationships('/xl/drawings/drawing9.xml', [
      {
        id: 'rId1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image',
        target: '../media/image1.png',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    expect(wb.sheets[1]!.images.map((i) => i.id)).toEqual([2]);
    wb.sheets[0]!.removeImage(2);
    const once = await OpcPackage.open(await wb.write());
    expect(once.has('/xl/media/image1.png')).toBe(true);
    // Once the other picture goes too, so does the image.
    wb.sheets[1]!.removeImage(2);
    const out = await OpcPackage.open(await wb.write());
    expect(out.has('/xl/media/image1.png')).toBe(false);
    expect(out.has('/xl/drawings/drawing9.xml')).toBe(false);
    expect(
      utf8Decode(await out.read('/xl/worksheets/sheet2.xml')),
    ).not.toContain('<drawing');
  });

  it('writes pictures on new sheets, with their content types', async () => {
    const wb = new Workbook();
    wb.addSheet('A').addImage({ data: png(4, 4), at: 'A1' });
    const out = await wb.write();
    const pkg = await OpcPackage.open(out);
    expect(pkg.contentTypeOf('/xl/media/image1.png')).toBe('image/png');
    expect(pkg.contentTypeOf('/xl/drawings/drawing1.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.drawing+xml',
    );
    expect(await part(out, '/xl/worksheets/sheet1.xml')).toContain(
      '<drawing r:id="rId1"/></worksheet>',
    );
    // Writing again writes the image once.
    expect(
      (await OpcPackage.open(await wb.write())).has('/xl/media/image1.png'),
    ).toBe(true);
    expect(await wb.sheets[0]!.imageData(9)).toBeUndefined();
  });

  it('does not remove an image part another sheet took after a save', async () => {
    const wb = new Workbook();
    const first = wb.addSheet('First');
    const second = wb.addSheet('Second');
    const id = second.addImage({ data: png(1, 1), at: 'A1' });
    await wb.write();
    second.removeImage(id);
    await wb.write();
    first.addImage({ data: png(2, 2), at: 'A1' });
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.has('/xl/media/image1.png')).toBe(true);
    expect(pkg.has('/xl/drawings/drawing1.xml')).toBe(true);
  });

  it('keeps its own copy of a Node.js Buffer, shared memory or not', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const buffer = Buffer.from(png(6, 6));
    const id = ws.addImage({ data: buffer, at: 'A1' });
    buffer.fill(0);
    const read = await ws.imageData(id);
    expect(read).toEqual(png(6, 6));
    read!.fill(1);
    expect(await ws.imageData(id)).toEqual(png(6, 6));
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const streamed = Buffer.from(png(7, 7));
    writer.addSheet('S').addImage({ data: streamed, at: 'A1' });
    streamed.fill(0);
    await writer.close();
    const pkg = await OpcPackage.open(await reading);
    expect(await pkg.read('/xl/media/image1.png')).toEqual(png(7, 7));
  });

  it('puts a picture behind a streamed sheet’s cells', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const ws = writer.addSheet('S');
    const bytes = Buffer.from(png(4, 4));
    ws.setBackgroundImage(bytes);
    // A copy of its own, as a picture's bytes are copied.
    bytes.fill(0);
    await ws.addRow([1]);
    await writer.close();
    const pkg = await OpcPackage.open(await reading);
    expect(await pkg.read('/xl/media/image1.png')).toEqual(png(4, 4));
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    // The `<picture>` comes after the rows, where CT_Worksheet puts it.
    expect(sheet).toContain('</sheetData>');
    expect(sheet.indexOf('<picture')).toBeGreaterThan(
      sheet.indexOf('</sheetData>'),
    );
    const read = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(read.backgroundImage).toBe('/xl/media/image1.png');
    expect(await read.backgroundImageData()).toEqual(png(4, 4));
  });

  it('shows a part another streamed sheet wrote, with no bytes of its own', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const first = writer.addSheet('A');
    first.setBackgroundImage(png(4, 4));
    const part = first.backgroundImage!;
    expect(part).toBe('/xl/media/image1.png');
    await first.addRow([1]);
    await first.commit();
    const second = writer.addSheet('B');
    second.setBackgroundImagePart(part);
    expect(second.backgroundImage).toBe(part);
    await second.addRow([2]);
    await writer.close();
    const pkg = await OpcPackage.open(await reading);
    // One part, named by both.
    expect(
      pkg.partNames.filter((name) => name.startsWith('/xl/media/')),
    ).toEqual([part]);
    const file = await Workbook.read(await pkg.write());
    expect(file.sheet('A')!.backgroundImage).toBe(part);
    expect(file.sheet('B')!.backgroundImage).toBe(part);
  });

  it('checks the very part and link it writes', async () => {
    // An object may answer differently each time it is asked.
    const turning = (first: string, then: string) => {
      let asked = 0;
      return () => (asked++ === 0 ? first : then);
    };
    const writer = new WorkbookWriter();
    writer.readable.cancel().catch(() => undefined);
    const wb = new Workbook();
    for (const ws of [writer.addSheet('S'), wb.addSheet('S')]) {
      const part = turning('/xl/workbook.xml', '/xl/media/image1.png');
      expect(() =>
        ws.addImage({
          data: png(1, 1),
          at: 'A1',
          get part() {
            return part();
          },
        }),
      ).toThrow('/xl/workbook.xml');
      const url = turning('', 'http://a/');
      expect(() =>
        ws.addImage({
          data: png(1, 1),
          at: 'A1',
          hyperlink: {
            get url() {
              return url();
            },
          },
        }),
      ).toThrow('a hyperlink address must have');
      expect(() =>
        ws.addImage({ data: png(1, 1), at: 'A1', part: {} as never }),
      ).toThrow('an image part must be a string');
    }
  });

  it('puts a picture only on an image the package has written', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const first = writer.addSheet('A');
    for (const part of ['/xl/workbook.xml', '/xl/media/image1.png'])
      expect(() => first.addImage({ data: png(1, 1), at: 'A1', part })).toThrow(
        `nothing has been written to ${part}`,
      );
    first.addImage({ data: png(1, 1), at: 'A1' });
    await first.commit();
    const second = writer.addSheet('B');
    second.addImage({
      data: png(1, 1),
      at: 'A1',
      part: '/xl/media/image1.png',
    });
    await writer.close();
    const wb = await Workbook.read(await reading);
    expect(wb.sheets.map((s) => s.images[0]!.part)).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image1.png',
    ]);
  });

  it('shows only a part the package has written', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const ws = writer.addSheet('S');
    // A streamed package writes a part and forgets it; one that was
    // never written would leave a relationship pointing at nothing.
    expect(() => ws.setBackgroundImagePart('/xl/media/missing.png')).toThrow(
      /nothing has been written to \/xl\/media\/missing.png/,
    );
    // A part that is there but holds no picture is no picture either.
    ws.note('A1', 'hello');
    await ws.addRow([1]);
    await ws.commit();
    const other = writer.addSheet('T');
    expect(() => other.setBackgroundImagePart('/xl/comments1.xml')).toThrow(
      /holds application\/.*, not an image/,
    );
    await writer.close();
    await reading;
  });

  it('refuses what is no image, and takes one after the rows', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const ws = writer.addSheet('S');
    expect(() => ws.setBackgroundImage('nope' as never)).toThrow(
      /image data must be a Uint8Array/,
    );
    // The `<picture>` is written after the rows, so it may be said
    // any time until the sheet is committed.
    await ws.addRow([1]);
    ws.setBackgroundImage(png(3, 3));
    await writer.close();
    const pkg = await OpcPackage.open(await reading);
    const read = (await Workbook.read(await pkg.write())).sheet('S')!;
    expect(await read.backgroundImageData()).toEqual(png(3, 3));
  });

  it('keeps its own copy of the image bytes', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const buffer = png(5, 5);
    const id = ws.addImage({ data: buffer, at: 'A1' });
    buffer.fill(0); // reused by the caller
    const read = await ws.imageData(id);
    expect(read).toEqual(png(5, 5));
    read!.fill(1);
    expect(await ws.imageData(id)).toEqual(png(5, 5));
    const pkg = await OpcPackage.open(await wb.write());
    expect(await pkg.read('/xl/media/image1.png')).toEqual(png(5, 5));
  });

  it('puts <drawing> before <legacyDrawing> on a sheet with notes too', async () => {
    const order =
      /<drawing r:id="(rId\d+)"\/><legacyDrawing r:id="(rId\d+)"\/><\/worksheet>$/;
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').note = 'note';
    ws.addImage({ data: png(2, 2), at: 'B2' });
    const memory = (
      await part(await wb.write(), '/xl/worksheets/sheet1.xml')
    ).match(order);
    expect(memory).not.toBeNull();
    expect(memory![1]).not.toBe(memory![2]);
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const sheet = writer.addSheet('S');
    sheet.note('A1', 'note');
    sheet.addImage({ data: png(2, 2), at: 'B2' });
    await writer.close();
    const streamed = (
      await part(await reading, '/xl/worksheets/sheet1.xml')
    ).match(order);
    expect(streamed).not.toBeNull();
    expect(streamed![1]).not.toBe(streamed![2]);
  });

  it('streams pictures', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const sheet = writer.addSheet('S');
    sheet.addImage({ data: png(10, 10), at: 'B2', name: 'one' });
    await sheet.addRow(['a']);
    sheet.addImage({ data: png(20, 10), at: 'C3:D4' });
    await sheet.commit();
    expect(() => sheet.addImage({ data: png(1, 1), at: 'A1' })).toThrow(
      WriteError,
    );
    writer.addSheet('T').addImage({ data: png(1, 1), at: 'A1' });
    await writer.close();
    const bytes = await reading;
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.contentTypeOf('/xl/media/image3.png')).toBe('image/png');
    expect(await part(bytes, '/xl/worksheets/sheet1.xml')).toContain(
      '<drawing r:id="rId1"/></worksheet>',
    );
    const wb = await Workbook.read(bytes);
    expect(wb.sheets[0]!.images.map((i) => [i.id, i.name])).toEqual([
      [2, 'one'],
      [3, 'Picture 3'],
    ]);
    expect(await wb.sheets[1]!.imageData(2)).toEqual(png(1, 1));
  });
});

describe('pictures linked to a file outside the workbook', () => {
  const AWAY = 'file:///pictures/away.png';
  const IMAGE =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

  /**
   * A workbook holding one picture whose blip is `blip`, with the drawing's
   * relationships rewritten: what Excel's "Link to File" and "Insert and
   * Link" write, which xcelljs does not write itself.
   */
  async function linked(
    blip: string,
    keepImage: boolean,
    at = 'B2',
  ): Promise<Uint8Array> {
    const book = new Workbook();
    const sheet = book.addSheet('S');
    sheet.addImage({ data: png(64, 64), at, name: 'Away' });
    const pkg = await OpcPackage.open(await book.write());
    const drawing = '/xl/drawings/drawing1.xml';
    const text = utf8Decode(await pkg.read(drawing));
    pkg.setPart(drawing, utf8Encode(text.replace(/<a:blip [^/]*\/>/, blip)));
    await pkg.setRelationships(drawing, [
      ...(keepImage
        ? [{ id: 'rId1', type: IMAGE, target: '../media/image1.png' }]
        : []),
      { id: 'rId2', type: IMAGE, target: AWAY, targetMode: 'External' },
    ]);
    if (!keepImage) await pkg.removePart('/xl/media/image1.png');
    return pkg.write();
  }

  const LINK = '<a:blip r:link="rId2"/>';
  const BOTH = '<a:blip r:embed="rId1" r:link="rId2"/>';

  it('lists one, with nowhere to read its bytes from', async () => {
    const book = await Workbook.read(await linked(LINK, false));
    const sheet = book.sheet('S')!;
    expect(sheet.images).toEqual([
      {
        id: 2,
        name: 'Away',
        description: undefined,
        anchor: {
          type: 'oneCell',
          from: { cell: 'B2', x: 0, y: 0 },
          width: 64,
          height: 64,
        },
        link: AWAY,
      },
    ]);
    expect(await sheet.imageData(2)).toBeUndefined();
  });

  it('reads the bytes of one that holds a copy as well', async () => {
    const book = await Workbook.read(await linked(BOTH, true));
    const sheet = book.sheet('S')!;
    expect(sheet.images[0]!.link).toBe(AWAY);
    expect(await sheet.imageData(2)).toEqual(png(64, 64));
  });

  it('removes one with the relationship that leads outside', async () => {
    const book = await Workbook.read(await linked(LINK, false));
    expect(book.sheet('S')!.removeImage(2)).toBe(true);
    const pkg = await OpcPackage.open(await book.write());
    // The drawing went with its last picture, and nothing points away.
    expect(pkg.has('/xl/drawings/drawing1.xml')).toBe(false);
    expect(utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'))).not.toMatch(
      /<drawing/,
    );
  });

  it('copies one with its row, sharing the relationship', async () => {
    const book = await Workbook.read(await linked(LINK, false));
    const sheet = book.sheet('S')!;
    // Row 2 holds the picture; its copy lands on row 10.
    sheet.insertCopiedRows(10, 2);
    const written = await book.write();
    const again = await Workbook.read(written);
    const copies = again.sheet('S')!.images;
    expect(copies.map((image) => image.link)).toEqual([AWAY, AWAY]);
    expect(copies[0]!.id).not.toBe(copies[1]!.id);
    const rels = await part(written, '/xl/drawings/_rels/drawing1.xml.rels');
    // One relationship, shared, and it is the external one.
    expect(rels.match(/<Relationship /g)).toHaveLength(1);
    expect(rels).toContain(`Target="${AWAY}" TargetMode="External"`);
    // It stays while the copy still points away.
    const sheetAgain = again.sheet('S')!;
    expect(sheetAgain.removeImage(copies[0]!.id)).toBe(true);
    expect(
      await part(await again.write(), '/xl/drawings/_rels/drawing1.xml.rels'),
    ).toContain(`Target="${AWAY}"`);
  });

  it('copies the sheet with one, external relationship and all', async () => {
    const book = await Workbook.read(await linked(LINK, false));
    const copy = book.copySheet('S');
    const written = await book.write();
    expect(copy.images.map((image) => image.link)).toEqual([AWAY]);
    expect(
      await part(written, '/xl/drawings/_rels/drawing2.xml.rels'),
    ).toContain(`Target="${AWAY}" TargetMode="External"`);
    // The original keeps its own.
    expect(
      await part(written, '/xl/drawings/_rels/drawing1.xml.rels'),
    ).toContain(`Target="${AWAY}" TargetMode="External"`);
  });

  it('takes one away with the rows it covers', async () => {
    // Over a range, so deleting every row it covers takes it, as Excel does.
    const book = await Workbook.read(await linked(LINK, false, 'B2:D6'));
    const sheet = book.sheet('S')!;
    sheet.deleteRows(1, 8);
    expect(sheet.images).toEqual([]);
    const pkg = await OpcPackage.open(await book.write());
    expect(pkg.has('/xl/drawings/drawing1.xml')).toBe(false);
  });

  it('gives the link to the streaming reader too', async () => {
    const bytes = await linked(LINK, false);
    const reader = await WorkbookReader.open(bytes);
    const { images } = await reader.sheets[0]!.info();
    expect(images.map((image) => image.link)).toEqual([AWAY]);
  });

  it('lists a picture inside a group, and both readers agree', async () => {
    // The group hangs on a `twoCellAnchor` and maps its children into that
    // box: Excel 16.115 drew such a group the size of its anchor's cells,
    // not of its own `ext` (2026-11-25).
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({ data: png(8, 8), at: 'B2', name: 'loose' });
    const bytes = await withGroup(await wb.write());
    const anchor = {
      type: 'group',
      group: {
        type: 'twoCell',
        from: { cell: 'B2', x: 0, y: 0 },
        to: { cell: 'D4', x: 0, y: 0 },
        editAs: 'oneCell',
      },
      box: { x: 0.5, y: 0, width: 0.5, height: 1 },
    };
    const read = await Workbook.read(bytes);
    const images = read.sheets[0]!.images;
    expect(images.map((i) => [i.name, i.anchor])).toEqual([['inside', anchor]]);
    expect((await read.sheets[0]!.imageData(images[0]!.id))?.length).toBe(
      png(8, 8).length,
    );
    expect(() => read.sheets[0]!.removeImage(images[0]!.id)).toThrow(
      WriteError,
    );
    // Rows that move the anchor move the group with it; where a picture
    // sits inside the group is a fraction, so that does not change.
    const moved = await Workbook.read(bytes);
    const sheet = moved.sheets[0]!;
    sheet.insertRows(1, 2);
    const after = sheet.images[0]!.anchor as GroupedImageAnchor;
    expect([after.group, after.box?.x, after.box?.width]).toEqual([
      {
        ...anchor.group,
        from: { cell: 'B4', x: 0, y: 0 },
        to: { cell: 'D6', x: 0, y: 0 },
      },
      0.5,
      0.5,
    ]);
    // And it survives a write and a read.
    expect(
      (await Workbook.read(await moved.write())).sheets[0]!.images[0]!.anchor,
    ).toEqual(after);
    // Deleting the group's rows is refused: xcelljs does not edit groups.
    expect(() => sheet.deleteRows(1, 20)).toThrow(
      /would delete the drawing anchored at B4/,
    );
    // A copy of the rows lists the copied group's picture, with its own id.
    sheet.insertCopiedRows(20, 4, 3);
    expect(sheet.images.map((i) => i.name)).toEqual(['inside', 'inside']);
    expect(new Set(sheet.images.map((i) => i.id)).size).toBe(2);
    // The streaming reader lists it the same way.
    const reader = await WorkbookReader.open(bytes);
    const { images: streamed } = await reader.sheets[0]!.info();
    expect(streamed.map((i) => [i.name, i.anchor])).toEqual([
      ['inside', anchor],
    ]);
  });
});

describe('a picture pinned between two points', () => {
  it('takes the points a read gives back, offsets and all', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addImage({
      data: png(100, 50),
      at: {
        from: { cell: 'B2', x: 320_000 / 9525, y: 90_000 / 9525 },
        to: { cell: 'D6', x: 320_000 / 9525, y: 90_000 / 9525 },
      },
      editAs: 'oneCell',
    });
    const xml = await part(await wb.write(), '/xl/drawings/drawing1.xml');
    // The pixels come back as the EMUs they were made from.
    expect(xml).toContain(
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>320000</xdr:colOff>' +
        '<xdr:row>1</xdr:row><xdr:rowOff>90000</xdr:rowOff></xdr:from>' +
        '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>320000</xdr:colOff>' +
        '<xdr:row>5</xdr:row><xdr:rowOff>90000</xdr:rowOff></xdr:to>',
    );
    expect(xml).toContain('<xdr:twoCellAnchor editAs="oneCell"');
    expect(ws.images[0]!.anchor).toEqual({
      type: 'twoCell',
      from: { cell: 'B2', x: 320_000 / 9525, y: 90_000 / 9525 },
      to: { cell: 'D6', x: 320_000 / 9525, y: 90_000 / 9525 },
      editAs: 'oneCell',
    });
  });

  it('takes two bare points, which is a range by another name', () => {
    expect(
      planImage({
        data: png(10, 10),
        at: { from: { cell: 'B2' }, to: { cell: 'D6' } },
      }).anchor,
    ).toEqual({
      kind: 'twoCell',
      from: { col: 2, row: 2, colOff: 0, rowOff: 0 },
      to: { col: 4, row: 6, colOff: 0, rowOff: 0 },
    });
  });

  it('says how it follows its cells, or lets the file say', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addImage({ data: png(10, 10), at: 'B2:D6', editAs: 'absolute' });
    // Left off where it is `twoCell`, which is what a missing one means.
    ws.addImage({ data: png(10, 10), at: 'F2:G3' });
    const xml = await part(await wb.write(), '/xl/drawings/drawing1.xml');
    expect(xml).toContain('<xdr:twoCellAnchor editAs="absolute"');
    expect(xml).toContain('<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col>');
    expect(ws.images.map((image) => image.anchor.type)).toEqual([
      'twoCell',
      'twoCell',
    ]);
  });

  it('names what it cannot pin', () => {
    const data = png(10, 10);
    expect(() => planImage({ data, at: 7 as never })).toThrow(
      /at must be a cell/,
    );
    expect(() =>
      planImage({
        data,
        at: { from: { cell: 'B2' }, to: { cell: 'D6' } },
        width: 10,
      }),
    ).toThrow(/takes its size from them/);
    expect(() =>
      planImage({ data, at: { from: 'B2' as never, to: { cell: 'D6' } } }),
    ).toThrow(/from must be \{ cell, x\?, y\? \}/);
    expect(() =>
      planImage({
        data,
        at: { from: { cell: 'nowhere' }, to: { cell: 'D6' } },
      }),
    ).toThrow(/invalid cell: nowhere/);
    expect(() =>
      planImage({
        data,
        at: { from: { cell: 'B2', x: -1 }, to: { cell: 'D6' } },
      }),
    ).toThrow(/from\.x must be zero or more pixels/);
    expect(() =>
      planImage({ data, at: 'B2', width: 10, height: 10, editAs: 'oneCell' }),
    ).toThrow(/give it with a range or two points/);
    expect(() =>
      planImage({ data, at: 'B2:D6', editAs: 'sideways' as never }),
    ).toThrow(/editAs must be one of/);
  });

  it('says which part holds a picture\u2019s bytes', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addImage({ data: png(10, 10), at: 'B2:D6' });
    ws.addImage({ data: png(10, 10), at: 'F2:G3' });
    // Each picture written here gets a part of its own.
    expect(ws.images.map((image) => image.part)).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.png',
    ]);
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.images.map((image) => image.part)).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.png',
    ]);
  });
});

describe('the part a picture\u2019s bytes are in', () => {
  it('is named without reading every picture of the sheet', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const first = ws.addImage({ data: png(10, 10), at: 'B2:D6' });
    const second = ws.addImage({ data: png(10, 10), at: 'F2:G3' });
    expect(ws.imagePart(first)).toBe('/xl/media/image1.png');
    expect(ws.imagePart(second)).toBe('/xl/media/image2.png');
    expect(ws.imagePart(99)).toBeUndefined();
    // The same answer the whole list gives, and the same after a read.
    expect(ws.images.map((image) => image.part)).toEqual([
      ws.imagePart(first),
      ws.imagePart(second),
    ]);
    const back = (await Workbook.read(await wb.write())).sheet('S')!;
    expect(back.imagePart(back.images[0]!.id)).toBe('/xl/media/image1.png');
  });

  it('is in the package, in the order the package holds it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.addImage({ data: png(10, 10), at: 'B2:D6' });
    const names = (await Workbook.read(await wb.write())).partNames;
    // A reader meets the parts in this order, which is how one numbers
    // what it finds; the names need not be in step with it.
    expect(names).toContain('/xl/media/image1.png');
    expect(names).toContain('/xl/worksheets/sheet1.xml');
    // Every name is a part of the package, each once.
    expect(new Set(names).size).toBe(names.length);
    expect(new Workbook().partNames).toEqual([]);
  });
});

/** The workbook again, with its drawing replaced by one holding a group. */
async function withGroup(bytes: Uint8Array): Promise<Uint8Array> {
  const xdr =
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const r =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const at = (tag: string, col: number, row: number) =>
    `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  const drawing =
    `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${r}">` +
    `<xdr:twoCellAnchor editAs="oneCell">${at('from', 1, 1)}${at('to', 3, 3)}` +
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
    `<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/>` +
    `<a:chOff x="0" y="0"/><a:chExt cx="200" cy="200"/></a:xfrm></xdr:grpSpPr>` +
    `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="inside"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
    `<xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>` +
    `<xdr:spPr><a:xfrm><a:off x="100" y="0"/><a:ext cx="100" cy="200"/></a:xfrm></xdr:spPr></xdr:pic>` +
    `</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;
  const zip = await ZipReader.open(bytes);
  const entries: [string, Uint8Array][] = [];
  for (const entry of zip.entries)
    entries.push([
      entry.name,
      entry.name === 'xl/drawings/drawing1.xml'
        ? utf8Encode(drawing)
        : await entry.bytes(),
    ]);
  return zipToBytes(entries);
}

describe('a picture that is linked', () => {
  it('writes the link as an external relationship of the drawing', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/', tooltip: 'go there' },
    });
    ws.addImage({ data: png(10, 10), at: 'E2', width: 50, height: 20 });
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    const drawing = await pkg.readText('/xl/drawings/drawing1.xml');
    // `<a:hlinkClick>` is CT_NonVisualDrawingProps's first child.
    expect(drawing).toContain(
      '<xdr:cNvPr id="2" name="Picture 2"><a:hlinkClick r:id="rId2" tooltip="go there"/></xdr:cNvPr>',
    );
    expect(drawing).toContain('<xdr:cNvPr id="3" name="Picture 3"/>');
    const rels = await pkg.readText('/xl/drawings/_rels/drawing1.xml.rels');
    expect(rels).toContain(
      '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com/" TargetMode="External"/>',
    );

    const [linked, plain] = (await Workbook.read(bytes)).sheets[0]!.images;
    expect(linked!.hyperlink).toEqual({
      url: 'https://example.com/',
      tooltip: 'go there',
    });
    expect(plain!.hyperlink).toBeUndefined();
  });

  it('leaves the tip out where there is none', async () => {
    const wb = new Workbook();
    wb.addSheet('S').addImage({
      data: png(10, 10),
      at: 'B2:D6',
      hyperlink: { url: 'https://example.com/' },
    });
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.readText('/xl/drawings/drawing1.xml')).toContain(
      '<a:hlinkClick r:id="rId2"/>',
    );
    expect(
      (await Workbook.read(bytes)).sheets[0]!.images[0]!.hyperlink,
    ).toEqual({ url: 'https://example.com/' });
  });

  it('takes the link away with the picture', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const id = ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/' },
    });
    ws.addImage({ data: png(10, 10), at: 'E2', width: 50, height: 20 });
    expect(ws.removeImage(id)).toBe(true);
    const pkg = await OpcPackage.open(await wb.write());
    const rels = await pkg.readText('/xl/drawings/_rels/drawing1.xml.rels');
    expect(rels).not.toContain('hyperlink');
  });

  it('refuses a link the file could not carry', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const at = { data: png(10, 10), at: 'B2', width: 10, height: 10 };
    expect(() =>
      ws.addImage({ ...at, hyperlink: 'https://example.com/' as never }),
    ).toThrow(/an image hyperlink must be an object/);
    expect(() => ws.addImage({ ...at, hyperlink: {} as never })).toThrow(
      /needs a url/,
    );
    expect(() =>
      ws.addImage({ ...at, hyperlink: { url: 'x'.repeat(2080) } }),
    ).toThrow(/1–2079 characters/);
    expect(() =>
      ws.addImage({
        ...at,
        hyperlink: { url: 'https://example.com/', tooltip: 'x'.repeat(256) },
      }),
    ).toThrow(/tooltip allows 255/);
    expect(() =>
      ws.addImage({ ...at, hyperlink: { url: 7 as never } }),
    ).toThrow(/url must be a string/);
  });

  it('keeps the link when the picture is moved by a row edit', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({
      data: png(10, 10),
      at: 'B5',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/', tooltip: 'go there' },
    });
    // The picture's markup is built again where it lands, and the link
    // has to be built with it.
    ws.insertRows(2, 2);
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.readText('/xl/drawings/drawing1.xml')).toContain(
      '<a:hlinkClick r:id="rId2" tooltip="go there"/>',
    );
    const image = (await Workbook.read(bytes)).sheets[0]!.images[0]!;
    expect(image.anchor).toMatchObject({ from: { cell: 'B7' } });
    expect(image.hyperlink).toEqual({
      url: 'https://example.com/',
      tooltip: 'go there',
    });
  });

  it('keeps the link on the copy a row copy makes', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({
      data: png(10, 10),
      at: 'B2:C3',
      hyperlink: { url: 'https://example.com/' },
    });
    ws.insertCopiedRows(10, 2, 2);
    const read = await Workbook.read(await wb.write());
    const links = read.sheets[0]!.images.map((i) => i.hyperlink?.url);
    expect(links).toEqual(['https://example.com/', 'https://example.com/']);
  });

  it('links a picture a streamed sheet writes', async () => {
    const writer = new WorkbookWriter();
    const reading = collectStream(writer.readable);
    const sheet = writer.addSheet('S');
    sheet.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/', tooltip: 'go there' },
    });
    await sheet.commit();
    await writer.close();
    const bytes = await reading;
    expect(
      (await Workbook.read(bytes)).sheets[0]!.images[0]!.hyperlink,
    ).toEqual({ url: 'https://example.com/', tooltip: 'go there' });
  });

  it('takes the link away with a picture read from a file', async () => {
    const first = new Workbook();
    const ws = first.addSheet('S');
    const id = ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/' },
    });
    ws.addImage({ data: png(10, 10), at: 'E2', width: 50, height: 20 });
    const read = await Workbook.read(await first.write());
    // The refs of a picture read from a file are the `r:id`s found under
    // it, so the link's own relationship has to be one of them.
    expect(read.sheets[0]!.removeImage(id)).toBe(true);
    const pkg = await OpcPackage.open(await read.write());
    expect(
      await pkg.readText('/xl/drawings/_rels/drawing1.xml.rels'),
    ).not.toContain('hyperlink');
  });

  it('follows the sheet a link points into when it is renamed', async () => {
    const first = new Workbook();
    first.addSheet('S').addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: '#Targets!A1' },
    });
    first.addSheet('Targets').cell('A1').value = 'here';
    const bytes = await first.write();

    // Read back without ever asking for the pictures: the link still has
    // to be found, since it lives in the drawing's relationships.
    const wb = await Workbook.read(bytes);
    wb.sheet('Targets')!.name = 'New Targets';
    const read = await Workbook.read(await wb.write());
    expect(read.sheets[0]!.images[0]!.hyperlink).toEqual({
      url: "#'New Targets'!A1",
    });

    const other = await Workbook.read(bytes);
    expect(() => other.removeSheet('Targets')).toThrow(
      /a picture is linked into it \(#Targets!A1\)/,
    );
  });

  it('follows a rename for a picture added here, and one inside a group', async () => {
    // Added here: the relationship is in `addedRelationships`, not in the
    // list read from a file.
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: '#Targets!A1' },
    });
    // A second link pointing somewhere else, and a picture with none:
    // the rename leaves both as they are.
    ws.addImage({
      data: png(10, 10),
      at: 'E2',
      width: 50,
      height: 20,
      hyperlink: { url: '#Other!A1' },
    });
    ws.addImage({ data: png(10, 10), at: 'H2', width: 50, height: 20 });
    wb.addSheet('Targets');
    wb.addSheet('Other');
    // A sheet with no drawing at all is passed over, here and on a drop.
    wb.addSheet('Plain').cell('A1').value = 1;
    wb.removeSheet('Plain');
    wb.sheet('Targets')!.name = 'Moved';
    expect(ws.images.map((i) => i.hyperlink?.url)).toEqual([
      '#Moved!A1',
      '#Other!A1',
      undefined,
    ]);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.images[0]!.hyperlink,
    ).toEqual({ url: '#Moved!A1' });

    // Inside a group: listed and read, so its address moves too.
    const grouped = await Workbook.read(await linkedGroup(await wb.write()));
    expect(grouped.sheets[0]!.images[0]!.hyperlink).toEqual({
      url: '#Moved!A1',
    });
    grouped.sheet('Moved')!.name = 'Moved again';
    expect(grouped.sheets[0]!.images[0]!.hyperlink).toEqual({
      url: "#'Moved again'!A1",
    });
  });

  it('leaves a link outside the workbook alone when a sheet is renamed', async () => {
    const wb = new Workbook();
    wb.addSheet('S').addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/#Targets!A1' },
    });
    wb.addSheet('Targets');
    wb.sheet('Targets')!.name = 'New Targets';
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.images[0]!.hyperlink,
    ).toEqual({ url: 'https://example.com/#Targets!A1' });
    expect(() => wb.removeSheet('New Targets')).not.toThrow();
  });

  it('holds a link of its own, which nothing outside can change', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const given = { url: 'https://a.example/', tooltip: 'one' };
    ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: given,
    });
    // The caller's object is theirs, as the image bytes are.
    given.url = 'https://b.example/';
    given.tooltip = 'two';
    expect(ws.images[0]!.hyperlink).toEqual({
      url: 'https://a.example/',
      tooltip: 'one',
    });
    // And what a read hands back cannot be changed into a lie either.
    const link = ws.images[0]!.hyperlink!;
    expect(() => {
      (link as { url: string }).url = 'https://c.example/';
    }).toThrow(TypeError);
    expect(
      (await Workbook.read(await wb.write())).sheets[0]!.images[0]!.hyperlink,
    ).toEqual({ url: 'https://a.example/', tooltip: 'one' });
  });

  it('carries the link into a copy of the sheet', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'original';
    ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 60,
      height: 30,
      hyperlink: { url: 'https://example.com/', tooltip: 'go there' },
    });
    wb.copySheet('S', 'Copy');
    const read = await Workbook.read(await wb.write());
    for (const sheet of read.sheets)
      expect(sheet.images[0]!.hyperlink).toEqual({
        url: 'https://example.com/',
        tooltip: 'go there',
      });
  });

  it('reads nothing from a click that leads into the file', async () => {
    const wb = new Workbook();
    wb.addSheet('S').addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/' },
    });
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    const rels = (
      await pkg.readText('/xl/drawings/_rels/drawing1.xml.rels')
    ).replace(' TargetMode="External"', '');
    pkg.setPart('/xl/drawings/_rels/drawing1.xml.rels', utf8Encode(rels));
    const read = await Workbook.read(await pkg.write());
    expect(read.sheets[0]!.images[0]!.hyperlink).toBeUndefined();
  });

  it('reads nothing from a click with no relationship on it', async () => {
    const wb = new Workbook();
    wb.addSheet('S').addImage({
      data: png(10, 10),
      at: 'B2',
      width: 50,
      height: 20,
      hyperlink: { url: 'https://example.com/' },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const drawing = (await pkg.readText('/xl/drawings/drawing1.xml')).replace(
      '<a:hlinkClick r:id="rId2"/>',
      '<a:hlinkClick/>',
    );
    pkg.setPart('/xl/drawings/drawing1.xml', utf8Encode(drawing));
    const read = await Workbook.read(await pkg.write());
    expect(read.sheets[0]!.images[0]!.hyperlink).toBeUndefined();
  });
});

/** The workbook again, with its drawing holding a linked picture in a group. */
async function linkedGroup(bytes: Uint8Array): Promise<Uint8Array> {
  const pkg = await OpcPackage.open(bytes);
  const xdr =
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const a = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const r =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const at = (tag: string, col: number, row: number) =>
    `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;
  pkg.setPart(
    '/xl/drawings/drawing1.xml',
    utf8Encode(
      `<?xml version="1.0"?><xdr:wsDr xmlns:xdr="${xdr}" xmlns:a="${a}" xmlns:r="${r}">` +
        `<xdr:twoCellAnchor editAs="oneCell">${at('from', 1, 1)}${at('to', 3, 3)}` +
        `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
        `<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/>` +
        `<a:chOff x="0" y="0"/><a:chExt cx="200" cy="200"/></a:xfrm></xdr:grpSpPr>` +
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="inside">` +
        `<a:hlinkClick r:id="rId2"/></xdr:cNvPr><xdr:cNvPicPr/></xdr:nvPicPr>` +
        `<xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>` +
        `<xdr:spPr><a:xfrm><a:off x="100" y="0"/><a:ext cx="100" cy="200"/></a:xfrm></xdr:spPr></xdr:pic>` +
        `</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    ),
  );
  return pkg.write();
}

describe('the picture behind the cells', () => {
  it('writes it as the sheet’s own part, and reads it back', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'behind me is a picture';
    expect(ws.backgroundImage).toBeUndefined();
    expect(await ws.backgroundImageData()).toBeUndefined();
    ws.setBackgroundImage(png(10, 10));
    expect(ws.backgroundImage).toBe('/xl/media/image1.png');
    expect(await ws.backgroundImageData()).toEqual(png(10, 10));

    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    const sheet = await pkg.readText('/xl/worksheets/sheet1.xml');
    // CT_Worksheet puts `<picture>` after the drawings and before the
    // tables; it is the sheet's element, not a drawing's.
    expect(sheet).toContain('<picture r:id="rId1"/>');
    expect(
      await pkg.readText('/xl/worksheets/_rels/sheet1.xml.rels'),
    ).toContain(
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>',
    );
    const read = (await Workbook.read(bytes)).sheets[0]!;
    expect(read.backgroundImage).toBe('/xl/media/image1.png');
    expect(await read.backgroundImageData()).toEqual(png(10, 10));
  });

  it('replaces the one there, and takes the old part with it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setBackgroundImage(png(10, 10));
    ws.setBackgroundImage(png(20, 20));
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([
      '/xl/media/image2.png',
    ]);
    expect(
      (await Workbook.read(await pkg.write())).sheets[0]!.backgroundImage,
    ).toBe('/xl/media/image2.png');
  });

  it('takes it away, and says when there was none', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    expect(ws.removeBackgroundImage()).toBe(false);
    ws.setBackgroundImage(png(10, 10));
    expect(ws.removeBackgroundImage()).toBe(true);
    expect(ws.backgroundImage).toBeUndefined();
    const pkg = await OpcPackage.open(await wb.write());
    expect(await pkg.readText('/xl/worksheets/sheet1.xml')).not.toContain(
      '<picture',
    );
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([]);
  });

  it('keeps a part another sheet is showing', async () => {
    const wb = new Workbook();
    wb.addSheet('S').setBackgroundImage(png(10, 10));
    wb.addSheet('T').setBackgroundImage(png(20, 20));
    // Point the second sheet at the first sheet's part, so one part
    // stands behind both.
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/worksheets/_rels/sheet2.xml.rels',
      utf8Encode(
        (await pkg.readText('/xl/worksheets/_rels/sheet2.xml.rels')).replace(
          'image2.png',
          'image1.png',
        ),
      ),
    );
    const shared = await Workbook.read(await pkg.write());
    expect(shared.sheets.map((s) => s.backgroundImage)).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image1.png',
    ]);
    shared.sheets[0]!.removeBackgroundImage();
    const after = await OpcPackage.open(await shared.write());
    // The other sheet still names it, so the part stays. (image2.png is
    // in the package too: the surgery above left it there, and nothing
    // offered it up.)
    expect(after.partNames).toContain('/xl/media/image1.png');
    expect(
      (await Workbook.read(await after.write())).sheets[1]!.backgroundImage,
    ).toBe('/xl/media/image1.png');
  });

  it('leaves the part it reads where it is when a picture is added', async () => {
    const first = new Workbook();
    first.addSheet('S').setBackgroundImage(png(10, 10));
    const wb = await Workbook.read(await first.write());
    const ws = wb.sheets[0]!;
    expect(ws.backgroundImage).toBe('/xl/media/image1.png');
    // The new picture takes a part name of its own, not the one the
    // background is already showing.
    ws.addImage({ data: png(20, 20), at: 'B2', width: 10, height: 10 });
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.png',
    ]);
  });

  it('shows a part the workbook already holds, without copying it', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const id = ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 10,
      height: 10,
    });
    const part = ws.imagePart(id)!;
    ws.setBackgroundImagePart(part);
    expect(ws.backgroundImage).toBe(part);
    expect(await ws.backgroundImageData()).toEqual(png(10, 10));
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([
      part,
    ]);
    const read = (await Workbook.read(bytes)).sheets[0]!;
    expect(read.backgroundImage).toBe(part);
    expect(read.images[0]!.part).toBe(part);
    expect(() => ws.setBackgroundImagePart('/xl/media/nope.png')).toThrow(
      /no image part/,
    );
    // A part the package holds that says it is something else: showing
    // it would leave Excel with a background pointing at XML, which is
    // a file it has to repair. The streaming writer says the same.
    const withXml = await OpcPackage.open(bytes);
    withXml.setPart('/xl/media/extra.xml', new TextEncoder().encode('<a/>'));
    const odd = (await Workbook.read(await withXml.write())).sheets[0]!;
    expect(() => odd.setBackgroundImagePart('/xl/media/extra.xml')).toThrow(
      /holds application\/xml, not an image/,
    );
    for (const at of [
      '/xl/media/extra.xml',
      '/xl/workbook.xml',
      '/_rels/.rels',
    ])
      expect(() =>
        odd.addImage({ data: png(1, 1), at: 'A1', part: at }),
      ).toThrow(/not an image/);
    // Nor is one that a table here is about to be written to, or a name
    // nobody has written or will.
    odd.addTable({ name: 'T', ref: 'F1:F2', columns: ['a'] });
    for (const at of [
      '/xl/tables/table1.xml',
      '/evil.exe',
      '/xl/../../x.png',
    ]) {
      expect(() =>
        odd.addImage({ data: png(1, 1), at: 'A1', part: at }),
      ).toThrow(/no image part/);
      expect(() => odd.setBackgroundImagePart(at)).toThrow(/no image part/);
    }
    // One the package holds without saying what is in it is no picture
    // either: a background must point at bytes a reader can draw. The
    // package's own `setPart` asks for a content type, so this one is
    // put in through the zip, the way a file from elsewhere arrives.
    const zip = await ZipReader.open(bytes);
    const entries: [string, Uint8Array][] = [];
    for (const entry of zip.entries)
      entries.push([entry.name, await entry.bytes()]);
    entries.push(['xl/media/extra.bin', new Uint8Array([1, 2, 3])]);
    const quiet = (await Workbook.read(await zipToBytes(entries))).sheets[0]!;
    expect(() => quiet.setBackgroundImagePart('/xl/media/extra.bin')).toThrow(
      /does not say it holds an image/,
    );
  });

  it('puts a picture on the part the background already shows', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setBackgroundImage(png(10, 10));
    const part = ws.backgroundImage!;
    ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 10,
      height: 10,
      part,
    });
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([
      part,
    ]);
  });

  it('keeps the bytes of a background a copy of the sheet still shows', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setBackgroundImage(png(10, 10));
    wb.copySheet('S', 'Copy');
    // The original lets its picture go before anything is written, so
    // the bytes live only in what it is letting go of.
    ws.setBackgroundImage(png(20, 20));
    const bytes = await wb.write();
    const read = await Workbook.read(bytes);
    expect(read.sheets.map((s) => s.backgroundImage)).toEqual([
      '/xl/media/image2.png',
      '/xl/media/image1.png',
    ]);
    expect(await read.sheets[1]!.backgroundImageData()).toEqual(png(10, 10));
  });

  it('keeps a copy’s background when the sheet it came from goes', async () => {
    const first = new Workbook();
    first.addSheet('S').setBackgroundImage(png(10, 10));
    const wb = await Workbook.read(await first.write());
    wb.copySheet('S', 'Copy');
    wb.removeSheet('S');
    const read = await Workbook.read(await wb.write());
    expect(read.sheets[0]!.backgroundImage).toBe('/xl/media/image1.png');
    expect(await read.sheets[0]!.backgroundImageData()).toEqual(png(10, 10));
  });

  it('finds a <picture> that declares the prefix it is written with', async () => {
    const first = new Workbook();
    first.addSheet('S').setBackgroundImage(png(10, 10));
    const pkg = await OpcPackage.open(await first.write());
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        (await pkg.readText('/xl/worksheets/sheet1.xml')).replace(
          '<picture r:id="rId1"/>',
          `<q:picture xmlns:q="${NS_MAIN}" r:id="rId1"><!--note--></q:picture>`,
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    expect(wb.sheets[0]!.backgroundImage).toBe('/xl/media/image1.png');
    // One sheet holds one `<picture>`: the one the file wrote is the
    // one that changes, rather than a second being written beside it.
    wb.sheets[0]!.setBackgroundImage(png(20, 20));
    const after = await OpcPackage.open(await wb.write());
    const sheet = await after.readText('/xl/worksheets/sheet1.xml');
    expect(sheet.match(/<[^/!?][^>]*picture/g)).toHaveLength(1);
    expect(sheet).toContain(
      `<q:picture xmlns:q="${NS_MAIN}" r:id="rId2"><!--note--></q:picture>`,
    );
  });

  it('keeps everything else a <picture> the file wrote says', async () => {
    const first = new Workbook();
    first.addSheet('S').setBackgroundImage(png(10, 10));
    const pkg = await OpcPackage.open(await first.write());
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        (await pkg.readText('/xl/worksheets/sheet1.xml')).replace(
          '<picture r:id="rId1"/>',
          '<picture r:id="rId1"><!--keep-bg-note--></picture>',
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.sheets[0]!.setBackgroundImage(png(20, 20));
    const after = await OpcPackage.open(await wb.write());
    expect(await after.readText('/xl/worksheets/sheet1.xml')).toContain(
      '<picture r:id="rId2"><!--keep-bg-note--></picture>',
    );
  });

  it('copies a background the file loads from outside the package', async () => {
    const first = new Workbook();
    first.addSheet('S').setBackgroundImage(png(10, 10));
    const pkg = await OpcPackage.open(await first.write());
    // A `<picture>` whose relationship leads outside: there is no part
    // to write the target again from, so it is carried as it stands.
    pkg.setPart(
      '/xl/worksheets/_rels/sheet1.xml.rels',
      utf8Encode(
        (await pkg.readText('/xl/worksheets/_rels/sheet1.xml.rels')).replace(
          'Target="../media/image1.png"',
          'Target="https://example.com/behind.png" TargetMode="External"',
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.copySheet('S', 'Copy');
    const after = await OpcPackage.open(await wb.write());
    expect(
      await after.readText('/xl/worksheets/_rels/sheet2.xml.rels'),
    ).toContain('Target="https://example.com/behind.png"');
  });

  it('keeps a copy’s background when the sheet it came from is taken out', async () => {
    const wb = new Workbook();
    wb.addSheet('S').setBackgroundImage(png(10, 10));
    wb.copySheet('S', 'Copy');
    // Nothing is written yet, so the bytes live only in the sheet that
    // is about to go.
    wb.removeSheet('S');
    const read = await Workbook.read(await wb.write());
    expect(read.sheets[0]!.backgroundImage).toBe('/xl/media/image1.png');
    expect(await read.sheets[0]!.backgroundImageData()).toEqual(png(10, 10));
  });

  it('drops the bytes of a picture whose sheet goes, uncopied', async () => {
    const wb = new Workbook();
    wb.addSheet('Removed').addImage({
      data: png(10, 10),
      at: 'B2',
      width: 10,
      height: 10,
    });
    wb.addSheet('Kept');
    wb.removeSheet('Removed');
    const after = await OpcPackage.open(await wb.write());
    expect(after.partNames).not.toContain('/xl/media/image1.png');
  });

  it('drops the bytes of a background whose sheet goes, uncopied', async () => {
    const wb = new Workbook();
    wb.addSheet('Removed').setBackgroundImage(png(10, 10));
    wb.addSheet('Kept');
    wb.removeSheet('Removed');
    const after = await OpcPackage.open(await wb.write());
    expect(after.partNames).not.toContain('/xl/media/image1.png');
  });

  it('keeps the bytes of a picture the background is still showing', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const id = ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 10,
      height: 10,
    });
    ws.setBackgroundImagePart(ws.imagePart(id)!);
    ws.removeImage(id);
    const bytes = await wb.write();
    const read = (await Workbook.read(bytes)).sheets[0]!;
    expect(read.images).toEqual([]);
    expect(read.backgroundImage).toBe('/xl/media/image1.png');
    expect(await read.backgroundImageData()).toEqual(png(10, 10));
  });

  it('drops the bytes of a picture nothing is showing any more', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    const id = ws.addImage({
      data: png(10, 10),
      at: 'B2',
      width: 10,
      height: 10,
    });
    ws.removeImage(id);
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([]);
  });

  it('refuses bytes that are no picture', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => ws.setBackgroundImage('nope' as never)).toThrow(
      /must be a Uint8Array/,
    );
    expect(() => ws.setBackgroundImage(new Uint8Array([1, 2, 3]))).toThrow();
  });

  it('comes along with a copy of the sheet, showing the same part', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'original';
    ws.setBackgroundImage(png(10, 10));
    wb.copySheet('S', 'Copy');
    const bytes = await wb.write();
    const read = await Workbook.read(bytes);
    expect(read.sheets.map((s) => s.backgroundImage)).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image1.png',
    ]);
    const pkg = await OpcPackage.open(bytes);
    expect(pkg.partNames.filter((n) => n.startsWith('/xl/media'))).toEqual([
      '/xl/media/image1.png',
    ]);
  });
});
