import { describe, expect, it } from 'vitest';

import { repack } from './testing/package';
import { Workbook } from './workbook';

const PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==';

/** A sheet carrying a little of everything a model lists. */
function made(): Workbook {
  const wb = new Workbook();
  const ws = wb.addWorksheet('S', {
    properties: { tabColor: { argb: 'FFFF0000' } },
    pageSetup: { orientation: 'landscape', fitToPage: true },
  });
  ws.columns = [
    { header: 'Id', key: 'id', width: 10 },
    { header: 'Name', key: 'name', width: 10 },
  ];
  ws.addRow({ id: 1, name: 'a' });
  ws.getRow(2).height = 30;
  ws.getCell('A4').value = 'merged';
  ws.mergeCells('A4:B4');
  ws.views = [{ state: 'frozen', xSplit: 1, ySplit: 1 }];
  ws.autoFilter = 'A1:B1';
  ws.getCell('B2').dataValidation = {
    type: 'list',
    allowBlank: true,
    formulae: ['"a,b"'],
  };
  ws.addTable({
    name: 'T',
    ref: 'D1',
    headerRow: true,
    columns: [{ name: 'H' }],
    rows: [[1]],
  });
  const id = wb.addImage({ base64: PNG, extension: 'png' });
  ws.addImage(id, { tl: { col: 5, row: 5 }, ext: { width: 10, height: 10 } });
  return wb;
}

/** A drawing whose only picture hangs inside a group. */
const GROUPED =
  `<?xml version="1.0"?><xdr:wsDr ` +
  `xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ` +
  `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
  `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
  `<xdr:twoCellAnchor editAs="oneCell">` +
  `<xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>` +
  `<xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>` +
  `<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>` +
  `<xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>` +
  `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="2" name="G"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
  `<xdr:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/>` +
  `<a:chOff x="0" y="0"/><a:chExt cx="200" cy="200"/></a:xfrm></xdr:grpSpPr>` +
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="inside"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
  `<xdr:blipFill><a:blip r:embed="rId1"/></xdr:blipFill>` +
  `<xdr:spPr><a:xfrm><a:off x="100" y="0"/><a:ext cx="100" cy="200"/></a:xfrm></xdr:spPr></xdr:pic>` +
  `</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`;

const plain = (model: unknown) => JSON.parse(JSON.stringify(model)) as unknown;

describe('ws.model through a file', () => {
  it('says the same thing after a round trip', async () => {
    const wb = made();
    const before = plain(wb.getWorksheet('S')!.model);
    const read = new Workbook();
    await read.xlsx.load(new Uint8Array(await wb.xlsx.writeBuffer()));
    const after = plain(read.getWorksheet('S')!.model) as Record<
      string,
      unknown
    >;
    // The key is the sheet's own and is not in the file, so the header
    // row is all that comes back of a column's name.
    expect(after['cols']).toEqual((before as Record<string, unknown>)['cols']);
    expect(after['rows']).toEqual((before as Record<string, unknown>)['rows']);
    expect(after['merges']).toEqual(['A4:B4']);
    expect(after['dimensions']).toEqual({
      // The table at D1 reaches past the two columns of values.
      model: { top: 1, left: 1, bottom: 4, right: 4 },
    });
    expect(after['autoFilter']).toBe('A1:B1');
    expect(after['media']).toEqual(
      (before as Record<string, unknown>)['media'],
    );
    expect(after['tables']).toEqual(
      (before as Record<string, unknown>)['tables'],
    );
  });

  it('reads on a sheet whose picture is inside a group', async () => {
    // The picture is placed by the anchor its group hangs on, which is
    // what ExcelJS reports for it, so the whole model writes out.
    const wb = made();
    const bytes = new Uint8Array(await wb.xlsx.writeBuffer());
    const grouped = repack(bytes, {
      'xl/drawings/drawing1.xml': () => new TextEncoder().encode(GROUPED),
    });
    const read = new Workbook();
    await read.xlsx.load(grouped);
    const model = read.getWorksheet('S')!.model;
    expect(model.media).toHaveLength(1);
    expect(model.rows).toHaveLength(3);
    const picture = model.media[0] as {
      range: { tl: { nativeCol: number }; br: { nativeCol: number } };
    };
    expect([picture.range.tl.nativeCol, picture.range.br.nativeCol]).toEqual([
      1, 3,
    ]);
    expect(() => JSON.stringify(model)).not.toThrow();
  });
});
