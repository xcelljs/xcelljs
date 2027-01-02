import type { Relationship } from '../opc';

import { describe, expect, it, vi } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Encode } from '../util/bytes';
import { SpreadsheetError, WriteError } from '../util/errors';
import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
} from './namespace';
import { SpreadsheetDocument, validateSheetName } from './spreadsheet';

const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';
const REL_STRICT = `${NS_RELATIONSHIPS_STRICT}/`;
const CT = {
  workbook:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  worksheet:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sharedStrings:
    'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  macroWorkbook: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
};

const rel = (
  id: string,
  type: string,
  target: string,
  targetMode?: string,
): Relationship => ({
  id,
  type: REL + type,
  target,
  ...(targetMode ? { targetMode } : {}),
});

const workbookXml = (sheets: [name: string, rid: string][], ns = NS_MAIN) =>
  `<workbook xmlns="${ns}" xmlns:r="${ns === NS_MAIN ? NS_RELATIONSHIPS : NS_RELATIONSHIPS_STRICT}"><sheets>` +
  sheets
    .map(
      ([name, rid], i) =>
        `<sheet name="${name}" sheetId="${i + 1}" r:id="${rid}"/>`,
    )
    .join('') +
  '</sheets></workbook>';

const sheetXml = (rows = '', ns = NS_MAIN) =>
  `<worksheet xmlns="${ns}"><sheetData>${rows}</sheetData></worksheet>`;

const sstXml = (count: number, ...strings: string[]) =>
  `<sst xmlns="${NS_MAIN}" count="${count}" uniqueCount="${strings.length}">` +
  strings.map((s) => `<si><t>${s}</t></si>`).join('') +
  '</sst>';

const STYLES =
  `<styleSheet xmlns="${NS_MAIN}">` +
  '<fonts count="1"><font><sz val="11"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
  '</styleSheet>';

/** An in-memory package. Every part gets the package's default `xml` content type unless one is given. */
async function build(
  parts: Record<string, string | [text: string, contentType: string]>,
  relationships: Record<string, Relationship[]>,
): Promise<OpcPackage> {
  const pkg = OpcPackage.create();
  for (const [name, part] of Object.entries(parts)) {
    if (typeof part === 'string') pkg.setPart(name, utf8Encode(part));
    else pkg.setPart(name, utf8Encode(part[0]), part[1]);
  }
  for (const [source, list] of Object.entries(relationships))
    await pkg.setRelationships(source, list);
  return pkg;
}

const ROOT = { '/': [rel('rId1', 'officeDocument', 'xl/workbook.xml')] };

/** A workbook at /xl/workbook.xml with one worksheet "Data" and the given extra workbook relationships. */
async function simple(
  rows = '',
  extraParts: Record<string, string> = {},
  extraRels: Relationship[] = [],
): Promise<SpreadsheetDocument> {
  return SpreadsheetDocument.open(
    await build(
      {
        '/xl/workbook.xml': workbookXml([['Data', 'rId1']]),
        '/xl/worksheets/sheet1.xml': sheetXml(rows),
        ...extraParts,
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [
          rel('rId1', 'worksheet', 'worksheets/sheet1.xml'),
          ...extraRels,
        ],
      },
    ),
  );
}

const withSst = (rows: string, sst: string) =>
  simple(rows, { '/xl/sharedStrings.xml': sst }, [
    rel('rId2', 'sharedStrings', 'sharedStrings.xml'),
  ]);

async function reopen(doc: SpreadsheetDocument): Promise<SpreadsheetDocument> {
  return SpreadsheetDocument.open(await OpcPackage.open(await doc.write()));
}

describe('SpreadsheetDocument.open', () => {
  it.each([
    ['no package relationships', {}],
    [
      'no officeDocument relationship',
      { '/': [rel('rId1', 'extended-properties', 'docProps/app.xml')] },
    ],
    [
      'an external officeDocument target',
      {
        '/': [
          rel('rId1', 'officeDocument', 'https://example.com/x', 'External'),
        ],
      },
    ],
    [
      'an officeDocument target that is not in the package',
      { '/': [rel('rId1', 'officeDocument', 'xl/nope.xml')] },
    ],
  ])('refuses a package with %s', async (_, relationships) => {
    const pkg = await build(
      { '/xl/workbook.xml': workbookXml([]) },
      relationships,
    );
    await expect(SpreadsheetDocument.open(pkg)).rejects.toThrow(
      SpreadsheetError,
    );
    await expect(SpreadsheetDocument.open(pkg)).rejects.toThrow(
      /no workbook \(officeDocument relationship\)/,
    );
  });

  it.each([
    ['a relationship id that does not exist', []],
    [
      'an external target',
      [rel('rId1', 'worksheet', 'https://example.com/s.xml', 'External')],
    ],
    [
      'a target that is not in the package',
      [rel('rId1', 'worksheet', 'x.xml')],
    ],
  ])('refuses a sheet with %s', async (_, workbookRels) => {
    const pkg = await build(
      { '/xl/workbook.xml': workbookXml([['Lost', 'rId1']]) },
      { ...ROOT, '/xl/workbook.xml': workbookRels },
    );
    await expect(SpreadsheetDocument.open(pkg)).rejects.toThrow(
      'sheet "Lost" points to a missing part',
    );
  });

  it('edits a sheet beside two tabs that are one chart sheet', async () => {
    const chart = `<chartsheet xmlns="${NS_MAIN}"/>`;
    const doc = await SpreadsheetDocument.open(
      await build(
        {
          '/xl/workbook.xml': workbookXml([
            ['Data', 'rId1'],
            ['Chart', 'rId2'],
            ['Again', 'rId2'],
          ]),
          '/xl/worksheets/sheet1.xml': sheetXml(),
          '/xl/chartsheets/sheet1.xml': chart,
        },
        {
          ...ROOT,
          '/xl/workbook.xml': [
            rel('rId1', 'worksheet', 'worksheets/sheet1.xml'),
            rel('rId2', 'chartsheet', 'chartsheets/sheet1.xml'),
          ],
        },
      ),
    );
    // Nothing here changes a chart sheet, so neither tab can lose an edit.
    const value = { kind: 'number', value: 1 } as const;
    doc.sheets[0]!.worksheet!.setCell(1, 1, value, 0);
    const back = await reopen(doc);
    expect(back.sheets.map((s) => s.entry.name)).toEqual([
      'Data',
      'Chart',
      'Again',
    ]);
    expect(back.sheets[0]!.worksheet!.cell(1, 1)?.value).toEqual(value);
  });

  it('decodes worksheets, styles and shared strings it finds through the workbook relationships', async () => {
    const doc = await simple(
      '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" s="1"><v>2</v></c></row>',
      {
        '/xl/sharedStrings.xml': sstXml(1, 'hello'),
        '/xl/styles.xml': STYLES.replace(
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>',
          '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="10" fontId="0" fillId="0" borderId="0"/>',
        ),
      },
      [
        rel('rId2', 'sharedStrings', 'sharedStrings.xml'),
        rel('rId3', 'styles', 'styles.xml'),
      ],
    );
    expect(doc.workbookName).toBe('/xl/workbook.xml');
    expect(doc.sheets).toHaveLength(1);
    const data = doc.sheet('DATA')!;
    expect(data.partName).toBe('/xl/worksheets/sheet1.xml');
    expect(data.worksheet!.cell(1, 1)!.value).toEqual({
      kind: 'string',
      value: 'hello',
    });
    expect(
      doc.styles.resolve(data.worksheet!.cell(1, 2)!.style).numberFormat,
    ).toBe('0.00%');
    expect(doc.sharedStrings!.length).toBe(1);
    expect(doc.sheet('missing')).toBeUndefined();
    expect(doc.isModified).toBe(false);
  });

  it('ignores styles and shared strings relationships whose parts are missing or external', async () => {
    const doc = await simple('', {}, [
      rel('rId2', 'sharedStrings', 'sharedStrings.xml'),
      rel('rId3', 'styles', 'https://example.com/s.xml', 'External'),
    ]);
    expect(doc.sharedStrings).toBeUndefined();
    // A fresh styles part stands in so cells can still be styled.
    expect(doc.styles.formatCount).toBe(1);
    expect(doc.isModified).toBe(false);
  });

  it('follows Strict OOXML relationship types', async () => {
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([['S', 'rId1']], NS_MAIN_STRICT),
        '/xl/worksheets/sheet1.xml': sheetXml(
          '<row r="1"><c r="A1"><v>7</v></c></row>',
          NS_MAIN_STRICT,
        ),
      },
      {
        '/': [
          {
            id: 'rId1',
            type: `${REL_STRICT}officeDocument`,
            target: 'xl/workbook.xml',
          },
        ],
        '/xl/workbook.xml': [
          {
            id: 'rId1',
            type: `${REL_STRICT}worksheet`,
            target: 'worksheets/sheet1.xml',
          },
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    expect(doc.workbook.ns.strict).toBe(true);
    expect(doc.sheet('S')!.worksheet!.cell(1, 1)!.value).toEqual({
      kind: 'number',
      value: 7,
    });
    // Reading is fine; adding a sheet would mix transitional markup into a Strict file.
    expect(() => doc.addSheet('More')).toThrow(WriteError);
    expect(() => doc.addSheet('More')).toThrow(
      'editing Strict OOXML workbooks is not supported',
    );
    expect(doc.sheets).toHaveLength(1);
    expect(() =>
      doc.shiftAxis(doc.sheet('S')!, { axis: 'row', at: 1, count: 1 }),
    ).toThrow(
      'cannot insert rows on "S": editing Strict OOXML workbooks is not supported',
    );
    expect(() => doc.copySheet(doc.sheet('S')!)).toThrow(
      'cannot copy sheet "S": editing Strict OOXML workbooks is not supported',
    );
    expect(() => doc.renameSheet(doc.sheet('S')!, 'Other')).toThrow(
      'cannot rename sheet "S": editing Strict OOXML workbooks is not supported',
    );
    expect(() => doc.moveSheet(doc.sheet('S')!, 0)).toThrow(
      'cannot move sheet "S": editing Strict OOXML workbooks is not supported',
    );
    expect(() => doc.removeSheet(doc.sheet('S')!)).toThrow(
      'cannot remove sheet "S": editing Strict OOXML workbooks is not supported',
    );
  });

  it('reads the drawing parts of every worksheet', async () => {
    const XDR =
      'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const pic = (id: number, embed: string) =>
      `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row></xdr:from><xdr:ext cx="1" cy="1"/>` +
      `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="P"/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="${embed}"/></xdr:blipFill></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`;
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([['Data', 'rId1']]),
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheetData/><drawing r:id="rId3"/></worksheet>`,
        '/xl/drawings/d.xml': [
          `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${NS_RELATIONSHIPS}">${pic(2, 'rId1')}${pic(3, 'rId2')}</xdr:wsDr>`,
          'application/vnd.openxmlformats-officedocument.drawing+xml',
        ],
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [rel('rId1', 'worksheet', 'worksheets/sheet1.xml')],
        '/xl/worksheets/sheet1.xml': [
          rel('rId1', 'drawing', '../drawings/missing.xml'),
          rel('rId2', 'drawing', 'https://example.com/d.xml', 'External'),
          rel('rId3', 'drawing', '../drawings/d.xml'),
        ],
        '/xl/drawings/d.xml': [
          rel('rId1', 'image', '../media/gone.png'),
          rel('rId2', 'image', 'https://example.com/i.png', 'External'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    const drawing = doc.sheet('Data')!.worksheet!.drawing;
    expect(drawing.list().map((p) => [p.id, p.partName])).toEqual([
      [2, '/xl/media/gone.png'],
      [3, undefined],
    ]);
    // A part that is missing has no bytes.
    expect(await doc.imageData(drawing.image(2))).toBeUndefined();
    expect(await doc.imageData(drawing.image(3))).toBeUndefined();
  });

  it('reads the note parts of every worksheet', async () => {
    const VML = 'application/vnd.openxmlformats-officedocument.vmlDrawing';
    const comments = (text: string) =>
      `<comments xmlns="${NS_MAIN}"><authors><author/></authors><commentList><comment ref="A1" authorId="0"><text><t>${text}</t></text></comment></commentList></comments>`;
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([['Data', 'rId1']]),
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheetData/><legacyDrawing r:id="rId5"/></worksheet>`,
        '/xl/c1.xml': comments('first'),
        '/xl/c2.xml': comments('second'),
        '/xl/d.vml': ['<xml><o:idmap xmlns:o="urn:o" data="1"/></xml>', VML],
        // Found by its content type.
        '/xl/shapes.bin': ['<v:shape id="_x0000_s3073"/>', VML],
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [rel('rId1', 'worksheet', 'worksheets/sheet1.xml')],
        '/xl/worksheets/sheet1.xml': [
          rel('rId1', 'comments', '../missing.xml'),
          rel('rId2', 'comments', 'https://example.com/c.xml', 'External'),
          rel('rId3', 'comments', '../c1.xml'),
          rel('rId4', 'comments', '../c2.xml'),
          rel('rId5', 'vmlDrawing', '../d.vml'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    const sheet = doc.sheet('Data')!;
    const notes = sheet.worksheet!.notes;
    // The first comments part that exists is the sheet's.
    expect(notes.get(1, 1)?.text).toEqual({ kind: 'string', value: 'first' });
    // Blocks 1 and 3 are taken, by idmap and by shape id.
    const context = doc.noteContext(sheet);
    expect([context.allocateBlock(), context.allocateBlock()]).toEqual([2, 4]);
    expect(context.newPart('comments')).toEqual({
      partName: '/xl/comments1.xml',
      target: '../comments1.xml',
    });
    expect(context.newPart('vml').partName).toBe(
      '/xl/drawings/vmlDrawing1.vml',
    );
  });

  it('reads the tables of every worksheet for names, ids and part names', async () => {
    const table = (attributes: string) =>
      `<table xmlns="${NS_MAIN}" ${attributes} ref="A1:B3"><tableColumns count="2"><tableColumn name="a"/><tableColumn name="b"/></tableColumns></table>`;
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([
          ['Chart', 'rId1'],
          ['Data', 'rId2'],
        ]),
        '/xl/chartsheets/sheet1.xml': '<chartsheet xmlns="urn:x"/>',
        '/xl/worksheets/sheet1.xml':
          `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheetData/>` +
          '<tableParts count="3"><tablePart r:id="rId1"/><tablePart r:id="rId2"/><tablePart r:id="rId3"/></tableParts></worksheet>',
        '/xl/tables/table1.xml': table('displayName="NoId"'),
        '/xl/tables/table7.xml': table('id="7" displayName="Seven"'),
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [
          rel('rId1', 'chartsheet', 'chartsheets/sheet1.xml'),
          rel('rId2', 'worksheet', 'worksheets/sheet1.xml'),
        ],
        '/xl/worksheets/sheet1.xml': [
          rel('rId1', 'table', '../tables/table1.xml'),
          rel('rId2', 'table', '../tables/missing.xml'),
          rel('rId3', 'table', 'https://example.com/t.xml', 'External'),
          rel('rId4', 'table', '../tables/table7.xml'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    // rId4 has no <tablePart>, so its table is not on the sheet.
    expect(
      doc
        .sheet('Data')!
        .worksheet!.tables.list()
        .map((t) => t.name),
    ).toEqual(['NoId']);
    expect(doc.takenTableNames()).toEqual(new Set(['noid']));
    expect(doc.nextTableId()).toBe(1); // an id that is not a number counts for nothing
    expect(doc.newTablePartName()).toBe('/xl/tables/table2.xml');
    // The chartsheet has no cells to search.
    const data = doc.sheet('Data')!.worksheet!;
    expect(doc.tableReference(data.tables.list()[0]!, data)).toBeUndefined();
    expect(doc.totalsReference(data.tables.list()[0]!, data)).toBeUndefined();
    expect(doc.headersReference(data.tables.list()[0]!, data)).toBeUndefined();
  });

  it('keeps a chartsheet as a raw part without decoding it', async () => {
    const chartsheet =
      '<chartsheet xmlns="urn:not-decoded"><anything/></chartsheet>';
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([
          ['Chart', 'rId1'],
          ['Data', 'rId2'],
        ]),
        '/xl/chartsheets/sheet1.xml': chartsheet,
        '/xl/worksheets/sheet1.xml': sheetXml(
          '<row r="1"><c r="A1" t="s"><v>0</v></c></row>',
        ),
        '/xl/sharedStrings.xml': sstXml(1, 'a'),
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [
          rel('rId1', 'chartsheet', 'chartsheets/sheet1.xml'),
          rel('rId2', 'worksheet', 'worksheets/sheet1.xml'),
          rel('rId3', 'sharedStrings', 'sharedStrings.xml'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    const chart = doc.sheet('Chart')!;
    expect(chart.worksheet).toBeUndefined();
    expect(chart.partName).toBe('/xl/chartsheets/sheet1.xml');
    expect(doc.isModified).toBe(false);

    // A number edit with no formulas anywhere: the chartsheet is skipped while
    // writing sheets, looking for formulas and counting string references.
    doc.sheet('Data')!.worksheet!.setCell(2, 1, { kind: 'number', value: 1 });
    const out = await OpcPackage.open(await doc.write());
    expect(await out.readText('/xl/chartsheets/sheet1.xml')).toBe(chartsheet);
    expect(await out.readText('/xl/workbook.xml')).not.toContain(
      'fullCalcOnLoad',
    );
    // The reference count did not change, so the shared strings part is untouched.
    expect(await out.readText('/xl/sharedStrings.xml')).toBe(sstXml(1, 'a'));
    const reread = await SpreadsheetDocument.open(out);
    expect(reread.sheet('Chart')!.worksheet).toBeUndefined();
    expect(reread.sheet('Data')!.worksheet!.cell(2, 1)!.value).toEqual({
      kind: 'number',
      value: 1,
    });
    // Rows move on the worksheet; the chartsheet has no cells to follow.
    doc.shiftAxis(doc.sheet('Data')!, { axis: 'row', at: 1, count: 1 });
    expect(doc.sheet('Data')!.worksheet!.cell(2, 1)).toBeDefined();
  });

  it('starts empty and modified, and cannot be written without a sheet', async () => {
    const doc = SpreadsheetDocument.create();
    expect(doc.sheets).toEqual([]);
    expect(doc.isModified).toBe(true);
    expect(doc.workbookName).toBe('/xl/workbook.xml');
    expect(doc.workbookRelationshipsName).toBe('/xl/_rels/workbook.xml.rels');
    await expect(doc.commit()).rejects.toThrow(WriteError);
    await expect(doc.write()).rejects.toThrow(
      'a workbook needs at least one sheet',
    );
  });

  it('writes every part a new workbook needs, with the right content types', async () => {
    const doc = SpreadsheetDocument.create();
    doc.addSheet('Report').worksheet!.setCell(1, 1, {
      kind: 'string',
      value: 'name',
    });
    const pkg = await OpcPackage.open(await doc.write());
    expect(pkg.partNames.sort()).toEqual([
      '/_rels/.rels',
      '/xl/_rels/workbook.xml.rels',
      '/xl/sharedStrings.xml',
      '/xl/styles.xml',
      '/xl/workbook.xml',
      '/xl/worksheets/sheet1.xml',
    ]);
    expect(pkg.contentTypeOf('/xl/workbook.xml')).toBe(CT.workbook);
    expect(pkg.contentTypeOf('/xl/worksheets/sheet1.xml')).toBe(CT.worksheet);
    expect(pkg.contentTypeOf('/xl/styles.xml')).toBe(CT.styles);
    expect(pkg.contentTypeOf('/xl/sharedStrings.xml')).toBe(CT.sharedStrings);
    expect(await pkg.relationships('/')).toEqual([
      rel('rId1', 'officeDocument', 'xl/workbook.xml'),
    ]);
    expect(await pkg.relationships('/xl/workbook.xml')).toEqual([
      rel('rId1', 'worksheet', 'worksheets/sheet1.xml'),
      rel('rId2', 'sharedStrings', 'sharedStrings.xml'),
      rel('rId3', 'styles', 'styles.xml'),
    ]);
    expect(await pkg.check()).toEqual([]);
    const reread = await SpreadsheetDocument.open(pkg);
    expect(reread.sheet('Report')!.worksheet!.cell(1, 1)!.value).toEqual({
      kind: 'string',
      value: 'name',
    });
  });

  it('does not create a shared strings part when no cell holds text', async () => {
    const doc = SpreadsheetDocument.create();
    doc.addSheet('N').worksheet!.setCell(1, 1, { kind: 'number', value: 1 });
    const pkg = await OpcPackage.open(await doc.write());
    expect(pkg.has('/xl/sharedStrings.xml')).toBe(false);
    expect(
      (await pkg.relationships('/xl/workbook.xml')).map((r) => r.type),
    ).not.toContain(`${REL}sharedStrings`);
  });

  it('writes an empty added sheet', async () => {
    const doc = SpreadsheetDocument.create();
    const handle = doc.addSheet('Empty');
    expect(handle.worksheet!.isModified).toBe(true);
    const reread = await reopen(doc);
    expect(reread.sheet('Empty')!.worksheet!.rows.size).toBe(0);
  });
});

describe('isModified', () => {
  it('reports a change in the workbook, styles, a sheet or the shared strings', async () => {
    const rows = '<row r="1"><c r="A1" t="s"><v>0</v></c></row>';
    const sst = sstXml(1, 'a');

    const added = await withSst(rows, sst);
    added.addSheet('New');
    expect(added.isModified).toBe(true);

    const styled = await withSst(rows, sst);
    styled.styles.intern(
      { ...styled.styles.resolve(0), numberFormat: '0.0' },
      0,
    );
    expect(styled.isModified).toBe(true);

    const edited = await withSst(rows, sst);
    edited.sheets[0]!.worksheet!.setCell(1, 2, { kind: 'number', value: 1 });
    expect(edited.isModified).toBe(true);

    const strings = await withSst(rows, sst);
    strings.sharedStrings!.indexOf({ kind: 'string', value: 'b' });
    expect(strings.isModified).toBe(true);

    expect((await withSst(rows, sst)).isModified).toBe(false);
  });
});

describe('addSheet', () => {
  it('rejects invalid and duplicate names', async () => {
    const doc = await simple();
    expect(() => doc.addSheet('data')).toThrow(WriteError);
    expect(() => doc.addSheet('data')).toThrow(
      'a sheet named "data" already exists',
    );
    expect(() => doc.addSheet('a:b')).toThrow(/contains one of/);
    expect(doc.isModified).toBe(false);
  });

  it('picks a part name that is not taken by the package or by an unsaved sheet', async () => {
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([
          ['One', 'rId1'],
          ['Three', 'rId2'],
        ]),
        '/xl/worksheets/sheet1.xml': sheetXml(),
        '/xl/worksheets/sheet3.xml': sheetXml(),
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [
          rel('rId1', 'worksheet', 'worksheets/sheet1.xml'),
          rel('rId2', 'worksheet', 'worksheets/sheet3.xml'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    // sheet3 exists in the package, so the first new sheet skips to sheet4 ...
    const four = doc.addSheet('Four');
    expect(four.partName).toBe('/xl/worksheets/sheet4.xml');
    // ... and sheet4 is now taken by an unsaved sheet, so the next is sheet5.
    const five = doc.addSheet('Five');
    expect(five.partName).toBe('/xl/worksheets/sheet5.xml');
    expect(four.entry).toMatchObject({ sheetId: 3, relationshipId: 'rId3' });
    expect(five.entry).toMatchObject({ sheetId: 4, relationshipId: 'rId4' });

    const reread = await reopen(doc);
    expect(reread.sheets.map((s) => [s.entry.name, s.partName])).toEqual([
      ['One', '/xl/worksheets/sheet1.xml'],
      ['Three', '/xl/worksheets/sheet3.xml'],
      ['Four', '/xl/worksheets/sheet4.xml'],
      ['Five', '/xl/worksheets/sheet5.xml'],
    ]);
  });

  it('picks a relationship id that is not taken', async () => {
    const pkg = await build(
      {
        '/xl/workbook.xml': workbookXml([['A', 'rId2']]),
        '/xl/worksheets/sheet1.xml': sheetXml(),
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [rel('rId2', 'worksheet', 'worksheets/sheet1.xml')],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    expect(doc.addSheet('B').entry.relationshipId).toBe('rId3');
  });

  it('writes relationship targets relative to a workbook in another folder', async () => {
    for (const [workbookName, rootTarget, expected] of [
      [
        '/a/b/workbook.xml',
        'a/b/workbook.xml',
        '../../xl/worksheets/sheet2.xml',
      ],
      ['/workbook.xml', 'workbook.xml', 'xl/worksheets/sheet2.xml'],
    ] as const) {
      const pkg = await build(
        {
          [workbookName]: workbookXml([['A', 'rId1']]),
          '/xl/worksheets/sheet1.xml': sheetXml(),
          '/xl/styles.xml': STYLES,
        },
        {
          '/': [rel('rId1', 'officeDocument', rootTarget)],
          [workbookName]: [
            rel('rId1', 'worksheet', '/xl/worksheets/sheet1.xml'),
            rel('rId2', 'styles', '/xl/styles.xml'),
          ],
        },
      );
      const doc = await SpreadsheetDocument.open(pkg);
      expect(doc.workbookRelationshipsName).toBe(
        workbookName.replace(/workbook\.xml$/, '_rels/workbook.xml.rels'),
      );
      doc.addSheet('B');
      const out = await OpcPackage.open(await doc.write());
      expect((await out.relationships(workbookName)).at(-1)!.target).toBe(
        expected,
      );
      const reread = await SpreadsheetDocument.open(out);
      expect(reread.sheet('B')!.partName).toBe('/xl/worksheets/sheet2.xml');
      expect(reread.sheet('B')!.worksheet).toBeDefined();
    }
  });

  it('climbs out of a workbook folder nested below the target folder', async () => {
    // The workbook lives in /xl/sub, the new styles part in /xl: one level up.
    const pkg = await build(
      {
        '/xl/sub/workbook.xml': workbookXml([['A', 'rId1']]),
        '/xl/worksheets/sheet1.xml': sheetXml(),
      },
      {
        '/': [rel('rId1', 'officeDocument', 'xl/sub/workbook.xml')],
        '/xl/sub/workbook.xml': [
          rel('rId1', 'worksheet', '../worksheets/sheet1.xml'),
        ],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    doc.sheets[0]!.worksheet!.setCell(1, 1, { kind: 'number', value: 1 });
    const out = await OpcPackage.open(await doc.write());
    expect(await out.relationships('/xl/sub/workbook.xml')).toContainEqual(
      rel('rId2', 'styles', '../styles.xml'),
    );
    expect(out.has('/xl/styles.xml')).toBe(true);
  });
});

describe('commit', () => {
  it('touches nothing when nothing changed', async () => {
    const doc = await simple('<row r="1"><c r="A1"><v>1</v></c></row>');
    const setPart = vi.spyOn(doc.pkg, 'setPart');
    const setRelationships = vi.spyOn(doc.pkg, 'setRelationships');
    await doc.commit();
    expect(setPart).not.toHaveBeenCalled();
    expect(setRelationships).not.toHaveBeenCalled();
  });

  it('creates a styles part when the workbook has none', async () => {
    const doc = await simple();
    doc.sheets[0]!.worksheet!.setCell(1, 1, { kind: 'number', value: 1 });
    const out = await OpcPackage.open(await doc.write());
    expect(out.contentTypeOf('/xl/styles.xml')).toBe(CT.styles);
    expect(await out.relationships('/xl/workbook.xml')).toContainEqual(
      rel('rId2', 'styles', 'styles.xml'),
    );
    const reread = await SpreadsheetDocument.open(out);
    expect(reread.styles.formatCount).toBe(1);
  });

  it('does not overwrite an unrelated part that happens to use the preferred name', async () => {
    const orphanStyles = '<orphan/>';
    const orphanStrings = '<orphan2/>';
    const doc = await simple('', {
      '/xl/styles.xml': orphanStyles,
      '/xl/sharedStrings.xml': orphanStrings,
    });
    doc.sheets[0]!.worksheet!.setCell(1, 1, { kind: 'string', value: 's' });
    const out = await OpcPackage.open(await doc.write());
    expect(await out.readText('/xl/styles.xml')).toBe(orphanStyles);
    expect(await out.readText('/xl/sharedStrings.xml')).toBe(orphanStrings);
    expect(out.contentTypeOf('/xl/styles2.xml')).toBe(CT.styles);
    // No shared strings part to append to: the text is stored inline.
    expect(await out.readText('/xl/worksheets/sheet1.xml')).toContain(
      't="inlineStr"',
    );
    expect(await out.relationships('/xl/workbook.xml')).toContainEqual(
      rel('rId2', 'styles', 'styles2.xml'),
    );
  });

  it('writes only the styles part for a style-only change', async () => {
    const doc = await withSst(
      '<row r="1"><c r="A1" t="s"><v>0</v></c></row>',
      sstXml(1, 'a'),
    );
    const before = await doc.pkg.readText('/xl/worksheets/sheet1.xml');
    doc.styles.intern({ ...doc.styles.resolve(0), numberFormat: '0.0' }, 0);
    const out = await OpcPackage.open(await doc.write());
    expect(await out.readText('/xl/worksheets/sheet1.xml')).toBe(before);
    expect(await out.readText('/xl/sharedStrings.xml')).toBe(sstXml(1, 'a'));
    expect(await out.readText('/xl/styles.xml')).toContain('0.0');
  });

  it('keeps the shared strings reference count right', async () => {
    const doc = await withSst(
      '<row r="1"><c r="A1" t="s"><v>0</v></c></row>',
      sstXml(1, 'a'),
    );
    // A second reference to an existing string adds no entry but changes the count.
    doc.sheets[0]!.worksheet!.setCell(2, 1, { kind: 'string', value: 'a' });
    doc.sheets[0]!.worksheet!.setCell(3, 1, {
      kind: 'richText',
      runs: [{ text: 'r', font: { bold: true } }],
    });
    doc.sheets[0]!.worksheet!.setCell(4, 1, { kind: 'number', value: 1 });
    const out = await OpcPackage.open(await doc.write());
    const sst = await out.readText('/xl/sharedStrings.xml');
    expect(sst).toContain('count="3"');
    expect(sst).toContain('uniqueCount="2"');
  });

  it('asks Excel to recalculate when values change in a workbook with formulas', async () => {
    const doc = await simple(
      '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>',
    );
    doc.sheets[0]!.worksheet!.setCell(1, 1, { kind: 'number', value: 5 });
    const out = await OpcPackage.open(await doc.write());
    expect(await out.readText('/xl/workbook.xml')).toContain(
      'fullCalcOnLoad="1"',
    );
  });

  it('keeps the content type of an existing part', async () => {
    const pkg = await build(
      {
        '/xl/workbook.xml': [workbookXml([['A', 'rId1']]), CT.macroWorkbook],
        '/xl/worksheets/sheet1.xml': sheetXml(),
      },
      {
        ...ROOT,
        '/xl/workbook.xml': [rel('rId1', 'worksheet', 'worksheets/sheet1.xml')],
      },
    );
    const doc = await SpreadsheetDocument.open(pkg);
    doc.addSheet('B');
    const out = await OpcPackage.open(await doc.write());
    expect(out.contentTypeOf('/xl/workbook.xml')).toBe(CT.macroWorkbook);
    // The existing sheet keeps the package default; the new one gets the worksheet type.
    expect(out.contentTypeOf('/xl/worksheets/sheet1.xml')).toBe(
      'application/xml',
    );
    expect(out.contentTypeOf('/xl/worksheets/sheet2.xml')).toBe(CT.worksheet);
  });

  it('writes the relationships only once', async () => {
    const doc = SpreadsheetDocument.create();
    doc.addSheet('A');
    await doc.commit();
    const setRelationships = vi.spyOn(doc.pkg, 'setRelationships');
    await doc.commit();
    expect(setRelationships).not.toHaveBeenCalled();
  });
});

describe('validateSheetName', () => {
  it('accepts names Excel accepts', () => {
    for (const name of [
      'Sheet1',
      'a'.repeat(31),
      "it's",
      '빈 시트',
      'History1',
    ])
      expect(() => validateSheetName(name)).not.toThrow();
  });

  it('rejects empty and blank names', () => {
    expect(() => validateSheetName('')).toThrow('sheet name is empty');
    expect(() => validateSheetName('   ')).toThrow('sheet name is empty');
    expect(() => validateSheetName(0 as never)).toThrow(
      'a sheet name is text, not number',
    );
  });

  it('rejects names longer than 31 characters', () => {
    expect(() => validateSheetName('a'.repeat(32))).toThrow(
      `sheet name "${'a'.repeat(32)}" is longer than 31 characters`,
    );
  });

  it.each(['\\', '/', '?', '*', '[', ']', ':'])('rejects %s', (char) => {
    expect(() => validateSheetName(`a${char}b`)).toThrow(
      `sheet name "a${char}b" contains one of \\ / ? * [ ] :`,
    );
  });

  it('rejects a leading or trailing apostrophe', () => {
    expect(() => validateSheetName("'a")).toThrow(
      `sheet name "'a" starts or ends with an apostrophe`,
    );
    expect(() => validateSheetName("a'")).toThrow(/apostrophe/);
  });

  it('rejects the reserved name History in any case', () => {
    expect(() => validateSheetName('History')).toThrow(
      '"History" is reserved by Excel',
    );
    expect(() => validateSheetName('HISTORY')).toThrow(WriteError);
  });
});

describe('sheet names XML cannot carry', () => {
  it.each([
    'bad\u0001name',
    'tab\there',
    'del\u007F',
    'lone\uD800',
    'non\uFFFE',
  ])('refuses %j', (name) => {
    expect(() => validateSheetName(name)).toThrow(
      /control or invalid character/,
    );
    expect(() => SpreadsheetDocument.create().addSheet(name)).toThrow(
      WriteError,
    );
  });

  it('accepts astral characters', () => {
    expect(() => validateSheetName('표 😀')).not.toThrow();
  });
});
