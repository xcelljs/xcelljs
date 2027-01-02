import { readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { describe, expect, it } from 'vitest';

import { NS_MAIN, NS_MAIN_STRICT, NS_RELATIONSHIPS } from '../codec/namespace';
import { DEFAULT_MAX_CELLS, SpreadsheetDocument } from '../codec/spreadsheet';
import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { utf8Encode } from '../util/bytes';
import { WriteError, ZipError } from '../util/errors';
import { WorkbookReader } from './stream-reader';
import { Workbook } from './workbook';
import { Worksheet } from './worksheet';

const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures/xlsx');
const fixture = (name: string) => readFileSync(join(FIXTURES, name));
const CORE_TYPE = 'application/vnd.openxmlformats-package.core-properties+xml';
const APP_TYPE =
  'application/vnd.openxmlformats-officedocument.extended-properties+xml';
const NS_APP =
  'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties';

/** The package's own relationships, as a written file holds them. */
const pkg2 = async (bytes: Uint8Array) =>
  (await OpcPackage.open(bytes)).relationships('/');

/** The part names of a written package. */
const parts = async (bytes: Uint8Array): Promise<string[]> =>
  (await OpcPackage.open(bytes)).partNames;
const REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/';

/** A PNG header of w × h pixels (enough for xcelljs; not a whole image). */
function png(w: number, h: number): Uint8Array {
  const data = new Uint8Array(24);
  data.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]);
  data.set([0x49, 0x48, 0x44, 0x52], 12);
  new DataView(data.buffer).setUint32(16, w);
  new DataView(data.buffer).setUint32(20, h);
  return data;
}

/**
 * A workbook whose "Data" sheet holds a form control, as Excel writes one:
 * a VML shape, a `<controls>` section, a shape in the drawing and a
 * `ctrlProp` part. `link` is where the control's value goes.
 */
async function withControl(
  link = 'Data!$C$3',
  properties = (text: string) => text,
  note = false,
): Promise<OpcPackage> {
  const V = 'urn:schemas-microsoft-com:vml';
  const O = 'urn:schemas-microsoft-com:office:office';
  const X = 'urn:schemas-microsoft-com:office:excel';
  const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
  const wb = new Workbook();
  const data = wb.addSheet('Data');
  for (let r = 1; r <= 3; r++) data.cell(r, 1).value = r * 10;
  data.cell('D1').formula = 'Data!A2+1';
  // A picture puts a drawing there; the control's shape goes in beside it.
  data.addImage({ data: png(1, 1), at: 'A1' });
  const pkg = await OpcPackage.open(await wb.write());
  pkg.setPart(
    '/xl/ctrlProps/ctrlProp1.xml',
    utf8Encode(
      properties(
        '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"' +
          ` objectType="CheckBox" fmlaLink="${link}" lockText="1"/>`,
      ),
    ),
    'application/vnd.ms-excel.controlproperties+xml',
  );
  pkg.setPart(
    '/xl/drawings/vmlDrawing1.vml',
    utf8Encode(
      `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${X}">` +
        '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
        (note
          ? '<v:shape id="_x0000_s1026" type="#_x0000_t202"><x:ClientData ObjectType="Note">' +
            '<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>'
          : '') +
        '<v:shape id="_x0000_s1025" o:spid="_x0000_s1025" type="#_x0000_t201">' +
        `<x:ClientData ObjectType="Checkbox"><x:FmlaLink>${link}</x:FmlaLink>` +
        '</x:ClientData></v:shape></xml>',
    ),
    'application/vnd.openxmlformats-officedocument.vmlDrawing',
  );
  const drawing = '/xl/drawings/drawing1.xml';
  pkg.setPart(
    drawing,
    utf8Encode(
      (await pkg.readText(drawing)).replace(
        '</xdr:wsDr>',
        '<xdr:twoCellAnchor><xdr:from><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff>' +
          '<xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
          '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row>' +
          '<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr>' +
          '<xdr:cNvPr id="1025" name="Check Box 1" hidden="1"><a:extLst><a:ext uri="{63B3BB69}">' +
          `<a14:compatExt xmlns:a14="${A14}" spid="_x0000_s1025"/></a:ext></a:extLst></xdr:cNvPr>` +
          '<xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
      ),
    ),
    'application/vnd.openxmlformats-officedocument.drawing+xml',
  );
  if (note)
    pkg.setPart(
      '/xl/comments1.xml',
      utf8Encode(
        `<comments xmlns="${NS_MAIN}"><authors><author>Kim</author></authors>` +
          '<commentList><comment ref="A1" authorId="0"><text><t>Hello</t></text>' +
          '</comment></commentList></comments>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
    );
  const sheet = '/xl/worksheets/sheet1.xml';
  await pkg.setRelationships(sheet, [
    ...(await pkg.relationships(sheet)),
    {
      id: 'rIdV',
      type: `${REL}vmlDrawing`,
      target: '../drawings/vmlDrawing1.vml',
    },
    {
      id: 'rIdC',
      type: `${REL}ctrlProp`,
      target: '../ctrlProps/ctrlProp1.xml',
    },
    ...(note
      ? [{ id: 'rIdN', type: `${REL}comments`, target: '../comments1.xml' }]
      : []),
  ]);
  pkg.setPart(
    sheet,
    utf8Encode(
      (await pkg.readText(sheet)).replace(
        '</worksheet>',
        '<legacyDrawing r:id="rIdV"/><mc:AlternateContent xmlns:mc="urn:mc">' +
          '<mc:Choice Requires="x14"><controls><control shapeId="1025" r:id="rIdC" name="Check Box 1"/>' +
          '</controls></mc:Choice></mc:AlternateContent></worksheet>',
      ),
    ),
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  );
  return pkg;
}

/** A workbook whose first sheet is a chartsheet, followed by a worksheet. */
async function withChartsheet(app?: string): Promise<Workbook> {
  const pkg = OpcPackage.create();
  const put = (name: string, text: string) =>
    pkg.setPart(name, utf8Encode(text));
  put(
    '/xl/workbook.xml',
    `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheets>` +
      '<sheet name="Chart" sheetId="1" r:id="rId1"/>' +
      '<sheet name="Data" sheetId="2" r:id="rId2"/></sheets></workbook>',
  );
  put('/xl/chartsheets/sheet1.xml', '<chartsheet/>');
  if (app !== undefined)
    pkg.setPart('/docProps/app.xml', utf8Encode(app), APP_TYPE);
  put(
    '/xl/worksheets/sheet1.xml',
    `<worksheet xmlns="${NS_MAIN}"><sheetData/></worksheet>`,
  );
  await pkg.setRelationships('/', [
    { id: 'rId1', type: `${REL}officeDocument`, target: 'xl/workbook.xml' },
    ...(app === undefined
      ? []
      : [
          {
            id: 'rId2',
            type: `${REL}extended-properties`,
            target: 'docProps/app.xml',
          },
        ]),
  ]);
  await pkg.setRelationships('/xl/workbook.xml', [
    { id: 'rId1', type: `${REL}chartsheet`, target: 'chartsheets/sheet1.xml' },
    { id: 'rId2', type: `${REL}worksheet`, target: 'worksheets/sheet1.xml' },
  ]);
  return new Workbook(await SpreadsheetDocument.open(pkg));
}

describe('Workbook', () => {
  it('tells the style a cell with no format of its own shows', () => {
    const wb = new Workbook();
    expect(wb.defaultStyle).toEqual({
      numberFormat: 'General',
      font: { size: 11, name: 'Calibri', family: 2 },
      fill: { type: 'pattern', pattern: 'none' },
      border: { left: {}, right: {}, top: {}, bottom: {}, diagonal: {} },
    });
    // It follows the workbook's own default font.
    wb.defaultFont = { name: 'Arial', size: 10 };
    expect(wb.defaultStyle.font).toEqual({
      size: 10,
      name: 'Arial',
      family: 2,
    });
  });

  it('starts empty and cannot be written without a sheet', async () => {
    const wb = new Workbook();
    expect(wb.sheets).toEqual([]);
    expect(wb.isModified).toBe(true);
    expect(wb.dateSystem).toBe(1900);
    expect(wb.document).toBeInstanceOf(SpreadsheetDocument);
    await expect(wb.write()).rejects.toThrow(WriteError);
    await expect(wb.write()).rejects.toThrow(
      'a workbook needs at least one sheet',
    );
  });

  it('adds sheets and hands out one Worksheet per sheet', () => {
    const wb = new Workbook();
    const a = wb.addSheet('Alpha');
    const b = wb.addSheet('Beta');
    expect(a).toBeInstanceOf(Worksheet);
    expect(wb.sheets).toEqual([a, b]);
    expect(wb.sheets[0]).toBe(a);
    expect(wb.sheet('alpha')).toBe(a);
    expect(wb.sheet('BETA')).toBe(b);
    expect(wb.sheet('Gamma')).toBeUndefined();
  });

  it('rejects invalid and duplicate sheet names', () => {
    const wb = new Workbook();
    wb.addSheet('Data');
    expect(() => wb.addSheet('DATA')).toThrow(/already exists/);
    expect(() => wb.addSheet('a[1]')).toThrow(WriteError);
    expect(() => wb.addSheet('History')).toThrow(/reserved/);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data']);
  });

  it('reads bytes and Blobs, unmodified until something changes', async () => {
    const bytes = fixture('openpyxl-basic.xlsx');
    for (const input of [bytes, new Blob([bytes])]) {
      const wb = await Workbook.read(input);
      expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Empty']);
      expect(wb.isModified).toBe(false);
      wb.sheet('Empty')!.cell('A1').value = 1;
      expect(wb.isModified).toBe(true);
    }
  });

  it('reports the date system', async () => {
    expect(
      (await Workbook.read(fixture('xlsxwriter-date1904.xlsx'))).dateSystem,
    ).toBe(1904);
    expect(
      (await Workbook.read(fixture('xlsxwriter-values.xlsx'))).dateSystem,
    ).toBe(1900);
  });

  it('says what the workbook says about itself', async () => {
    const wb = await Workbook.read(fixture('openpyxl-basic.xlsx'));
    expect(wb.properties).toEqual({
      creator: 'openpyxl',
      created: new Date('2026-01-01T00:00:00Z'),
      modified: new Date('2026-11-05T03:33:09Z'),
    });
    // Reading them changes nothing: the part is not even rewritten.
    expect(wb.isModified).toBe(false);
    wb.properties = { creator: 'Me', title: 'T' };
    expect(wb.properties).toEqual({
      creator: 'Me',
      title: 'T',
      created: new Date('2026-01-01T00:00:00Z'),
      modified: new Date('2026-11-05T03:33:09Z'),
    });
    const back = await Workbook.read(await wb.write());
    expect(back.properties.creator).toBe('Me');
    expect(back.properties.title).toBe('T');
    expect(back.properties.modified).toEqual(new Date('2026-11-05T03:33:09Z'));
  });

  it('makes the part where the file has none, and nothing until then', async () => {
    const quiet = new Workbook();
    quiet.addSheet('S').cell('A1').value = 1;
    expect(quiet.properties).toEqual({});
    expect(await parts(await quiet.write())).not.toContain(
      '/docProps/core.xml',
    );

    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    wb.properties = {
      creator: 'Me',
      lastModifiedBy: 'Her',
      created: new Date('1985-09-30T00:00:00Z'),
      modified: new Date('2020-01-02T03:04:05.678Z'),
      lastPrinted: new Date('2016-09-27T00:00:00Z'),
      title: 'T',
      subject: 'S',
      keywords: 'k1 k2',
      category: 'C',
      description: 'D',
      language: 'ko-KR',
      revision: '7',
      contentStatus: 'Draft',
    };
    const bytes = await wb.write();
    expect(await parts(bytes)).toContain('/docProps/core.xml');
    const back = await Workbook.read(bytes);
    expect(back.properties).toEqual({
      creator: 'Me',
      lastModifiedBy: 'Her',
      // A file holds the time to the second, as Excel writes it.
      created: new Date('1985-09-30T00:00:00Z'),
      modified: new Date('2020-01-02T03:04:05Z'),
      lastPrinted: new Date('2016-09-27T00:00:00Z'),
      title: 'T',
      subject: 'S',
      keywords: 'k1 k2',
      category: 'C',
      description: 'D',
      language: 'ko-KR',
      revision: '7',
      contentStatus: 'Draft',
    });
    // The package itself points at the part, as it does at the workbook.
    const pkg = await OpcPackage.open(bytes);
    expect((await pkg.relationships('/')).map((r) => r.type)).toContain(
      'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
    );
    expect(pkg.contentTypeOf('/docProps/core.xml')).toBe(
      'application/vnd.openxmlformats-package.core-properties+xml',
    );
    back.properties = { creator: null };
    expect((await Workbook.read(await back.write())).properties.creator).toBe(
      undefined,
    );
  });

  it('adds the part to a file that has none, with an id nothing uses', async () => {
    const made = new Workbook();
    made.addSheet('S').cell('A1').value = 1;
    // A package that already points at something else of its own, with
    // the ids out of step, as a file whose properties were taken out has.
    const pkg = await OpcPackage.open(await made.write());
    pkg.setPart(
      '/docProps/app.xml',
      utf8Encode('<Properties/>'),
      'application/vnd.openxmlformats-officedocument.extended-properties+xml',
    );
    await pkg.setRelationships('/', [
      ...(await pkg.relationships('/')),
      {
        id: 'rId3',
        type: `${REL}extended-properties`,
        target: 'docProps/app.xml',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    expect(wb.properties).toEqual({});
    wb.properties = { creator: 'Me' };
    const written = await pkg2(await wb.write());
    expect(written.map((r) => r.id)).toEqual(['rId1', 'rId3', 'rId4']);
    expect((await Workbook.read(await wb.write())).properties.creator).toBe(
      'Me',
    );

    // A package holding a core.xml nothing points at keeps it: the new
    // part takes the next name rather than writing over somebody's.
    const orphan = await OpcPackage.open(await made.write());
    orphan.setPart(
      '/docProps/core.xml',
      utf8Encode('<nobody-points-at-this/>'),
      CORE_TYPE,
    );
    const kept = await Workbook.read(await orphan.write());
    kept.properties = { creator: 'Me' };
    const bytes = await kept.write();
    expect(await parts(bytes)).toContain('/docProps/core2.xml');
    const back = await OpcPackage.open(bytes);
    expect(await back.readText('/docProps/core.xml')).toBe(
      '<nobody-points-at-this/>',
    );
    expect((await Workbook.read(bytes)).properties.creator).toBe('Me');
  });

  it('keeps the sheet list in docProps/app.xml in step with the sheets', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const app = async (bytes: Uint8Array) =>
      (await OpcPackage.open(bytes)).readText('/docProps/app.xml');
    const before = await app(fixture('xlsxwriter-features.xlsx'));
    expect(before).toContain(
      '<vt:vector size="2" baseType="lpstr">' +
        '<vt:lpstr>Report</vt:lpstr><vt:lpstr>Notes</vt:lpstr></vt:vector>',
    );
    wb.addSheet('Added');
    wb.copySheet('Report');
    const written = await app(await wb.write());
    // What ExcelJS 4.4.0 writes for the same file, but for the groups
    // and the counters it would drop (measured 2026-12-01).
    expect(written).toContain(
      '<vt:vector size="4" baseType="lpstr">' +
        '<vt:lpstr>Report</vt:lpstr><vt:lpstr>Notes</vt:lpstr>' +
        '<vt:lpstr>Added</vt:lpstr><vt:lpstr>Report (2)</vt:lpstr>' +
        '</vt:vector>',
    );
    expect(written).toContain('<vt:variant><vt:i4>4</vt:i4></vt:variant>');
    // A workbook whose sheets did not change leaves the part alone.
    const quiet = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    quiet.sheet('Report')!.cell('ZZ100').value = 1;
    expect(await app(await quiet.write())).toBe(before);
    // A renamed sheet is a changed list too, under the name it had.
    const renamed = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    renamed.sheet('Report')!.name = 'Sales';
    expect(await app(await renamed.write())).toContain(
      '<vt:vector size="2" baseType="lpstr">' +
        '<vt:lpstr>Sales</vt:lpstr><vt:lpstr>Notes</vt:lpstr></vt:vector>',
    );
  });

  it('counts a chart sheet with the charts, not with the sheets', async () => {
    const VT =
      'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"';
    const wb = await withChartsheet(
      `<Properties xmlns="${NS_APP}" ${VT}>` +
        '<HeadingPairs><vt:vector size="4" baseType="variant">' +
        '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>' +
        '<vt:variant><vt:i4>1</vt:i4></vt:variant>' +
        '<vt:variant><vt:lpstr>Charts</vt:lpstr></vt:variant>' +
        '<vt:variant><vt:i4>1</vt:i4></vt:variant></vt:vector></HeadingPairs>' +
        '<TitlesOfParts><vt:vector size="2" baseType="lpstr">' +
        '<vt:lpstr>Data</vt:lpstr><vt:lpstr>Chart</vt:lpstr>' +
        '</vt:vector></TitlesOfParts></Properties>',
    );
    wb.addSheet('Added');
    const app = await (
      await OpcPackage.open(await wb.write())
    ).readText('/docProps/app.xml');
    // The chart sheet stays in its own group, and is not a worksheet.
    expect(app).toContain(
      '<vt:vector size="3" baseType="lpstr"><vt:lpstr>Data</vt:lpstr>' +
        '<vt:lpstr>Added</vt:lpstr><vt:lpstr>Chart</vt:lpstr></vt:vector>',
    );
    expect(app).toContain(
      '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>' +
        '<vt:variant><vt:i4>2</vt:i4></vt:variant>',
    );
    expect(app).toContain(
      '<vt:variant><vt:lpstr>Charts</vt:lpstr></vt:variant>' +
        '<vt:variant><vt:i4>1</vt:i4></vt:variant>',
    );
  });

  it('says what the company and the manager are', async () => {
    // Both live in docProps/app.xml, beside things that are not the
    // workbook's to say: the writing application, the sheet list.
    const fx = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    // Excel writes `<Company></Company>` into every file it saves; this
    // one says nothing about a manager at all.
    expect(fx.properties.company).toBe('');
    expect(fx.properties.manager).toBe(undefined);
    expect(fx.isModified).toBe(false);
    fx.properties = { company: 'Acme', manager: 'Boss' };
    const bytes = await fx.write();
    const app = await (
      await OpcPackage.open(bytes)
    ).readText('/docProps/app.xml');
    expect(app).toContain('<Company>Acme</Company>');
    expect(app).toContain('<Manager>Boss</Manager>');
    expect(app).toContain('<TitlesOfParts>');
    expect(app).toContain('<Application>Microsoft Excel</Application>');
    const back = await Workbook.read(bytes);
    expect([back.properties.company, back.properties.manager]).toEqual([
      'Acme',
      'Boss',
    ]);
    back.properties = { company: null };
    expect((await Workbook.read(await back.write())).properties.company).toBe(
      undefined,
    );

    // A file with no app.xml gets one holding only what it was told, and
    // the package points at both parts with ids of their own.
    const made = new Workbook();
    made.addSheet('S').cell('A1').value = 1;
    made.properties = { title: 'T', company: 'Acme' };
    const written = await made.write();
    const pkg = await OpcPackage.open(written);
    expect((await pkg.relationships('/')).map((r) => r.id)).toEqual([
      'rId1',
      'rId2',
      'rId3',
    ]);
    expect(pkg.contentTypeOf('/docProps/app.xml')).toBe(APP_TYPE);
    expect(await pkg.readText('/docProps/app.xml')).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
        `<Properties xmlns="${NS_APP}"><Company>Acme</Company></Properties>`,
    );
    expect((await Workbook.read(written)).properties).toEqual({
      title: 'T',
      company: 'Acme',
    });
  });

  it('asks a patch what it says once', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    wb.properties = { company: 'Old' };
    let reads = 0;
    wb.properties = {
      get company(): string | undefined {
        reads += 1;
        return reads === 1 ? 'New' : undefined;
      },
    };
    // Which part is touched and what that part takes are two questions,
    // and a patch answers each of them once.
    expect(reads).toBe(1);
    expect(wb.properties).toEqual({ company: 'New' });
    expect((await Workbook.read(await wb.write())).properties).toEqual({
      company: 'New',
    });
  });

  it('writes no part for a field taken out that was never there', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    wb.properties = { creator: null, company: null };
    const names = await parts(await wb.write());
    expect(names).not.toContain('/docProps/core.xml');
    expect(names).not.toContain('/docProps/app.xml');
    // Nor for a file whose part says nothing about that field: there is
    // nothing to take out, so the part is not even rewritten.
    const fx = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    fx.properties = { manager: null };
    expect(fx.isModified).toBe(false);
  });

  it('points a loaded file at both parts it adds to it', async () => {
    // The new-workbook path above holds the package's relationships back
    // until it writes; a loaded file writes each as it goes, and the
    // second part has to see what the first one added.
    const made = new Workbook();
    made.addSheet('S').cell('A1').value = 1;
    const wb = await Workbook.read(await made.write());
    wb.properties = { title: 'T', company: 'Acme' };
    const bytes = await wb.write();
    const pkg = await OpcPackage.open(bytes);
    const rels = await pkg.relationships('/');
    expect(rels.map((r) => r.id)).toEqual(['rId1', 'rId2', 'rId3']);
    expect(new Set(rels.map((r) => r.target)).size).toBe(3);
    expect((await Workbook.read(bytes)).properties).toEqual({
      title: 'T',
      company: 'Acme',
    });
  });

  it('writes neither part when one field of a patch is turned down', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    expect(() => {
      wb.properties = { title: 'T', company: 'a\u0000b' };
    }).toThrow(/U\+0000/);
    expect(wb.properties.title).toBe(undefined);
    expect(wb.isModified).toBe(false);
    // The two parts are read whole before either is written, whichever
    // of them turns the patch down.
    expect(() => {
      wb.properties = { company: 'Acme', created: new Date('nope') };
    }).toThrow(/created must be a valid Date/);
    expect(wb.properties.company).toBe('');
    expect(wb.isModified).toBe(false);
  });

  it('counts dates the other way while it holds none', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    expect(() => (wb.dateSystem = '1904' as never)).toThrow(
      'dates count from 1900 or 1904, not 1904',
    );
    wb.dateSystem = 1904;
    expect(wb.dateSystem).toBe(1904);
    ws.cell('A1').setDate(new Date('2020-01-01T00:00:00Z'), 'utc');
    const back = await Workbook.read(await wb.write());
    expect(back.dateSystem).toBe(1904);
    expect(back.sheet('S')!.cell('A1').value).toEqual(ws.cell('A1').value);
    // A workbook that holds a date says so rather than moving it.
    expect(() => {
      back.dateSystem = 1900;
    }).toThrow(/S!A1 holds a date/);
    back.sheet('S')!.cell('A1').clear();
    back.sheet('S')!.cell('A2').value = { kind: 'formula', formula: 'A1' };
    back.dateSystem = 1900;
    expect((await Workbook.read(await back.write())).dateSystem).toBe(1900);
    // Saying what it already counts in changes nothing.
    const held = await Workbook.read(fixture('xlsxwriter-date1904.xlsx'));
    held.dateSystem = 1904;
    expect(held.isModified).toBe(false);

    // There and back again: a workbook put back to what it counted in
    // writes dates the way it always did.
    const twice = new Workbook();
    const sheet = twice.addSheet('S');
    twice.dateSystem = 1904;
    twice.dateSystem = 1900;
    expect(twice.dateSystem).toBe(1900);
    sheet.cell('A1').setDate(new Date('2020-01-01T00:00:00Z'), 'utc');
    const read = await Workbook.read(await twice.write());
    expect(read.dateSystem).toBe(1900);
    expect(read.sheet('S')!.cell('A1').value).toEqual(sheet.cell('A1').value);
  });

  it('opens a file whose properties part it cannot read', async () => {
    // The standard allows a part to be UTF-16. xcelljs reads UTF-8, and
    // a part it cannot read is no reason to refuse the workbook: it says
    // nothing about itself and the file keeps the part as it is (P2).
    const made = new Workbook();
    made.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await made.write());
    const text =
      '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"/>';
    const utf16 = new Uint8Array(2 + text.length * 2);
    utf16.set([0xff, 0xfe]);
    const view = new DataView(utf16.buffer);
    for (let i = 0; i < text.length; i++)
      view.setUint16(2 + i * 2, text.charCodeAt(i), true);
    pkg.setPart('/docProps/core.xml', utf16, CORE_TYPE);
    await pkg.setRelationships('/', [
      ...(await pkg.relationships('/')),
      {
        id: 'rId2',
        type: 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
        target: 'docProps/core.xml',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    expect(wb.sheet('S')!.cell('A1').value).toEqual({
      kind: 'number',
      value: 1,
    });
    expect(wb.properties).toEqual({});
    expect(() => {
      wb.properties = { creator: 'Me' };
    }).toThrow(/cannot be read/);
    // The part it cannot read does not stop the other one: the company
    // is in docProps/app.xml.
    wb.properties = { company: 'Acme' };
    expect((await Workbook.read(await wb.write())).properties.company).toBe(
      'Acme',
    );
    // Nothing was written over it: the bytes are the ones it was given.
    wb.sheet('S')!.cell('A2').value = 2;
    const back = await OpcPackage.open(await wb.write());
    expect([...(await back.read('/docProps/core.xml')).slice(0, 2)]).toEqual([
      0xff, 0xfe,
    ]);
  });

  it('opens a file whose app.xml it cannot read', async () => {
    // The same as core.xml above, for the part the company is in.
    const made = new Workbook();
    made.addSheet('S').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await made.write());
    const text = `<Properties xmlns="${NS_APP}"/>`;
    const utf16 = new Uint8Array(2 + text.length * 2);
    utf16.set([0xff, 0xfe]);
    const view = new DataView(utf16.buffer);
    for (let i = 0; i < text.length; i++)
      view.setUint16(2 + i * 2, text.charCodeAt(i), true);
    pkg.setPart('/docProps/app.xml', utf16, APP_TYPE);
    await pkg.setRelationships('/', [
      ...(await pkg.relationships('/')),
      {
        id: 'rId2',
        type: `${REL}extended-properties`,
        target: 'docProps/app.xml',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    expect(wb.properties).toEqual({});
    expect(() => {
      wb.properties = { company: 'Acme' };
    }).toThrow(/docProps\/app\.xml cannot be read/);
    // The other part is still the workbook's to write.
    wb.properties = { title: 'T' };
    const bytes = await wb.write();
    expect((await Workbook.read(bytes)).properties.title).toBe('T');
    const back = await OpcPackage.open(bytes);
    expect([...(await back.read('/docProps/app.xml')).slice(0, 2)]).toEqual([
      0xff, 0xfe,
    ]);
  });

  it('says whether Excel recalculates as it opens the file', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 1;
    expect(wb.fullCalcOnLoad).toBe(false);
    wb.fullCalcOnLoad = true;
    const on = await Workbook.read(await wb.write());
    expect(on.fullCalcOnLoad).toBe(true);
    on.fullCalcOnLoad = false;
    const off = await Workbook.read(await on.write());
    expect(off.fullCalcOnLoad).toBe(false);
    // What the writer needs still wins: a changed value makes the cached
    // result of a formula stale, whatever the workbook was told.
    off.sheet('S')!.cell('A1').value = 2;
    off.sheet('S')!.cell('B1').value = { kind: 'formula', formula: 'A1' };
    off.fullCalcOnLoad = false;
    expect((await Workbook.read(await off.write())).fullCalcOnLoad).toBe(true);
  });

  it('applies ZIP safety limits when reading', async () => {
    const bytes = fixture('openpyxl-basic.xlsx');
    await expect(
      Workbook.read(bytes, { limits: { maxEntries: 2 } }),
    ).rejects.toThrow(ZipError);
    await expect(
      Workbook.read(bytes, { limits: { maxEntries: 2 } }),
    ).rejects.toThrow(/limit 2/);
    // Limits that are not hit, or none at all, read normally.
    expect(
      (await Workbook.read(bytes, { limits: { maxEntries: 1000 } })).sheets,
    ).toHaveLength(2);
    expect((await Workbook.read(bytes, {})).sheets).toHaveLength(2);
  });

  it('lists worksheets only, skipping chartsheets', async () => {
    const wb = await withChartsheet();
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data']);
    expect(wb.sheet('Chart')).toBeUndefined();
    expect(wb.sheet('Data')).toBe(wb.sheets[0]);
    expect(wb.document.sheets).toHaveLength(2);
  });

  it('moves worksheets among themselves, past a chartsheet', async () => {
    const wb = await withChartsheet();
    wb.addSheet('More');
    const order = () => wb.document.sheets.map((held) => held.entry.name);
    wb.moveSheet('More', 0);
    expect(order()).toEqual(['Chart', 'More', 'Data']);
    wb.moveSheet('More', 1);
    expect(order()).toEqual(['Chart', 'Data', 'More']);
  });

  it('counts past every sheet the file names when it gives out an id', async () => {
    const plain = new Workbook();
    expect(plain.nextSheetId).toBe(1);
    plain.addSheet('A');
    expect(plain.nextSheetId).toBe(2);
    // A chartsheet holds an id as a worksheet does, and the workbook has
    // only one worksheet: counting the worksheets would say 2 here.
    const charts = await withChartsheet();
    expect(charts.sheets).toHaveLength(1);
    expect(charts.nextSheetId).toBe(3);
    expect(charts.addSheet('More').id).toBe(3);
    expect(charts.nextSheetId).toBe(4);
  });

  it('writes a workbook that reads back the same', async () => {
    const wb = new Workbook();
    wb.addSheet('One').cell('A1').value = 'first';
    wb.addSheet('Two').cell('B2').value = 2;
    const reread = await Workbook.read(await wb.write());
    expect(reread.isModified).toBe(false);
    expect(reread.sheets.map((s) => s.name)).toEqual(['One', 'Two']);
    expect(reread.sheet('One')!.cell('A1').text).toBe('first');
    expect(reread.sheet('Two')!.cell('B2').value).toEqual({
      kind: 'number',
      value: 2,
    });
  });
});

describe('default font', () => {
  it('merges into font 0 and every cell without its own font follows', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 'plain';
    ws.cell('B1').value = 'bold';
    ws.cell('B1').style = { font: { bold: true } };
    expect(wb.defaultFont).toMatchObject({ name: 'Calibri', size: 11 });
    wb.defaultFont = { name: '맑은 고딕', size: 10 };
    expect(wb.defaultFont).toMatchObject({
      name: '맑은 고딕',
      size: 10,
      family: 2,
    });
    expect(ws.cell('A1').style.font.name).toBe('맑은 고딕');
    // A cell with its own font record keeps it.
    expect(ws.cell('B1').style.font).toMatchObject({
      name: 'Calibri',
      bold: true,
    });
    const reread = await Workbook.read(await wb.write());
    expect(reread.defaultFont).toMatchObject({ name: '맑은 고딕', size: 10 });
    expect(() => (wb.defaultFont = { size: 0 })).toThrow(/font.size/);
  });

  it('counts column widths in a digit width the caller may set', () => {
    const wb = new Workbook();
    expect(wb.digitWidth).toBe(7);
    wb.digitWidth = 6;
    expect(wb.digitWidth).toBe(6);
    // Whole pixels only: Excel draws text in them.
    for (const bad of [0, 1.5, 1001, '7' as unknown as number])
      expect(() => (wb.digitWidth = bad)).toThrow(/digit width/);
    expect(wb.digitWidth).toBe(6);
  });
});

describe('review fa8d2c2: rejected default font', () => {
  it('throws and leaves the default font as it was', async () => {
    const wb = new Workbook();
    wb.addSheet('S').cell('A1').value = 'x';
    expect(() => (wb.defaultFont = { name: 'bad\u0001name' })).toThrow(
      /font.name/,
    );
    expect(wb.defaultFont.name).toBe('Calibri');
    wb.sheets[0]!.cell('A1').style = { font: { bold: true } };
    await expect(wb.write()).resolves.toBeInstanceOf(Uint8Array);
  });
});

describe('copying sheets', () => {
  const read = async (wb: Workbook, part: string) =>
    new TextDecoder().decode(
      await (await OpcPackage.open(await wb.write())).read(part),
    );

  /** Data (with names on it), Other and Third, written and read back. */
  async function named(): Promise<Workbook> {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    wb.addSheet('Other').cell('A1').value = 10;
    wb.addSheet('Third');
    data.cell('A1').value = 1;
    data.cell('A2').value = 'two';
    data.cell('A2').style = { font: { bold: true } };
    data.cell('B1').formula = "Data!A1+A1+'Other'!A1";
    data.merge('C1:D1');
    data.column('C').width = 20;
    data.row(2).height = 30;
    data.addDataValidation('E1', { type: 'custom', formula1: 'Data!$A$1>0' });
    data.addConditionalFormat('F1', {
      type: 'expression',
      formula: 'Data!$A$1>0',
      style: { font: { bold: true } },
    });
    data.setPageSetup({ printArea: 'A1:B2' });
    const pkg = await OpcPackage.open(await wb.write());
    const text = new TextDecoder().decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        text.replace(
          '</definedNames>',
          '<definedName name="loc" localSheetId="0">Data!$A$1</definedName>' +
            '<definedName name="glob">Data!$A$2</definedName>' +
            '<definedName name="gOther">Other!$A$1</definedName>' +
            '<definedName name="gMix">SUM(Data!$A$1,Other!$A$1)</definedName>' +
            '<definedName name="mine" localSheetId="0">Data!$B$1</definedName>' +
            '<definedName name="mine">Data!$B$2</definedName>' +
            '<definedName name="tloc" localSheetId="2">Third!$A$1</definedName></definedNames>',
        ),
      ),
    );
    return Workbook.read(await pkg.write());
  }

  it('takes a sheet out, and what counted its place follows', async () => {
    const made = new Workbook();
    made.addSheet('One').cell('A1').value = 1;
    made.addSheet('Gone').cell('A1').value = 2;
    made.addSheet('Three').cell('A1').value = 3;
    // A name of every scope: the workbook's, a sheet before the one
    // that goes, the one that goes, and a sheet after it.
    made.setName('wide', 'One!$A$1');
    made.setName('onOne', 'One!$B$1', { sheet: 'One' });
    made.setName('here', 'Gone!$A$1', { sheet: 'Gone' });
    made.setName('there', 'Three!$A$1', { sheet: 'Three' });
    made.sheet('Three')!.setPageSetup({ printArea: 'A1:B2' });
    made.views = [{ activeTab: 2 }];
    const wb = await Workbook.read(await made.write());
    // A name of the file given a new formula here is written over its
    // own element, which says the sheet it belongs to now too.
    wb.setName('there', 'Three!$C$3', { sheet: 'Three' });
    wb.setName('wide', 'One!$C$1');
    wb.removeSheet('Gone');
    // The sheet's own name is no longer one the workbook says, before
    // anything is written.
    expect(wb.names.map((held) => held.name)).toEqual([
      'wide',
      'onOne',
      'there',
    ]);
    const bytes = await wb.write();
    const back = await Workbook.read(bytes);
    expect(back.sheets.map((s) => s.name)).toEqual(['One', 'Three']);
    // The sheet's own name went with it; the one after it says where
    // that sheet stands now, print area and all.
    expect(back.names).toEqual([
      { name: 'wide', formula: 'One!$C$1', sheet: undefined, hidden: false },
      { name: 'onOne', formula: 'One!$B$1', sheet: 'One', hidden: false },
      {
        name: 'there',
        formula: 'Three!$C$3',
        sheet: 'Three',
        hidden: false,
      },
    ]);
    expect(back.sheet('Three')!.pageSetup.printArea).toBe('A1:B2');
    expect(back.views.map((view) => view.activeTab)).toEqual([1]);
    // Its part is gone from the package, and the others are untouched.
    const parts = (await OpcPackage.open(bytes)).partNames.filter((part) =>
      part.includes('/worksheets/'),
    );
    expect(parts).toEqual([
      '/xl/worksheets/sheet1.xml',
      '/xl/worksheets/sheet3.xml',
    ]);
    expect(await (await OpcPackage.open(bytes)).check()).toEqual([]);
  });

  it('moves the names set and copied here when a sheet before them goes', async () => {
    const made = new Workbook();
    made.addSheet('Gone').cell('A1').value = 1;
    made.addSheet('One').cell('A1').value = 2;
    made.setName('local', 'One!$A$1', { sheet: 'One' });
    made.setName('ofGone', 'Gone!$A$1', { sheet: 'Gone' });
    made.views = [{ firstSheet: 1, activeTab: 1 }];
    const wb = await Workbook.read(await made.write());
    // A print area is a name of the sheet, waiting to be written, and a
    // copied sheet's names are too — on the sheet that goes as well as
    // on the ones that stay.
    wb.sheet('One')!.setPageSetup({ printArea: 'A1:B2' });
    wb.sheet('Gone')!.setPageSetup({ printArea: 'A1:A1' });
    wb.setName('workbookWide', 'One!$B$1');
    wb.setName('setOnGone', 'Gone!$B$1', { sheet: 'Gone' });
    wb.copySheet('One');
    const spare = wb.copySheet('Gone');
    wb.removeSheet(spare.name);
    wb.removeSheet('Gone');
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((s) => s.name)).toEqual(['One', 'One (2)']);
    expect(back.sheet('One')!.pageSetup.printArea).toBe('A1:B2');
    expect(back.views.map((view) => [view.firstSheet, view.activeTab])).toEqual(
      [[0, 0]],
    );
    expect(back.names).toEqual([
      { name: 'local', formula: 'One!$A$1', sheet: 'One', hidden: false },
      {
        name: 'workbookWide',
        formula: 'One!$B$1',
        sheet: undefined,
        hidden: false,
      },
      // The copy takes a name of its own for the workbook name that
      // read the sheet it was copied from, as Excel does.
      {
        name: 'workbookWide',
        formula: "'One (2)'!$B$1",
        sheet: 'One (2)',
        hidden: false,
      },
      {
        name: 'local',
        formula: "'One (2)'!$A$1",
        sheet: 'One (2)',
        hidden: false,
      },
    ]);
  });

  it('leaves a name of a place the file never had as it was written', async () => {
    const made = new Workbook();
    made.addSheet('Gone').cell('A1').value = 1;
    made.addSheet('One').cell('A1').value = 2;
    const pkg = await OpcPackage.open(await made.write());
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/workbook.xml'))
          .replace(
            '</sheets>',
            '</sheets><definedNames>' +
              '<definedName name="odd" localSheetId="x">One!$A$1</definedName>' +
              '</definedNames>',
          ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.removeSheet('Gone');
    const written = new TextDecoder().decode(
      await (await OpcPackage.open(await wb.write())).read('/xl/workbook.xml'),
    );
    // Nobody here knows what that `localSheetId` means, so it stays.
    expect(written).toContain(
      '<definedName name="odd" localSheetId="x">One!$A$1</definedName>',
    );
  });

  it('keeps a sheet whose table, or whose being seen, the workbook needs', async () => {
    const made = new Workbook();
    const gone = made.addSheet('Gone');
    gone.cell('A1').value = 'Value';
    gone.cell('A2').value = 1;
    gone.addTable({ name: 'SalesTable', ref: 'A1:A2' });
    const other = made.addSheet('Other');
    other.cell('A1').formula = 'SUM(SalesTable[Value])';
    const wb = await Workbook.read(await made.write());
    expect(() => wb.removeSheet('Gone')).toThrow(
      /a formula on "Other" reads a table of it/,
    );
    wb.sheet('Other')!.cell('A1').value = 1;
    wb.setName('ReadsTable', 'SUM(SalesTable[Value])');
    expect(() => wb.removeSheet('Gone')).toThrow(
      /the defined name "ReadsTable" reads a table of it/,
    );
    wb.removeName('ReadsTable');
    wb.removeSheet('Gone');
    expect(wb.sheets.map((s) => s.name)).toEqual(['Other']);

    // Excel shows a sheet: the last one that is not hidden stays, and
    // a window picks a sheet that is shown.
    const seen = new Workbook();
    seen.addSheet('Visible').cell('A1').value = 1;
    seen.addSheet('Hidden').cell('A1').value = 2;
    seen.addSheet('Last').cell('A1').value = 3;
    // The window picks the sheet that is about to be hidden-only.
    seen.views = [{ activeTab: 1, firstSheet: 1 }];
    const pkg = await OpcPackage.open(await seen.write());
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/workbook.xml'))
          .replace('name="Hidden"', 'name="Hidden" state="hidden"'),
      ),
    );
    const held = await Workbook.read(await pkg.write());
    held.removeSheet('Visible');
    expect(held.views.map((view) => [view.activeTab, view.firstSheet])).toEqual(
      [[1, 1]],
    );
    expect(() => held.removeSheet('Last')).toThrow(
      /a workbook needs a sheet that is not hidden/,
    );
    // With nothing shown after it, the window looks back instead.
    const behind = new Workbook();
    behind.addSheet('Keep').cell('A1').value = 1;
    behind.addSheet('Middle').cell('A1').value = 2;
    behind.addSheet('Gone').cell('A1').value = 3;
    behind.views = [{ activeTab: 2 }];
    const hiding = await OpcPackage.open(await behind.write());
    hiding.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await hiding.read('/xl/workbook.xml'))
          .replace('name="Middle"', 'name="Middle" state="hidden"'),
      ),
    );
    const back = await Workbook.read(await hiding.write());
    back.removeSheet('Gone');
    expect(back.views.map((view) => view.activeTab)).toEqual([0]);
  });

  it('writes the names of a sheet that stays when one before it goes', async () => {
    const made = new Workbook();
    made.addSheet('Gone').cell('A1').value = 1;
    const three = made.addSheet('Three');
    three.cell('A1').value = 2;
    three.setPageSetup({ printTitles: { rows: '1:2' } });
    made.setName('local', 'Three!$A$1', { sheet: 'Three' });
    const wb = await Workbook.read(await made.write());
    // A print area set here, and a name whose formula a rename moves,
    // are written over their own elements: those say the sheet they
    // belong to now as well.
    wb.sheet('Three')!.setPageSetup({ printTitles: { rows: '5:6' } });
    wb.sheet('Three')!.name = 'Sales';
    wb.removeSheet('Gone');
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((s) => s.name)).toEqual(['Sales']);
    expect(back.sheet('Sales')!.pageSetup.printTitles?.rows).toBe('5:6');
    expect(back.names).toEqual([
      { name: 'local', formula: 'Sales!$A$1', sheet: 'Sales', hidden: false },
    ]);
  });

  it('takes the parts behind the sheet with it', async () => {
    const made = new Workbook();
    made.addSheet('Keep').cell('A1').value = 1;
    made.addSheet('Drop').cell('A1').value = 2;
    const pkg = await OpcPackage.open(await made.write());
    // A drawing on the sheet, with a chart of its own behind it.
    pkg.setPart(
      '/xl/drawings/drawing1.xml',
      utf8Encode(
        '<xdr:wsDr xmlns:xdr="urn:xdr"><xdr:twoCellAnchor/></xdr:wsDr>',
      ),
      'application/vnd.openxmlformats-officedocument.drawing+xml',
    );
    pkg.setPart(
      '/xl/charts/chart1.xml',
      utf8Encode(
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
          '<c:f>Keep!$A$1</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    await pkg.setRelationships('/xl/drawings/drawing1.xml', [
      { id: 'rId1', type: `${REL}chart`, target: '../charts/chart1.xml' },
    ]);
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/worksheets/sheet2.xml'))
          .replace(
            '</worksheet>',
            `<drawing xmlns:r="${NS_RELATIONSHIPS}" r:id="rIdD"/></worksheet>`,
          ),
      ),
    );
    await pkg.setRelationships('/xl/worksheets/sheet2.xml', [
      { id: 'rIdD', type: `${REL}drawing`, target: '../drawings/drawing1.xml' },
      // A link out of the workbook points at no part of it.
      {
        id: 'rIdL',
        type: `${REL}hyperlink`,
        target: 'https://example.com',
        targetMode: 'External',
      },
    ]);
    const wb = await Workbook.read(await pkg.write());
    wb.removeSheet('Drop');
    const out = await OpcPackage.open(await wb.write());
    expect(
      out.partNames.filter(
        (part) => part.includes('chart') || part.includes('drawing'),
      ),
    ).toEqual([]);
    expect(await out.check()).toEqual([]);
  });

  it('leaves what named a sheet that is gone reading nothing', async () => {
    const made = new Workbook();
    const data = made.addSheet('Data');
    const other = made.addSheet('Other');
    data.cell('A1').value = 1;
    data.cell('A2').value = 2;
    other.cell('A1').formula = 'Data!A1+1';
    other.cell('A2').formula = 'SUM(Data!A1:A2)';
    other.cell('A3').formula = 'SUM(Data!A1:Data!A2)';
    // What names no sheet, or another one, is left exactly as it is.
    other.cell('A4').formula = 'A1+1';
    other.cell('A5').formula = 'Data!A1+Other!A1';
    other.cell('A8').formula = 'Data!A1+1';
    other.cell('A9').formula = 'Data!A2+1';
    // A link out of the workbook names no sheet of it.
    other.cell('E1').hyperlink = { url: 'https://example.com' };
    other.addDataValidation('B1', { type: 'list', formula1: 'Data!$A$1' });
    other.addConditionalFormat('D1', {
      type: 'expression',
      formula: 'Data!$A$1>0',
      style: { font: { bold: true } },
    });
    made.setName('rate', 'Data!$A$1');
    const bytes = await made.write();
    const pkg = await OpcPackage.open(bytes);
    // A group of cells sharing one formula, as Excel writes them.
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/worksheets/sheet2.xml'))
          .replace(
            '<f>Data!A1+1</f>',
            '<f t="shared" ref="A8:A9" si="7">Data!A1+1</f>',
          )
          .replace('<f>Data!A2+1</f>', '<f t="shared" si="7"/>'),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    expect(() => wb.removeSheet('Nope')).toThrow(/no sheet named "Nope"/);
    wb.removeSheet('Data');
    const back = await Workbook.read(await wb.write());
    const read = back.sheet('Other')!;
    // What Excel leaves behind for a deleted sheet (16.115 measured).
    // The whole reference goes: Excel will not open a file saying
    // `#REF!A1` (16.115.2 measured, 2026-12-01).
    expect([1, 2, 3, 4, 5].map((row) => read.cell(`A${row}`).formula)).toEqual([
      '#REF!+1',
      'SUM(#REF!)',
      'SUM(#REF!)',
      'A1+1',
      '#REF!+Other!A1',
    ]);
    // The cells that shared one formula each say their own now, read
    // from the anchor as Excel reads them.
    expect([8, 9].map((row) => read.cell(`A${row}`).formula)).toEqual([
      '#REF!+1',
      '#REF!+1',
    ]);
    expect(read.dataValidations[0]!.formula1).toBe('#REF!');
    expect(read.conditionalFormats[0]!.formula).toBe('#REF!>0');
    expect(back.names).toEqual([
      { name: 'rate', formula: '#REF!', sheet: undefined, hidden: false },
    ]);
    expect(back.sheets.map((s) => s.name)).toEqual(['Other']);
    expect(() => back.removeSheet('Other')).toThrow(
      /a workbook needs at least one sheet/,
    );
  });

  it('leaves the shared formulas that named no sheet shared', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    const other = made.addSheet('Other');
    // Two groups in the same rows: the one naming no sheet is seen
    // first, and stays as it was written.
    other.cell('A1').formula = 'C1+2';
    other.cell('A2').formula = 'C2+2';
    other.cell('B1').formula = 'Data!A1+1';
    other.cell('B2').formula = 'Data!A2+1';
    const pkg = await OpcPackage.open(await made.write());
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/worksheets/sheet2.xml'))
          .replace('<f>C1+2</f>', '<f t="shared" ref="A1:A2" si="1">C1+2</f>')
          .replace('<f>C2+2</f>', '<f t="shared" si="1"/>')
          .replace(
            '<f>Data!A1+1</f>',
            '<f t="shared" ref="B1:B2" si="2">Data!A1+1</f>',
          )
          .replace('<f>Data!A2+1</f>', '<f t="shared" si="2"/>'),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.removeSheet('Data');
    const read = (await Workbook.read(await wb.write())).sheet('Other')!;
    expect([
      read.cell('A1').formula,
      read.cell('A2').formula,
      read.cell('B1').formula,
      read.cell('B2').formula,
      // A cell still sharing a group's formula says what that formula
      // reads where it is; the file holds the text once, in A1.
    ]).toEqual(['C1+2', 'C2+2', '#REF!+1', '#REF!+1']);
    // The group that said nothing of the sheet is still written as one
    // group, not as a formula in every cell of it.
    const written = new TextDecoder().decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet2.xml'),
    );
    expect(written).toContain('<f t="shared" ref="A1:A2" si="1">C1+2</f>');
    expect(written).toContain('<f t="shared" si="1"/>');
    expect(written).not.toContain('si="2"');
  });

  it('keeps the range an array formula fills, and drops what it worked out', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    const other = made.addSheet('Other');
    other.cell('D3').formula = 'Data!A1*2';
    other.cell('D4').value = 8;
    const pkg = await OpcPackage.open(await made.write());
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/worksheets/sheet2.xml'))
          .replace(
            '<f>Data!A1*2</f>',
            '<f t="array" ref="D3:D4">Data!A1*2</f><v>4</v>',
          ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.removeSheet('Data');
    const written = new TextDecoder().decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet2.xml'),
    );
    // Still an array formula over the same range: only what it worked
    // out last goes, here and in the cells it fills.
    expect(written).toContain('<f t="array" ref="D3:D4">#REF!*2</f>');
    expect(written).not.toContain('<v>4</v>');
    expect(written).not.toContain('<v>8</v>');
    const read = (await Workbook.read(await wb.write())).sheet('Other')!;
    expect([read.cell('D3').formula, read.cell('D4').value.kind]).toEqual([
      '#REF!*2',
      'empty',
    ]);
  });

  it('keeps a sheet a span of sheets or a link reaches into', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').value = 1;
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Data:Other!A1)';
    expect(() => wb.removeSheet('Data')).toThrow(
      /a reference spanning sheets names it/,
    );
    // A formula naming the sheet both ways is still a formula naming
    // it: what the span says cannot be worked out, so the whole thing
    // is turned down rather than half rewritten.
    other.cell('A1').formula = 'SUM(Data:Other!A1)+Data!A1';
    expect(() => wb.removeSheet('Data')).toThrow(
      /a reference spanning sheets names it \(SUM\(Data:Other!A1\)\+Data!A1\)/,
    );
    // The same of a rule, which is read the same way.
    other.cell('A1').value = 1;
    other.addDataValidation('B1', {
      type: 'list',
      formula1: 'SUM(Data:Other!$A$1)+Data!$A$1',
    });
    expect(() => wb.removeSheet('Data')).toThrow(
      /a reference spanning sheets names it/,
    );
    other.removeDataValidation('B1');
    other.cell('C1').hyperlink = { location: 'Data!A1' };
    expect(() => wb.removeSheet('Data')).toThrow(/a link points into it/);
    other.cell('C1').hyperlink = undefined;
    wb.setName('span', 'SUM(Data:Other!A1)');
    expect(() => wb.removeSheet('Data')).toThrow(
      /the defined name "span" spans sheets to it/,
    );
    // A name saying it both ways, as a formula may.
    wb.setName('span', 'SUM(Data:Other!$A$1)+Data!$A$1');
    expect(() => wb.removeSheet('Data')).toThrow(
      /the defined name "span" spans sheets to it/,
    );
    wb.removeName('span');
    wb.removeSheet('Data');
    expect(wb.sheets.map((s) => s.name)).toEqual(['Other']);
  });

  it('says no to taking out a sheet the rest of the workbook cannot lose', async () => {
    // A chart sheet, and a Strict workbook, as renaming refuses them.
    const charts = await withChartsheet();
    expect(() =>
      charts.document.removeSheet(charts.document.sheets[0]!),
    ).toThrow(/only worksheets can be removed/);

    const wb = new Workbook();
    const data = wb.addSheet('Data');
    const other = wb.addSheet('Other');
    data.cell('A1').value = 1;
    other.cell('A1').value = 'item';
    other.cell('A2').value = 1;
    other.cell('A3').value = 2;
    other.addTable({
      name: 'Sales',
      ref: 'A1:A4',
      totalsRow: true,
      columns: [
        { name: 'item', totalsFunction: 'custom', totalsFormula: 'Data!A1' },
      ],
    });
    expect(() => wb.removeSheet('Data')).toThrow(
      /on "Other", a column formula of table "Sales" names it/,
    );

    // The rules of the sheets that stay are looked at, and a rule that
    // was taken out, or one with nothing to say, names nothing.
    const quiet = new Workbook();
    const kept = quiet.addSheet('Data');
    kept.cell('A1').value = 1;
    kept.addConditionalFormat('A1', {
      type: 'expression',
      formula: 'A1>0',
      style: { font: { bold: true } },
    });
    kept.removeConditionalFormats([0]);
    kept.addDataValidation('B1', { type: 'any' });
    quiet.addSheet('Spare');
    quiet.removeSheet('Spare');
    expect(quiet.sheets.map((s) => s.name)).toEqual(['Data']);
  });

  it('says no where a kept part or an extension names the sheet', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    made.addSheet('Other');
    const pkg = await OpcPackage.open(await made.write());
    pkg.setPart(
      '/xl/charts/chart1.xml',
      utf8Encode(
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
          '<c:f>Data!$A$1</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    // One that says the name only in a label it caches reads nothing
    // of the sheet, so it is left exactly as it is.
    const cached =
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:v>Data!x</c:v></c:chartSpace>';
    pkg.setPart(
      '/xl/charts/chart2.xml',
      utf8Encode(cached),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    // A chart whose reference spans sheets cannot follow: where the
    // span runs now is nothing xcelljs works out, so the sheet stays.
    const spanning = await OpcPackage.open(await pkg.write());
    spanning.setPart(
      '/xl/charts/chart1.xml',
      utf8Encode(
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
          '<c:f>SUM(Data:Other!$A$1)</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    const spanned = await Workbook.read(await spanning.write());
    expect(() => spanned.removeSheet('Data')).toThrow(
      /a chart has a reference spanning sheets to it/,
    );
    const reading = await Workbook.read(await pkg.write());
    // A chart's references follow, as a rename's do.
    reading.removeSheet('Data');
    expect(
      new TextDecoder().decode(
        await (
          await OpcPackage.open(await reading.write())
        ).read('/xl/charts/chart1.xml'),
      ),
    ).toContain('<c:f>#REF!</c:f>');
    expect(
      new TextDecoder().decode(
        await (
          await OpcPackage.open(await reading.write())
        ).read('/xl/charts/chart2.xml'),
      ),
    ).toBe(cached);
    const withPivot = await OpcPackage.open(await made.write());
    withPivot.setPart(
      '/xl/pivotCache/pivotCacheDefinition1.xml',
      utf8Encode(
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource>' +
          '<worksheetSource sheet="Data" ref="A1:A2"/></cacheSource>' +
          '</pivotCacheDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
    );
    const pivoted = await Workbook.read(await withPivot.write());
    expect(() => pivoted.removeSheet('Data')).toThrow(
      /a pivot table or a part xcelljs only keeps reads it/,
    );

    const held = await OpcPackage.open(await made.write());
    held.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await held.read('/xl/worksheets/sheet2.xml'))
          .replace(
            '</worksheet>',
            '<extLst><ext uri="{X}"><thing f="Data!A1"/></ext></extLst></worksheet>',
          ),
      ),
    );
    const extended = await Workbook.read(await held.write());
    expect(() => extended.removeSheet('Data')).toThrow(
      /on "Other", its extensions \(extLst\) name it/,
    );
    expect(extended.sheets.map((s) => s.name)).toEqual(['Data', 'Other']);
  });

  it('renames a sheet, and everything that named it follows', async () => {
    const made = new Workbook();
    const data = made.addSheet('Data');
    const other = made.addSheet('Other');
    data.cell('A1').value = 1;
    data.addDataValidation('B1', {
      type: 'list',
      formula1: 'Data!$A$1:$A$3',
    });
    other.cell('A1').formula = "Data!A1+SUM('Data'!A1:A2)";
    // A reference spanning sheets says the same span under its new name.
    other.cell('A2').formula = 'Data:Other!A1';
    // A range may name the sheet at each end, and one may be a cell of
    // another workbook's sheet of that name, which is not this one.
    other.cell('A3').formula = 'SUM(Data!A1:Data!A2)';
    other.cell('A4').formula = 'SUM(Data!A1:A2)';
    other.cell('A5').formula = "SUM('[1]Other:Data'!A1)+'[1]Data'!A1";
    // A link over a range is one element, and one out of the workbook
    // points into another file.
    other.cell('E1').hyperlink = {
      url: 'https://example.com/Other.xlsx',
      location: 'Data!A1',
    };
    other.cell('B1').hyperlink = { location: 'Data!A1' };
    other.addConditionalFormat('C1', {
      type: 'expression',
      formula: 'Data!$A$1>0',
      style: { font: { bold: true } },
    });
    made.setName('rate', 'Data!$A$1');
    made.setName('local', 'Data!$A$2', { sheet: 'Data' });
    data.setPageSetup({ printArea: 'A1:B2' });

    const wb = await Workbook.read(await made.write());
    wb.sheet('Data')!.name = 'Sales 2026';
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((s) => s.name)).toEqual(['Sales 2026', 'Other']);
    const read = back.sheet('Other')!;
    expect(read.cell('A1').formula).toBe(
      "'Sales 2026'!A1+SUM('Sales 2026'!A1:A2)",
    );
    expect(read.cell('A2').formula).toBe("'Sales 2026:Other'!A1");
    expect(read.cell('A3').formula).toBe(
      "SUM('Sales 2026'!A1:'Sales 2026'!A2)",
    );
    expect(read.cell('A4').formula).toBe("SUM('Sales 2026'!A1:A2)");
    expect(read.cell('A5').formula).toBe(
      "SUM('[1]Other:Data'!A1)+'[1]Data'!A1",
    );
    expect(read.cell('E1').hyperlink).toEqual({
      url: 'https://example.com/Other.xlsx',
      location: 'Data!A1',
    });
    // Renamed again to a name needing no quotes, the span needs none.
    const plain = await Workbook.read(await wb.write());
    plain.sheet('Sales 2026')!.name = 'Sales';
    expect(
      (await Workbook.read(await plain.write())).sheet('Other')!.cell('A2')
        .formula,
    ).toBe('Sales:Other!A1');
    expect(read.cell('B1').hyperlink).toEqual({
      location: "'Sales 2026'!A1",
    });
    expect(read.conditionalFormats[0]!.formula).toBe("'Sales 2026'!$A$1>0");
    expect(back.names).toEqual([
      {
        name: 'rate',
        formula: "'Sales 2026'!$A$1",
        sheet: undefined,
        hidden: false,
      },
      {
        name: 'local',
        formula: "'Sales 2026'!$A$2",
        sheet: 'Sales 2026',
        hidden: false,
      },
    ]);
    const renamed = back.sheet('Sales 2026')!;
    expect(renamed.pageSetup.printArea).toBe('A1:B2');
    expect(renamed.dataValidations[0]!.formula1).toBe("'Sales 2026'!$A$1:$A$3");
  });

  it('renames for rules and formats made here, and leaves a dropped one', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    const other = wb.addSheet('Other');
    data.cell('A1').value = 1;
    // Nothing is read from a file here: these rules have no markup of
    // their own, so they are written from what they say.
    other.addDataValidation('A1', { type: 'list', formula1: 'Data!$A$1:$A$2' });
    other.addConditionalFormat('B1', {
      type: 'expression',
      formula: 'Data!$A$1>0',
      style: { font: { bold: true } },
    });
    other.addConditionalFormat('C1', {
      type: 'expression',
      formula: 'Data!$A$2>0',
      style: { font: { italic: true } },
    });
    other.removeConditionalFormats([1]);
    // A link made here has no markup of its own either.
    other.cell('D1').hyperlink = { location: 'Data!A1' };
    data.name = 'Sales';
    const back = await Workbook.read(await wb.write());
    const read = back.sheet('Other')!;
    expect(read.dataValidations[0]!.formula1).toBe('Sales!$A$1:$A$2');
    expect(read.conditionalFormats.map((held) => held.formula)).toEqual([
      'Sales!$A$1>0',
    ]);
    expect(read.cell('D1').hyperlink).toEqual({ location: 'Sales!A1' });
  });

  it('rewrites a link over a range where it stands, markup and all', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    const other = made.addSheet('Other');
    other.cell('A1').formula = 'Data!A1+1';
    other.cell('D1').hyperlink = { location: 'Data!A1' };
    const pkg = await OpcPackage.open(await made.write());
    const sheet = new TextDecoder().decode(
      await pkg.read('/xl/worksheets/sheet2.xml'),
    );
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        sheet
          // A link over a range, as Excel writes one, with a revision
          // id and a comment beside it.
          .replace('<hyperlink ref="D1"', '<hyperlink xr:uid="{1}" ref="D1:D2"')
          .replace('<hyperlinks>', '<hyperlinks><!--keep-link-->'),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.sheet('Data')!.name = 'Sales';
    const written = new TextDecoder().decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/worksheets/sheet2.xml'),
    );
    expect(written).toContain(
      '<hyperlinks><!--keep-link--><hyperlink xr:uid="{1}" ref="D1:D2" ' +
        'location="Sales!A1"/></hyperlinks>',
    );
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((s) => s.name)).toEqual(['Sales', 'Other']);
    expect(back.sheet('Other')!.cell('A1').formula).toBe('Sales!A1+1');
  });

  it('says no to a name another sheet has, and takes a change of case', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').value = 1;
    wb.addSheet('Other');
    const data = wb.sheet('Data')!;
    expect(() => {
      data.name = 'other';
    }).toThrow(/a sheet named "other" already exists/);
    expect(() => {
      data.name = 'a/b';
    }).toThrow(/\\ \/ \? \* \[ \] :/);
    expect(() => {
      data.name = 'x'.repeat(32);
    }).toThrow(/longer than 31 characters/);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Other']);
    // Its own name spelled another way is the same sheet, so it is taken
    // (ExcelJS refuses even this: apps/docs/migration.md).
    data.name = 'DATA';
    expect((await Workbook.read(await wb.write())).sheets[0]!.name).toBe(
      'DATA',
    );
  });

  it('writes nothing for a rename that says what the sheet is called', async () => {
    const bytes = fixture('xlsxwriter-features.xlsx');
    const wb = await Workbook.read(bytes);
    wb.sheet('Report')!.name = 'Report';
    expect(wb.isModified).toBe(false);
    const written = await wb.write();
    const part = async (b: Uint8Array) =>
      (await OpcPackage.open(b)).readText('/xl/workbook.xml');
    expect(await part(written)).toBe(await part(bytes));
  });

  it('says no where a pivot table or a kept part names the sheet', async () => {
    const made = async () => {
      const wb = new Workbook();
      wb.addSheet('Data').cell('A1').value = 1;
      wb.addSheet('Other');
      return await OpcPackage.open(await wb.write());
    };
    for (const [partName, text, type] of [
      [
        '/xl/pivotCache/pivotCacheDefinition1.xml',
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource>' +
          '<worksheetSource sheet="Data" ref="A1:A2"/></cacheSource>' +
          '</pivotCacheDefinition>',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
      ],
      [
        // A chart kind xcelljs only keeps, which it cannot rewrite.
        '/xl/charts/chartEx1.xml',
        '<cx:chartSpace xmlns:cx="urn:cx"><cx:f>Data!$A$1</cx:f></cx:chartSpace>',
        'application/vnd.ms-office.chartex+xml',
      ],
    ] as const) {
      const pkg = await made();
      pkg.setPart(partName, utf8Encode(text), type);
      const wb = await Workbook.read(await pkg.write());
      expect(() => {
        wb.sheet('Data')!.name = 'Sales';
      }).toThrow(/a pivot table or a part xcelljs only keeps names it/);
      expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Other']);
    }
  });

  it('renames a chart’s sheet, and a shared formula naming it', async () => {
    const made = new Workbook();
    const data = made.addSheet('Data');
    const other = made.addSheet('Other');
    data.cell('A1').value = 1;
    // The group naming no sheet comes first, so it is seen before the
    // one that is rewritten.
    for (let row = 1; row <= 2; row++)
      other.cell(`A${row}`).formula = `C${row}+1`;
    for (let row = 1; row <= 3; row++)
      other.cell(`B${row}`).formula = `Data!A${row}+1`;
    // A link into another sheet, and one out of the workbook: neither
    // names the sheet being renamed.
    other.cell('D1').hyperlink = { location: 'Other!A1' };
    other.cell('D2').hyperlink = { url: 'https://example.com' };
    const pkg = await OpcPackage.open(await made.write());
    // A sheet whose cells share one formula, as Excel writes them.
    const sheetPart = new TextDecoder()
      .decode(await pkg.read('/xl/worksheets/sheet2.xml'))
      .replace(
        '<f>Data!A1+1</f>',
        '<f t="shared" ref="B1:B3" si="0">Data!A1+1</f>',
      )
      .replace('<f>Data!A2+1</f>', '<f t="shared" si="0"/>')
      .replace('<f>Data!A3+1</f>', '<f t="shared" si="0"/>')
      // A group naming no sheet stays shared, and stays as written.
      .replace('<f>C1+1</f>', '<f t="shared" ref="A1:A2" si="1">C1+1</f>')
      .replace('<f>C2+1</f>', '<f t="shared" si="1"/>');
    pkg.setPart('/xl/worksheets/sheet2.xml', utf8Encode(sheetPart));
    pkg.setPart(
      '/xl/charts/chart1.xml',
      utf8Encode(
        '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
          '<c:f>Data!$A$1</c:f></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    // A chart saying the name only in a label it caches is not one that
    // reads the sheet: it is left exactly as it is.
    const cached =
      '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      '<c:v>Data!x</c:v></c:chartSpace>';
    pkg.setPart(
      '/xl/charts/chart2.xml',
      utf8Encode(cached),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    const wb = await Workbook.read(await pkg.write());
    wb.sheet('Data')!.name = 'Sales';
    const written = await OpcPackage.open(await wb.write());
    expect(
      new TextDecoder().decode(await written.read('/xl/charts/chart1.xml')),
    ).toContain('<c:f>Sales!$A$1</c:f>');
    expect(
      new TextDecoder().decode(await written.read('/xl/charts/chart2.xml')),
    ).toBe(cached);
    const back = await Workbook.read(await written.write());
    expect(
      [1, 2, 3].map((row) => back.sheet('Other')!.cell(`B${row}`).formula),
    ).toEqual(['Sales!A1+1', 'Sales!A2+1', 'Sales!A3+1']);
    expect(
      [1, 2].map((row) => back.sheet('Other')!.cell(`A${row}`).formula),
    ).toEqual(['C1+1', 'C2+1']);
  });

  it('says no where a chart sheet or a table formula names it', async () => {
    // A chart sheet is no worksheet: `wb.sheets` does not list one, so
    // the document is asked directly.
    const charts = await withChartsheet();
    const chartsheet = charts.document.sheets[0]!;
    expect(chartsheet.entry.name).toBe('Chart');
    expect(() => charts.document.renameSheet(chartsheet, 'Renamed')).toThrow(
      /only worksheets can be renamed/,
    );

    const wb = new Workbook();
    const data = wb.addSheet('Data');
    const other = wb.addSheet('Other');
    data.cell('A1').value = 1;
    other.cell('A1').value = 'item';
    other.cell('B1').value = 'sold';
    other.cell('C1').value = 'cost';
    other.cell('D1').value = 'rate';
    other.cell('A2').value = 1;
    other.cell('A3').value = 2;
    other.addTable({
      name: 'Sales',
      ref: 'A1:D4',
      totalsRow: true,
      columns: [
        // One formula names no sheet at all, and one is read through the
        // table itself: neither is a reference to a sheet.
        { name: 'item', totalsFunction: 'custom', totalsFormula: 'SUM(A2:A3)' },
        {
          name: 'sold',
          totalsFunction: 'custom',
          totalsFormula: 'SUM(Sales[sold])',
        },
        // Another workbook's sheet of that name is not this one.
        { name: 'cost', totalsFunction: 'custom', totalsFormula: '[1]Data!A1' },
        { name: 'rate', totalsFunction: 'custom', totalsFormula: 'Data!A1' },
      ],
    });
    expect(() => {
      data.name = 'Renamed';
    }).toThrow(/a column formula of table "Sales" names it/);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Other']);
  });

  it('keeps a renamed sheet out of the parts that cannot follow it', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const pkg = await OpcPackage.open(await wb.write());
    const text = new TextDecoder().decode(
      await pkg.read('/xl/worksheets/sheet1.xml'),
    );
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        text.replace(
          '</worksheet>',
          `<extLst><ext uri="{X}"><thing f="Notes!A1"/></ext></extLst></worksheet>`,
        ),
      ),
    );
    const back = await Workbook.read(await pkg.write());
    expect(() => {
      back.sheet('Notes')!.name = 'Renamed';
    }).toThrow(/extensions \(extLst\) name it/);
    expect(back.sheets.map((s) => s.name)).toEqual(['Report', 'Notes']);
    // A sheet whose name needs quotes is named that way in there too.
    back.sheet('Report')!.name = 'My Sheet';
    const quoted = await OpcPackage.open(await back.write());
    quoted.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await quoted.read('/xl/worksheets/sheet2.xml'))
          .replace(
            '</worksheet>',
            `<extLst><ext uri="{X}"><thing f="'My Sheet'!A1"/></ext></extLst></worksheet>`,
          ),
      ),
    );
    const again = await Workbook.read(await quoted.write());
    expect(() => {
      again.sheet('My Sheet')!.name = 'Renamed';
    }).toThrow(/extensions \(extLst\) name it/);
  });

  it('copies a sheet as the last one, its formulas and names following, as Excel does', async () => {
    const wb = await named();
    const before = await read(wb, '/xl/worksheets/sheet1.xml');
    const copy = wb.copySheet('data');
    expect(copy.name).toBe('Data (2)');
    expect(wb.sheets.map((s) => s.name)).toEqual([
      'Data',
      'Other',
      'Third',
      'Data (2)',
    ]);
    expect(copy.cell('B1').formula).toBe("'Data (2)'!A1+A1+'Other'!A1");
    expect(copy.cell('A2').value).toEqual({ kind: 'string', value: 'two' });
    expect(copy.cell('A2').style.font?.bold).toBe(true);
    expect(copy.merges).toEqual(['C1:D1']);
    expect(copy.column('C').width).toBe(20);
    expect(copy.row(2).height).toBe(30);
    expect(copy.dataValidations[0]).toMatchObject({
      formula1: "'Data (2)'!$A$1>0",
    });
    expect(copy.conditionalFormats[0]).toMatchObject({
      formula: "'Data (2)'!$A$1>0",
    });
    expect(copy.pageSetup.printArea).toBe('A1:B2');
    // The original stays as it was, byte for byte.
    expect(await read(wb, '/xl/worksheets/sheet1.xml')).toBe(before);
    const names = await read(wb, '/xl/workbook.xml');
    expect(names).toContain(
      `<definedName name="loc" localSheetId="3">'Data (2)'!$A$1</definedName>` +
        `<definedName name="glob" localSheetId="3">'Data (2)'!$A$2</definedName>` +
        `<definedName name="gMix" localSheetId="3">SUM('Data (2)'!$A$1,Other!$A$1)</definedName>` +
        `<definedName name="mine" localSheetId="3">'Data (2)'!$B$1</definedName>`,
    );
    // A name of the sheet's own wins over the workbook's; others stay.
    expect(names.match(/name="mine"/g)).toHaveLength(3);
    expect(names.match(/name="gOther"/g)).toHaveLength(1);
    expect(names.match(/name="tloc"/g)).toHaveLength(1);
    const again = await Workbook.read(await wb.write());
    expect(again.sheet('Data (2)')!.cell('B1').formula).toBe(
      "'Data (2)'!A1+A1+'Other'!A1",
    );
    // Copied again, the next number; or a name given.
    expect(again.copySheet('Data').name).toBe('Data (3)');
    expect(again.copySheet('Other', 'Spare').name).toBe('Spare');
    expect(again.sheets.at(-1)!.cell('A1').value).toEqual({
      kind: 'number',
      value: 10,
    });
  });

  it('copies sheets changed here, their pending names included', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.cell('A1').value = 1;
    data.setPageSetup({ printArea: 'A1:A3' });
    const copy = wb.copySheet('Data');
    copy.cell('A1').value = 2;
    expect(data.cell('A1').value).toEqual({ kind: 'number', value: 1 });
    expect(copy.pageSetup.printArea).toBe('A1:A3');
    const back = await Workbook.read(await wb.write());
    expect(back.sheet('Data (2)')!.cell('A1').value).toEqual({
      kind: 'number',
      value: 2,
    });
  });

  it('keeps copied names in later edits and copies', async () => {
    const wb = await named();
    const copy = wb.copySheet('Data', 'Copy');
    copy.insertRows(1);
    const names = () => read(wb, '/xl/workbook.xml');
    expect(await names()).toContain(
      '<definedName name="loc" localSheetId="3">Copy!$A$2</definedName>',
    );
    wb.copySheet('Copy');
    expect(await names()).toContain(
      `<definedName name="loc" localSheetId="4">'Copy (2)'!$A$2</definedName>`,
    );
  });

  it('changes a copied name where it stands, and copies it hidden', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    made.setName('local', 'Data!$A$1', { sheet: 'Data' });
    const wb = await Workbook.read(await made.write());
    const copy = wb.copySheet('Data');
    // The copy's name is there to be seen as soon as the sheet is.
    expect(wb.names).toEqual([
      { name: 'local', formula: 'Data!$A$1', sheet: 'Data', hidden: false },
      {
        name: 'local',
        formula: `'Data (2)'!$A$1`,
        sheet: 'Data (2)',
        hidden: false,
      },
    ]);
    // So setting it again is that name, not a second one of the name.
    wb.setName('local', 'Data!$B$1', { sheet: copy.name, hidden: true });
    const back = await Workbook.read(await wb.write());
    expect(back.names).toEqual([
      { name: 'local', formula: 'Data!$A$1', sheet: 'Data', hidden: false },
      {
        name: 'local',
        formula: 'Data!$B$1',
        sheet: 'Data (2)',
        hidden: true,
      },
    ]);
    // A name set here is copied as it was set, hiding and all.
    const fresh = new Workbook();
    fresh.addSheet('Data').cell('A1').value = 1;
    fresh.setName('shy', 'Data!$A$1', { sheet: 'Data', hidden: true });
    fresh.copySheet('Data');
    expect((await Workbook.read(await fresh.write())).names).toEqual([
      { name: 'shy', formula: 'Data!$A$1', sheet: 'Data', hidden: true },
      {
        name: 'shy',
        formula: `'Data (2)'!$A$1`,
        sheet: 'Data (2)',
        hidden: true,
      },
    ]);
  });

  it('takes a copied name out, and copies one changed here', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 1;
    made.setName('local', 'Data!$A$1', { sheet: 'Data', hidden: true });
    const wb = await Workbook.read(await made.write());
    const copy = wb.copySheet('Data');
    // Saying nothing about hiding leaves the copy hidden, as the name
    // it was copied from is.
    wb.setName('local', 'Data!$C$3', { sheet: copy.name });
    // Copied again, the copy carries what it was changed to.
    const twice = wb.copySheet(copy.name);
    wb.setName('local', 'Data!$D$4', { sheet: twice.name, hidden: false });
    const spare = wb.copySheet('Data');
    wb.removeName('local', spare.name);
    // A copy shown again where the name it came from is hidden.
    const shown = wb.copySheet('Data');
    wb.setName('local', 'Data!$E$5', { sheet: shown.name, hidden: false });
    expect(wb.names).toEqual([
      { name: 'local', formula: 'Data!$A$1', sheet: 'Data', hidden: true },
      { name: 'local', formula: 'Data!$D$4', sheet: 'Data (3)', hidden: false },
      { name: 'local', formula: 'Data!$C$3', sheet: 'Data (2)', hidden: true },
      { name: 'local', formula: 'Data!$E$5', sheet: 'Data (5)', hidden: false },
    ]);
    expect((await Workbook.read(await wb.write())).names).toEqual([
      { name: 'local', formula: 'Data!$A$1', sheet: 'Data', hidden: true },
      // A copy changed here is said anew, so it is written after the
      // copies that keep the element they were read from.
      { name: 'local', formula: 'Data!$D$4', sheet: 'Data (3)', hidden: false },
      { name: 'local', formula: 'Data!$C$3', sheet: 'Data (2)', hidden: true },
      { name: 'local', formula: 'Data!$E$5', sheet: 'Data (5)', hidden: false },
    ]);
  });

  it('refuses a name it cannot rewrite before adding the copy', async () => {
    const wb = new Workbook();
    wb.addSheet('Data');
    wb.addSheet('Other');
    const pkg = await OpcPackage.open(await wb.write());
    const text = new TextDecoder().decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        text.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="span">SUM(Data:Other!$A$1)</definedName></definedNames>',
        ),
      ),
    );
    const back = await Workbook.read(await pkg.write());
    expect(() => back.copySheet('Data', 'Copy')).toThrow(
      /cannot copy sheet "Data": a reference spans sheets from or to "Data"/,
    );
    expect(back.sheets.map((s) => s.name)).toEqual(['Data', 'Other']);
    expect(back.isModified).toBe(false);
  });

  it('copies linked hyperlinks with their targets, as Excel does', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.cell('A1').hyperlink = {
      url: 'https://example.com/a',
      tooltip: 'tip',
    };
    data.cell('A2').hyperlink = { location: 'Data!B1' };
    // Added here, then read from the file: both copy.
    const copy = wb.copySheet('Data');
    expect(copy.cell('A1').hyperlink).toEqual({
      url: 'https://example.com/a',
      tooltip: 'tip',
    });
    expect(copy.cell('A2').hyperlink).toEqual({ location: 'Data!B1' });
    // A copy's copy, before writing, carries the targets too.
    expect(wb.copySheet(copy.name, 'Twice').cell('A1').hyperlink?.url).toBe(
      'https://example.com/a',
    );
    const read = await Workbook.read(await wb.write());
    expect(read.sheet('Data (2)')!.cell('A1').hyperlink?.url).toBe(
      'https://example.com/a',
    );
    const again = read.copySheet('Data (2)');
    expect(again.cell('A1').hyperlink?.url).toBe('https://example.com/a');
    // A link removed from a copy takes its target with it; a new one adds its own.
    again.cell('A1').hyperlink = undefined;
    again.cell('B1').hyperlink = 'https://example.com/b';
    expect(again.name).toBe('Data (3)');
    const back = (await Workbook.read(await read.write())).sheet('Data (3)')!;
    expect(back.cell('A1').hyperlink).toBeUndefined();
    expect(back.cell('A2').hyperlink).toEqual({ location: 'Data!B1' });
    expect(back.cell('B1').hyperlink?.url).toBe('https://example.com/b');
    const pkg = await OpcPackage.open(await read.write());
    const rels = await pkg.relationships('/xl/worksheets/sheet4.xml');
    expect(rels.map((r) => r.target)).toEqual(['https://example.com/b']);
  });

  it('copies a copy with many linked hyperlinks quickly', () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    for (let r = 1; r <= 65_530; r++)
      data.cell(r, 1).hyperlink = `https://example.com/${r}`;
    const copy = wb.copySheet('Data');
    const started = cpuMillis();
    const again = wb.copySheet(copy.name);
    // Each relationship was looked up in every other, which cost 13,960
    // CPU milliseconds where this costs 570–620 (measured 2026-11-27,
    // with the set in `currentRelationships` put back the old way). The
    // budget is CPU milliseconds (`cpuMillis`), and wider than the rest:
    // this is the heaviest of these tests, and once in about ten runs of
    // `pnpm check` it passed 2000 — CPU time does not count the waiting
    // a loaded machine does, but ninety-odd workers fighting over memory
    // do make the same work cost more cycles.
    expect(cpuMillis() - started).toBeLessThan(4000);
    expect(again.cell(65_530, 1).hyperlink?.url).toBe(
      'https://example.com/65530',
    );
  });

  it('copies tables with the sheet, named as Excel names them', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.addTable({ name: 'Sales', ref: 'A1:B3', columns: ['a', 'b'] });
    data.addTable({ name: 'Costs', ref: 'D1:E3', columns: ['x', 'y'] });
    data.cell('B2').formula = 'SUM(Sales[a])+SUM(Costs[x])';
    data.cell('G1').formula = 'SUM(Sales[a])+Data!A2';
    data.cell('H1').formula = 'Data!A2+1';
    data.cell('H2').formula = 'Data!A2&"Sales"';
    const other = wb.addSheet('Other');
    other.cell('A1').formula = 'SUM(Sales[a])';
    const read = await Workbook.read(await wb.write());
    const copy = read.copySheet('Data');
    const tables = (ws: Worksheet) =>
      ws.tables.map((t) => `${t.name} ${t.ref}`);
    expect(tables(copy)).toEqual(['Sales4 A1:B3', 'Costs5 D1:E3']);
    expect(tables(read.sheet('Data')!)).toEqual(['Sales A1:B3', 'Costs D1:E3']);
    expect(copy.cell('B2').formula).toBe('SUM(Sales4[a])+SUM(Costs5[x])');
    // Naming a copied table, its sheet references stay (Excel).
    expect(copy.cell('G1').formula).toBe('SUM(Sales4[a])+Data!A2');
    expect(copy.cell('H1').formula).toBe("'Data (2)'!A2+1");
    // A table's name in text is no reference to it.
    expect(copy.cell('H2').formula).toBe(`'Data (2)'!A2&"Sales"`);
    expect(read.sheet('Other')!.cell('A1').formula).toBe('SUM(Sales[a])');
    const back = await Workbook.read(await read.write());
    expect(tables(back.sheet('Data (2)')!)).toEqual([
      'Sales4 A1:B3',
      'Costs5 D1:E3',
    ]);
    // Copied again (a copy's tables too), the next free ids.
    expect(tables(back.copySheet('Data (2)'))).toEqual([
      'Sales46 A1:B3',
      'Costs57 D1:E3',
    ]);
    // Tables added here copy the same way, and the copy's tables are tables
    // like any other.
    const added = new Workbook();
    added
      .addSheet('S')
      .addTable({ name: 'T', ref: 'A1:B2', columns: ['a', 'b'] });
    const twin = added.copySheet('S');
    expect(tables(twin)).toEqual(['T_3 A1:B2']);
    twin.insertRows(1);
    expect(tables(twin)).toEqual(['T_3 A2:B3']);
    // A table it cannot copy, or whose copy's name is taken, is refused.
    const query = await Workbook.read(await wb.write());
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/tables/table1.xml',
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read('/xl/tables/table1.xml'))
          .replace(' id="1"', ' tableType="queryTable" id="1"'),
      ),
    );
    const queried = await Workbook.read(await pkg.write());
    expect(() => queried.copySheet('Data')).toThrow(
      /table "Sales" is a query or XML table/,
    );
    query
      .sheet('Other')!
      .addTable({ name: 'Sales5', ref: 'C1:D2', columns: ['p', 'q'] });
    // (Its id, 3, makes the copy's 5.)
    expect(() => query.copySheet('Data')).toThrow(/would be named "Sales5"/);
    pkg.setPart('/xl/tables/table1.xml', utf8Encode('<notATable/>'));
    // A <tableParts> holding what xcelljs does not model is not copied.
    pkg.setPart(
      '/xl/tables/table1.xml',
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/tables/table1.xml'),
    );
    const sheetPart = '/xl/worksheets/sheet1.xml';
    const sheetText = new TextDecoder().decode(await pkg.read(sheetPart));
    pkg.setPart(
      sheetPart,
      utf8Encode(
        sheetText.replace(
          '<tableParts count="2"',
          '<tableParts count="2" xmlns:p="urn:p" p:owner="KEEP"',
        ),
      ),
    );
    const owned = await Workbook.read(await pkg.write());
    expect(() => owned.copySheet('Data')).toThrow(
      /its <tableParts> holds attributes or elements xcelljs does not model/,
    );
    pkg.setPart(sheetPart, utf8Encode(sheetText));
    pkg.setPart('/xl/tables/table1.xml', utf8Encode('<notATable/>'));
    const unread = await Workbook.read(await pkg.write());
    expect(() => unread.copySheet('Data')).toThrow(
      /a table part of it cannot be read/,
    );
  });

  it('copies notes with the sheet, boxes and all, with shape ids of their own', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.cell('A1').note = { text: 'first', author: 'Kim', visible: true };
    data.cell('B3').note = {
      text: [{ text: 'bo', font: { bold: true } }, { text: 'ld' }],
    };
    data.cell('C1').formula = 'Data!A1';
    const read = await Workbook.read(await wb.write());
    // Notes added since come along too.
    read.sheet('Data')!.cell('C5').note = 'added';
    const copy = read.copySheet('Data');
    const original = read.sheet('Data')!;
    expect(copy.notes).toEqual(original.notes);
    expect(copy.cell('C1').formula).toBe("'Data (2)'!A1");
    const bytes = await read.write();
    const back = await Workbook.read(bytes);
    expect(back.sheet('Data (2)')!.notes).toEqual(back.sheet('Data')!.notes);
    expect(back.sheet('Data (2)')!.notes.map((n) => n.address)).toEqual([
      'A1',
      'B3',
      'C5',
    ]);
    // Parts of its own, the boxes where they were, the shape ids not shared.
    const pkg = await OpcPackage.open(bytes);
    const text = async (name: string) =>
      new TextDecoder().decode(await pkg.read(name));
    const rels = await pkg.relationships('/xl/worksheets/sheet2.xml');
    expect(rels.map((r) => r.target).sort()).toEqual([
      '../comments2.xml',
      '../drawings/vmlDrawing2.vml',
    ]);
    const sheet2 = await text('/xl/worksheets/sheet2.xml');
    expect(sheet2.match(/<legacyDrawing /g)).toHaveLength(1);
    const vml1 = await text('/xl/drawings/vmlDrawing1.vml');
    const vml2 = await text('/xl/drawings/vmlDrawing2.vml');
    const anchors = (vml: string) =>
      [...vml.matchAll(/<x:Anchor>([^<]*)</g)].map((m) => m[1]);
    expect(anchors(vml2)).toEqual(anchors(vml1));
    const ids = (vml: string) =>
      [...vml.matchAll(/id="(_x0000_s\d+)"/g)].map((m) => m[1]);
    expect(ids(vml1)).toEqual(['_x0000_s1025', '_x0000_s1026', '_x0000_s1027']);
    expect(ids(vml2)).toEqual(['_x0000_s2049', '_x0000_s2050', '_x0000_s2051']);
    expect(vml2).toContain('data="2"');
    // A copy's notes are notes like any other, and copy again.
    const twin = back.sheet('Data (2)')!;
    twin.cell('A1').note = undefined;
    twin.insertRows(1);
    expect(twin.notes.map((n) => n.address)).toEqual(['B4', 'C6']);
    expect(back.copySheet('Data (2)').notes.map((n) => n.address)).toEqual([
      'B4',
      'C6',
    ]);
    const again = await OpcPackage.open(await back.write());
    expect(
      new TextDecoder().decode(
        await again.read('/xl/drawings/vmlDrawing3.vml'),
      ),
    ).toContain('data="3"');
    expect(back.sheet('Data')!.notes).toHaveLength(3);
    // In-memory workbooks copy theirs the same way.
    const fresh = new Workbook();
    fresh.addSheet('S').cell('A1').note = 'n';
    expect(fresh.copySheet('S').notes.map((n) => n.text)).toEqual(['n']);
  });

  it('copies pictures with the sheet, sharing their images', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.addImage({ data: png(10, 20), at: 'B2', name: 'Logo' });
    data.addImage({ data: png(8, 8), at: 'C3:D4' });
    const read = await Workbook.read(await wb.write());
    const original = read.sheet('Data')!;
    // A picture added since comes along too, its image with it.
    const added = original.addImage({ data: png(4, 4), at: 'E5' });
    const copy = read.copySheet('Data');
    expect(copy.images).toEqual(original.images);
    expect(await copy.imageData(added)).toEqual(png(4, 4));
    // Removed from the original before it is written, it stays the copy's.
    original.removeImage(added);
    const bytes = await read.write();
    const back = await Workbook.read(bytes);
    const twin = back.sheet('Data (2)')!;
    expect(twin.images.map((i) => i.name)).toEqual([
      'Logo',
      'Picture 3',
      'Picture 4',
    ]);
    expect(await twin.imageData(added)).toEqual(png(4, 4));
    expect(await twin.imageData(2)).toEqual(png(10, 20));
    // A drawing of its own, leading to the same images.
    const pkg = await OpcPackage.open(bytes);
    const rels = await pkg.relationships('/xl/drawings/drawing2.xml');
    expect(rels.map((r) => r.target).sort()).toEqual([
      '../media/image1.png',
      '../media/image2.png',
      '../media/image3.png',
    ]);
    expect(
      (await pkg.relationships('/xl/worksheets/sheet2.xml')).map(
        (r) => r.target,
      ),
    ).toEqual(['../drawings/drawing2.xml']);
    // Its pictures are its own: removing them keeps the original's images.
    for (const { id } of twin.images) twin.removeImage(id);
    const again = await Workbook.read(await back.write());
    expect(again.sheet('Data (2)')!.images).toEqual([]);
    expect(await again.sheet('Data')!.imageData(2)).toEqual(png(10, 20));
    // And a copy of a copy copies on.
    const third = back.copySheet('Data');
    expect(third.images).toHaveLength(2);
  });

  it('leaves out an image not yet written once the original and the copy both drop it', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    const id = data.addImage({ data: png(2, 2), at: 'A1' });
    data.addImage({ data: png(3, 3), at: 'C1' });
    const copy = wb.copySheet('Data');
    data.removeImage(id);
    copy.removeImage(id);
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.has('/xl/media/image1.png')).toBe(false);
    expect(pkg.has('/xl/media/image2.png')).toBe(true);
    // Written once, then dropped by both, it goes too.
    const read = await Workbook.read(await wb.write());
    const [kept] = read.sheet('Data')!.images;
    read.sheet('Data')!.removeImage(kept!.id);
    read.sheet('Data (2)')!.removeImage(kept!.id);
    expect(
      (await OpcPackage.open(await read.write())).has('/xl/media/image2.png'),
    ).toBe(false);
  });

  it('says which image parts it holds, the ones not written yet too', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    const id = ws.addImage({ data: png(2, 2), at: 'A1' });
    const part = ws.imagePart(id)!;
    expect(wb.holdsPart(part)).toBe(true);
    expect(wb.partNames).not.toContain(part);
    expect(wb.holdsPart('/xl/media/nope.png')).toBe(false);
    await wb.write();
    expect(wb.holdsPart(part)).toBe(true);
  });

  it('gives the bytes of a part it holds, and nothing for one it does not', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    const image = png(2, 2);
    const id = ws.addImage({ data: image, at: 'A1' });
    const part = ws.imagePart(id)!;
    // Not written yet, so the package does not hold it: `holdsPart` says
    // the workbook is about to write it, which is a different question.
    expect(await wb.partData(part)).toBeUndefined();
    const read = await Workbook.read(await wb.write());
    expect(await read.partData(part)).toEqual(image);
    // Any part, not only a picture: the workbook hands over what the
    // package stores under that name.
    expect(await read.partData('/xl/workbook.xml')).toBeDefined();
    expect(await read.partData('/xl/media/nope.png')).toBeUndefined();
    // The bytes are the caller's own: writing over them leaves the part
    // as the package holds it.
    const bytes = (await read.partData(part))!;
    bytes[0] = 0;
    expect(await read.partData(part)).toEqual(image);
  });

  it('takes a new picture’s image, not one dropped before under the same name', async () => {
    for (const save of [true, false]) {
      const wb = new Workbook();
      const data = wb.addSheet('Data');
      const red = data.addImage({ data: png(2, 2), at: 'A1' });
      const copy = wb.copySheet('Data');
      data.removeImage(red);
      copy.removeImage(red);
      if (save) await wb.write();
      const blue = copy.addImage({ data: png(5, 5), at: 'B2' });
      expect(await copy.imageData(blue)).toEqual(png(5, 5));
      const back = await Workbook.read(await wb.write());
      const twin = back.sheet('Data (2)')!;
      const [only] = twin.images;
      expect(await twin.imageData(only!.id)).toEqual(png(5, 5));
      // And a copy of it takes the same.
      const again = wb.copySheet('Data (2)');
      const reread = await Workbook.read(await wb.write());
      expect(await reread.sheet(again.name)!.imageData(only!.id)).toEqual(
        png(5, 5),
      );
    }
  });

  it('copies form controls with the sheet, naming the copy as Excel does', async () => {
    const read = await Workbook.read(await (await withControl()).write());
    const copy = read.copySheet('Data');
    expect(copy.cell('D1').formula).toBe("'Data (2)'!A2+1");
    const out = await OpcPackage.open(await read.write());
    const rels = await out.relationships('/xl/worksheets/sheet2.xml');
    const target = (type: string) =>
      rels.find((r) => r.type === `${REL}${type}`)!.target;
    expect(target('ctrlProp')).toBe('../ctrlProps/ctrlProp2.xml');
    expect(target('vmlDrawing')).toBe('../drawings/vmlDrawing2.vml');
    expect(target('drawing')).toBe('../drawings/drawing2.xml');
    // The copy's control names its own shape, in a block of its own.
    const sheet = await out.readText('/xl/worksheets/sheet2.xml');
    expect(sheet).toContain('<control shapeId="2049" r:id="rIdC"');
    const vml = await out.readText('/xl/drawings/vmlDrawing2.vml');
    expect(vml).toContain('data="2"');
    expect(vml).toContain(
      '<v:shape id="_x0000_s2049" o:spid="_x0000_s2049" type="#_x0000_t201">',
    );
    expect(vml).toContain(`<x:FmlaLink>'Data (2)'!$C$3</x:FmlaLink>`);
    const drawing = await out.readText('/xl/drawings/drawing2.xml');
    expect(drawing).toContain('<xdr:cNvPr id="2049" name="Check Box 1"');
    expect(drawing).toContain('spid="_x0000_s2049"');
    // Properties of its own, naming the copy where they named the sheet.
    expect(await out.readText('/xl/ctrlProps/ctrlProp2.xml')).toContain(
      `fmlaLink="'Data (2)'!$C$3"`,
    );
    // The sheet it was copied from is untouched.
    expect(await out.readText('/xl/ctrlProps/ctrlProp1.xml')).toContain(
      'fmlaLink="Data!$C$3"',
    );
    expect(await out.readText('/xl/drawings/vmlDrawing1.vml')).toContain(
      'id="_x0000_s1025"',
    );
    // The copy holds form controls like the sheet it came from, so
    // structure edits on it are refused just the same.
    expect(() => copy.insertRows(1)).toThrow(
      /cannot insert rows on "Data \(2\)"/,
    );
    expect(copy.cell('A1').value).toEqual({ kind: 'number', value: 10 });
    // Copied again before it is written: parts of its own again.
    read.copySheet('Data (2)');
    const twice = await OpcPackage.open(await read.write());
    expect(await twice.readText('/xl/ctrlProps/ctrlProp3.xml')).toContain(
      `fmlaLink="'Data (3)'!$C$3"`,
    );
    expect(await twice.readText('/xl/drawings/vmlDrawing3.vml')).toContain(
      '<v:shape id="_x0000_s3073"',
    );
    expect(await twice.readText('/xl/worksheets/sheet3.xml')).toContain(
      '<control shapeId="3073"',
    );
  });

  it('copies a sheet holding both notes and form controls', async () => {
    const read = await Workbook.read(
      await (await withControl('Data!$C$3', (text) => text, true)).write(),
    );
    const copy = read.copySheet('Data');
    expect(copy.cell('A1').note?.text).toBe('Hello');
    const out = await OpcPackage.open(await read.write());
    const targets = (await out.relationships('/xl/worksheets/sheet2.xml')).map(
      (r) => r.target,
    );
    expect(targets).toContain('../comments2.xml');
    expect(targets).toContain('../drawings/vmlDrawing2.vml');
    // Note and control shapes take numbers of their own, in one block.
    const vml = await out.readText('/xl/drawings/vmlDrawing2.vml');
    expect(vml).toContain('<v:shape id="_x0000_s2049" type="#_x0000_t202">');
    expect(vml).toContain(
      '<v:shape id="_x0000_s2050" o:spid="_x0000_s2050" type="#_x0000_t201">',
    );
    expect(await out.readText('/xl/worksheets/sheet2.xml')).toContain(
      '<control shapeId="2050"',
    );
    expect(await out.readText('/xl/drawings/drawing2.xml')).toContain(
      'spid="_x0000_s2050"',
    );
  });

  it('refuses a form control it cannot carry, changing nothing', async () => {
    // Properties that are not the <formControlPr> xcelljs models.
    const odd = await Workbook.read(
      await (
        await withControl('$C$3', () => '<ax:ocx xmlns:ax="urn:ax"/>')
      ).write(),
    );
    expect(() => odd.copySheet('Data')).toThrow(/kind xcelljs does not model/);
    expect(odd.sheets).toHaveLength(1);
    // Properties relating to parts of their own.
    const pkg = await withControl();
    await pkg.setRelationships('/xl/ctrlProps/ctrlProp1.xml', [
      { id: 'rId1', type: `${REL}image`, target: '../media/image1.png' },
    ]);
    const related = await Workbook.read(await pkg.write());
    expect(() => related.copySheet('Data')).toThrow(
      /form control part of it relates to other parts/,
    );
    // A control naming a shape its VML drawing has not got: nothing is
    // added, and the workbook writes as it was.
    const lost = await withControl();
    lost.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        (await lost.readText('/xl/worksheets/sheet1.xml')).replace(
          'shapeId="1025"',
          'shapeId="1031"',
        ),
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const stray = await Workbook.read(await lost.write());
    expect(() => stray.copySheet('Data')).toThrow(
      /its VML drawing has not got/,
    );
    expect(stray.sheets).toHaveLength(1);
    const after = await OpcPackage.open(await stray.write());
    expect(after.has('/xl/ctrlProps/ctrlProp2.xml')).toBe(false);
    expect(after.has('/xl/drawings/vmlDrawing2.vml')).toBe(false);
    // The shape-id block the refused copy claimed is given back: the next
    // drawing of the workbook takes it.
    stray.addSheet('Notes').cell('A1').note = 'Hello';
    const next = await OpcPackage.open(await stray.write());
    expect(await next.readText('/xl/drawings/vmlDrawing2.vml')).toContain(
      '<o:idmap v:ext="edit" data="2"/>',
    );
    // A control whose part is missing stays as it is, missing for the copy
    // too, as printer settings do.
    const gone = await withControl();
    await gone.setRelationships('/xl/worksheets/sheet1.xml', [
      ...(await gone.relationships('/xl/worksheets/sheet1.xml')),
      { id: 'rIdX', type: `${REL}ctrlProp`, target: '../ctrlProps/none.xml' },
    ]);
    const without = await Workbook.read(await gone.write());
    without.copySheet('Data');
    const copied = await OpcPackage.open(await without.write());
    expect(
      (await copied.relationships('/xl/worksheets/sheet2.xml'))
        .filter((r) => r.type === `${REL}ctrlProp`)
        .map((r) => r.target),
    ).toEqual(['../ctrlProps/ctrlProp2.xml', '../ctrlProps/none.xml']);
  });

  it('copies charts with the sheet, naming the copy as Excel does', async () => {
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const STYLE =
      'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
    const COLORS =
      'http://schemas.microsoft.com/office/2011/relationships/chartColorStyle';
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    for (let r = 1; r <= 3; r++) data.cell(r, 1).value = r * 10;
    data.cell('D1').formula = 'Data!A2+1';
    // A picture puts a drawing there; the chart goes in beside it.
    data.addImage({ data: png(1, 1), at: 'A1' });
    const pkg = await OpcPackage.open(await wb.write());
    const chart = '/xl/charts/chart1.xml';
    const style = '/xl/charts/style1.xml';
    pkg.setPart(
      chart,
      utf8Encode(
        `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser>` +
          '<c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>' +
          '<c:val><c:numRef><c:f>Data!$A$1:$A$3</c:f></c:numRef></c:val>' +
          '</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    pkg.setPart(
      style,
      utf8Encode('<cs:chartStyle xmlns:cs="urn:cs"/>'),
      'application/xml',
    );
    // A part named without a number or an extension copies the same way.
    pkg.setPart(
      '/xl/charts/colors',
      utf8Encode('<cc:colors xmlns:cc="urn:cc"/>'),
      'application/xml',
    );
    await pkg.setRelationships(chart, [
      { id: 'rId1', type: STYLE, target: 'style1.xml' },
      { id: 'rId2', type: COLORS, target: 'colors' },
    ]);
    // A second chart, with no parts of its own, and given a content type
    // that is not the one charts are written with: it is copied with the
    // sheet all the same, but a structure edit leaves it alone, as it
    // leaves the other parts whose kind xcelljs cannot tell.
    pkg.setPart(
      '/xl/charts/chart9.xml',
      utf8Encode(
        `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser>` +
          '<c:val><c:numRef><c:f>Data!$A$1</c:f></c:numRef></c:val>' +
          '</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
      ),
      'application/xml',
    );
    const drawing = '/xl/drawings/drawing1.xml';
    await pkg.setRelationships(drawing, [
      ...(await pkg.relationships(drawing)),
      { id: 'rIdC', type: `${REL}chart`, target: '../charts/chart1.xml' },
      { id: 'rIdP', type: `${REL}chart`, target: '../charts/chart9.xml' },
    ]);
    pkg.setPart(
      drawing,
      utf8Encode(
        (await pkg.readText(drawing)).replace(
          '</xdr:wsDr>',
          '<xdr:twoCellAnchor><xdr:from><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff>' +
            '<xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
            '<xdr:to><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>18</xdr:row>' +
            '<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr>' +
            '<xdr:cNvPr id="3" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
            `<a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">` +
            `<a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rIdC"/></a:graphicData></a:graphic>` +
            '</xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
        ),
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const read = await Workbook.read(await pkg.write());
    const copy = read.copySheet('Data');
    expect(copy.cell('D1').formula).toBe("'Data (2)'!A2+1");
    const out = await OpcPackage.open(await read.write());
    // The copy's drawing leads to a chart of its own, pointing at the copy.
    const rels = await out.relationships('/xl/drawings/drawing2.xml');
    expect(rels.map((r) => r.target).sort()).toEqual([
      '../charts/chart2.xml',
      '../charts/chart3.xml',
      '../media/image1.png',
    ]);
    const copied = await out.readText('/xl/charts/chart2.xml');
    expect(copied).toContain("<c:f>'Data (2)'!$B$1</c:f>");
    expect(copied).toContain("<c:f>'Data (2)'!$A$1:$A$3</c:f>");
    // The original is untouched, and the style part is the copy's own.
    expect(await out.readText(chart)).toContain('<c:f>Data!$A$1:$A$3</c:f>');
    expect(
      (await out.relationships('/xl/charts/chart2.xml')).map((r) => r.target),
    ).toEqual(['style2.xml', 'colors1']);
    expect(await out.readText('/xl/charts/colors1')).toBe(
      '<cc:colors xmlns:cc="urn:cc"/>',
    );
    // The chart with no parts of its own needs no relationships.
    expect(await out.relationships('/xl/charts/chart3.xml')).toEqual([]);
    expect(await out.readText('/xl/charts/chart3.xml')).toContain(
      "<c:f>'Data (2)'!$A$1</c:f>",
    );
    expect(await out.readText('/xl/charts/style2.xml')).toBe(
      '<cs:chartStyle xmlns:cs="urn:cs"/>',
    );
    // The copy's chart is looked at like one read from the file: an edit
    // of the cells it reads moves its references too, written once.
    copy.insertRows(1);
    expect(copy.cell('A2').value).toEqual({ kind: 'number', value: 10 });
    const moved = await OpcPackage.open(await read.write());
    expect(await moved.readText('/xl/charts/chart2.xml')).toContain(
      "<c:f>'Data (2)'!$A$2:$A$4</c:f>",
    );
    expect(await moved.readText(chart)).toContain('<c:f>Data!$A$1:$A$3</c:f>');
    // Copied again before it is written, and after: parts of its own.
    read.copySheet('Data (2)');
    const twice = await OpcPackage.open(await read.write());
    const charts = (await twice.relationships('/xl/drawings/drawing3.xml'))
      .map((r) => r.target)
      .filter((target) => target.includes('/chart'));
    expect(charts).toHaveLength(2);
    expect(
      (
        await Promise.all(
          charts.map((target) =>
            twice.readText(`/xl/charts/${target.split('/').pop()!}`),
          ),
        )
      ).join(''),
      // The copy of the copy reads it where the insert left it, not where
      // the chart read it when the file was opened.
    ).toContain("<c:f>'Data (3)'!$A$2:$A$4</c:f>");
    const back = await Workbook.read(await out.write());
    back.copySheet('Data (2)');
    const again = await OpcPackage.open(await back.write());
    const third = (await again.relationships('/xl/drawings/drawing3.xml'))
      .map((r) => r.target)
      .filter((target) => target.includes('/chart'));
    const texts = await Promise.all(
      third.map((target) =>
        again.readText(`/xl/charts/${target.split('/').pop()!}`),
      ),
    );
    expect(texts.join('')).toContain("<c:f>'Data (3)'!$A$1:$A$3</c:f>");
    expect(again.has('/xl/charts/style3.xml')).toBe(true);
    // A chart read from the file moves with an edit of its own sheet, and
    // a copy made after reads it where the edit left it.
    back.sheets[0]!.insertRows(1);
    back.copySheet('Data');
    const edited = await OpcPackage.open(await back.write());
    const all = (
      await Promise.all(
        edited.partNames
          .filter((part) => part.startsWith('/xl/charts/chart'))
          .map((part) => edited.readText(part)),
      )
    ).join('');
    expect(all).toContain('<c:f>Data!$A$2:$A$4</c:f>');
    expect(all).toContain("<c:f>'Data (4)'!$A$2:$A$4</c:f>");
  });

  it('refuses a chart it cannot rewrite before the copy is there', async () => {
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.cell('A1').value = 1;
    data.addImage({ data: png(1, 1), at: 'A1' });
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/charts/chart1.xml',
      utf8Encode(
        `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:ser>` +
          '<c:val><c:numRef><c:f>Data!$A$1<c:keep xmlns:c="urn:k"/></c:f></c:numRef></c:val>' +
          '</c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>',
      ),
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
    );
    const drawing = '/xl/drawings/drawing1.xml';
    await pkg.setRelationships(drawing, [
      ...(await pkg.relationships(drawing)),
      { id: 'rIdC', type: `${REL}chart`, target: '../charts/chart1.xml' },
    ]);
    const read = await Workbook.read(await pkg.write());
    expect(() => read.copySheet('Data')).toThrow(
      /chart reference of it holds elements/,
    );
    // Nothing changed: no sheet, and the file as it was.
    expect(read.sheets.map((s) => s.name)).toEqual(['Data']);
    const out = await OpcPackage.open(await read.write());
    expect(out.has('/xl/charts/chart2.xml')).toBe(false);
    expect(out.has('/xl/worksheets/sheet2.xml')).toBe(false);
  });

  it('refuses pictures it cannot copy, charts included', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').addImage({ data: png(1, 1), at: 'A1' });
    const pkg = await OpcPackage.open(await wb.write());
    const drawing = '/xl/drawings/drawing1.xml';
    await pkg.setRelationships(drawing, [
      ...(await pkg.relationships(drawing)),
      { id: 'rId9', type: `${REL}chart`, target: '../charts/chart1.xml' },
    ]);
    const charted = await Workbook.read(await pkg.write());
    expect(() => charted.copySheet('Data')).toThrow(
      /its pictures cannot be copied: a chart part of its drawing cannot be read/,
    );
    expect(charted.sheets).toHaveLength(1);
  });

  it('refuses a sheet relating to other parts, a note without its drawing included', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').hyperlink = 'https://example.com';
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/comments1.xml',
      utf8Encode(
        `<comments xmlns="${NS_MAIN}"><authors><author>a</author></authors><commentList><comment ref="B1" authorId="0"><text><t>n</t></text></comment></commentList></comments>`,
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
    );
    const sheetRels = '/xl/worksheets/sheet1.xml';
    const rels = await pkg.relationships(sheetRels);
    await pkg.setRelationships(sheetRels, [
      ...rels,
      { id: 'rId9', type: `${REL}comments`, target: '../comments1.xml' },
    ]);
    const read = await Workbook.read(await pkg.write());
    expect(() => read.copySheet('Data')).toThrow(
      /its notes cannot be copied: its notes have no VML drawing/,
    );
    await pkg.setRelationships(sheetRels, [
      ...rels,
      {
        id: 'rId9',
        type: `${REL}control`,
        target: '../ctrlProps/ctrlProp1.xml',
      },
    ]);
    const controls = await Workbook.read(await pkg.write());
    expect(() => controls.copySheet('Data')).toThrow(/relates to other parts/);
  });

  it('gives a copy printer settings of its own', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').value = 1;
    wb.addSheet('Other');
    const pkg = await OpcPackage.open(await wb.write());
    const bin = '/xl/printerSettings/printerSettings1.bin';
    pkg.setPart(
      bin,
      new Uint8Array([1, 2, 3]),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings',
    );
    const sheetPart = '/xl/worksheets/sheet1.xml';
    pkg.setPart(
      sheetPart,
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read(sheetPart))
          .replace('<pageMargins', `<pageSetup r:id="rId4"/><pageMargins`)
          .replace('<pageSetup', '<pageSetup paperSize="9"'),
      ),
    );
    await pkg.setRelationships(sheetPart, [
      ...(await pkg.relationships(sheetPart)),
      {
        id: 'rId4',
        type: `${REL}printerSettings`,
        target: '../printerSettings/printerSettings1.bin',
      },
    ]);
    const read = await Workbook.read(await pkg.write());
    read.copySheet('Data');
    const out = await OpcPackage.open(await read.write());
    const copyRels = await out.relationships('/xl/worksheets/sheet3.xml');
    expect(copyRels).toEqual([
      {
        id: 'rId4',
        type: `${REL}printerSettings`,
        target: '../printerSettings/printerSettings2.bin',
      },
    ]);
    // Its own part, the same bytes; the original keeps its own.
    expect(await out.read('/xl/printerSettings/printerSettings2.bin')).toEqual(
      new Uint8Array([1, 2, 3]),
    );
    expect(await out.read(bin)).toEqual(new Uint8Array([1, 2, 3]));
    expect(await out.readText('/xl/worksheets/sheet3.xml')).toContain(
      '<pageSetup paperSize="9" r:id="rId4"/>',
    );
    // Copied again before it is written, each copy gets a part of its own.
    const twice = await Workbook.read(await pkg.write());
    twice.copySheet('Data');
    twice.copySheet('Data (2)');
    const both = await OpcPackage.open(await twice.write());
    const settingsOf = async (sheet: string) =>
      (await both.relationships(sheet)).map((r) => r.target);
    expect(await settingsOf('/xl/worksheets/sheet3.xml')).toEqual([
      '../printerSettings/printerSettings2.bin',
    ]);
    expect(await settingsOf('/xl/worksheets/sheet4.xml')).toEqual([
      '../printerSettings/printerSettings3.bin',
    ]);
    expect(await both.read('/xl/printerSettings/printerSettings3.bin')).toEqual(
      new Uint8Array([1, 2, 3]),
    );
    // A relationship leading nowhere is carried as it is.
    pkg.setPart(
      sheetPart,
      utf8Encode(
        (await pkg.readText(sheetPart)).replace(' r:id="rId4"', ' r:id="rId5"'),
      ),
    );
    await pkg.setRelationships(sheetPart, [
      ...(await pkg.relationships(sheetPart)).filter((r) => r.id !== 'rId4'),
      {
        id: 'rId5',
        type: `${REL}printerSettings`,
        target: '../printerSettings/gone.bin',
      },
    ]);
    const missing = await Workbook.read(await pkg.write());
    missing.copySheet('Data');
    const second = await OpcPackage.open(await missing.write());
    expect(
      (await second.relationships('/xl/worksheets/sheet3.xml')).map(
        (r) => r.target,
      ),
    ).toEqual(['../printerSettings/gone.bin']);
  });

  it('refuses notes whose parts relate to others, as a picture filling a box', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').note = 'n';
    const pkg = await OpcPackage.open(await wb.write());
    const vml = '/xl/drawings/vmlDrawing1.vml';
    const image = {
      id: 'rId1',
      type: `${REL}image`,
      target: '../media/image1.png',
    };
    await pkg.setRelationships(vml, [image]);
    const plain = await Workbook.read(await pkg.write());
    expect(() => plain.copySheet('Data')).toThrow(
      /its notes cannot be copied: its notes relate to other parts \(pictures in note boxes\)/,
    );
    pkg.setPart(
      vml,
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read(vml))
          .replace(
            '<v:fill color2="#ffffe1"/>',
            '<v:fill o:relid="rId1" type="frame"/>',
          ),
      ),
    );
    const filled = await Workbook.read(await pkg.write());
    expect(() => filled.copySheet('Data')).toThrow(
      /its VML drawing relates to other parts \(pictures in note boxes\)/,
    );
    expect(filled.sheets).toHaveLength(1);
  });

  it('refuses what it cannot copy yet, changing nothing', async () => {
    const wb = new Workbook();
    const data = wb.addSheet('Data');
    data.cell('A1').note = 'n';
    data.cell('B1').note = 'n';
    const vml = '/xl/drawings/vmlDrawing1.vml';
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      vml,
      utf8Encode(
        new TextDecoder()
          .decode(await pkg.read(vml))
          .replace('<x:Column>1</x:Column>', '<x:Column>0</x:Column>'),
      ),
    );
    const twice = await Workbook.read(await pkg.write());
    expect(() => twice.copySheet('Data')).toThrow(
      /cannot copy sheet "Data": its notes cannot be copied: its VML drawing holds several note shapes for one cell/,
    );
    expect(twice.sheets).toHaveLength(1);
    const spans = new Workbook();
    spans.addSheet('Data').cell('A1').formula = 'SUM(Data:Other!A1)';
    spans.addSheet('Other');
    expect(() => spans.copySheet('Data')).toThrow(
      /a reference spans sheets from or to "Data"/,
    );
    expect(spans.sheets).toHaveLength(2);
    expect(() => spans.copySheet('Nope')).toThrow(/no sheet named "Nope"/);
    expect(() => spans.copySheet('Other', 'data')).toThrow(
      /cannot copy sheet "Other": a sheet named "data" already exists/,
    );
    expect(() => spans.copySheet('Other', 'a/b')).toThrow(/contains one of/);
    // What the sheet's text holds: value metadata.
    const meta = new Workbook();
    meta.addSheet('Data').cell('A1').value = 1;
    const metaPkg = await OpcPackage.open(await meta.write());
    const sheetPart = '/xl/worksheets/sheet1.xml';
    metaPkg.setPart(
      sheetPart,
      utf8Encode(
        new TextDecoder()
          .decode(await metaPkg.read(sheetPart))
          .replace('<c r="A1"', '<c r="A1" vm="1"'),
      ),
    );
    const metaBack = await Workbook.read(await metaPkg.write());
    // The copy names the same metadata record, which the workbook holds.
    metaBack.copySheet('Data');
    const copied = await OpcPackage.open(await metaBack.write());
    expect(
      new TextDecoder().decode(await copied.read('/xl/worksheets/sheet2.xml')),
    ).toContain('vm="1"');
    // A formula's result may be another one on another sheet (SHEET()).
    metaPkg.setPart(
      sheetPart,
      utf8Encode(
        new TextDecoder()
          .decode(await metaPkg.read(sheetPart))
          .replace('<c r="A1" vm="1">', '<c r="A1" vm="1"><f>SHEET()</f>'),
      ),
    );
    const computed = await Workbook.read(await metaPkg.write());
    expect(() => computed.copySheet('Data')).toThrow(
      /cell A1 holds a formula's result with metadata \(vm\)/,
    );
    expect(computed.sheets).toHaveLength(1);

    // What the sheet's text holds: extensions naming the sheet.
    metaPkg.setPart(
      sheetPart,
      utf8Encode(
        new TextDecoder()
          .decode(await metaPkg.read(sheetPart))
          .replace(
            '</worksheet>',
            '<extLst><ext xmlns:y="urn:y"><y:f>Data!A1</y:f></ext></extLst></worksheet>',
          ),
      ),
    );
    const named = await Workbook.read(await metaPkg.write());
    expect(() => named.copySheet('Data')).toThrow(
      /extensions \(extLst\) name the sheet/,
    );

    const charts = await withChartsheet();
    expect(() => charts.copySheet('Chart')).toThrow(
      /only worksheets can be copied/,
    );
  });
});

describe('CSV', () => {
  it('reads a CSV into one sheet', () => {
    const wb = Workbook.readCsv('이름,값\r\n한글,10\r\n,\r\n');
    const ws = wb.sheets[0]!;
    expect(ws.name).toBe('Sheet1');
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: '이름' });
    expect(ws.cell('B2').value).toEqual({ kind: 'number', value: 10 });
    expect(ws.cell('A3').value).toEqual({ kind: 'empty' });
    expect(ws.dimension).toBe('A1:B2');
  });

  it('takes the sheet name and the bytes', () => {
    const wb = Workbook.readCsv(utf8Encode('a\n'), { sheetName: 'Data' });
    expect(wb.sheets[0]!.name).toBe('Data');
  });

  it('never makes a formula out of a field', () => {
    // Excel 16.115 calculated a CSV field of `=1+1` (2026-11-25).
    const ws = Workbook.readCsv('=1+1\n').sheets[0]!;
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: '=1+1' });
  });

  it('refuses a quote not closed properly', () => {
    expect(() => Workbook.readCsv('n\n"B,b\nC,c')).toThrow(
      'the quote that opens row 2, field 1 of the CSV is never closed',
    );
    expect(() => Workbook.readCsv('n\n"B,b\n"C",c')).toThrow(
      'the quote that opens row 2, field 1 of the CSV closes before "C"',
    );
  });

  it('refuses a field Excel could not hold', () => {
    // Excel 16.115 cut a 40,000-character field down to 32,759 characters
    // and spilled the rest into the next row (2026-11-25); xcelljs says so
    // instead of writing a workbook that would be cut.
    expect(() => Workbook.readCsv(`${'x'.repeat(40_000)}\n`)).toThrow(
      /text is 40000 characters; Excel allows 32767/,
    );
  });

  it('writes a sheet back out as CSV', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 'a,b';
    ws.cell('B1').value = 1.5;
    ws.cell('B2').value = true;
    expect(ws.toCsvText()).toBe('"a,b",1.5\r\n,TRUE\r\n');
    expect(ws.toCsv({ bom: false })).toEqual(
      utf8Encode('"a,b",1.5\r\n,TRUE\r\n'),
    );
    // An empty sheet writes nothing.
    expect(wb.addSheet('Empty').toCsvText()).toBe('');
  });

  it('writes a formula as its cached result', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 2;
    ws.cell('A2').formula = 'A1*2';
    expect(ws.toCsvText()).toBe('2\r\n\r\n');
    const back = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(back.toCsvText()).toBe('2\r\n\r\n');
  });

  it('round-trips a CSV through a workbook', () => {
    const text = 'a,"b,c",1.5\r\n007,"say ""hi""",\r\n';
    const ws = Workbook.readCsv(text).sheets[0]!;
    expect(ws.toCsvText()).toBe(text);
  });

  it('keeps a field on the row and column it was read from', () => {
    // Writing starts at A1, not at the corner of the used range, so empty
    // leading columns and rows are still there on the way out.
    for (const text of [',a\r\n,b\r\n', '\r\n\r\na\r\n', ',,\r\n,,x\r\n'])
      expect(Workbook.readCsv(text).sheets[0]!.toCsvText()).toBe(text);
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('B2').value = 'x';
    expect(ws.toCsvText()).toBe(',\r\n,x\r\n');
  });

  it('writes UTF-16 tab-separated, the only way Excel reads it', () => {
    // Excel 16.115 read a comma-separated UTF-16LE CSV as one field a line
    // and the tab-separated one as columns (2026-11-25).
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 'a';
    ws.cell('B1').value = 'b';
    const bytes = ws.toCsv({ encoding: 'utf-16le' });
    expect(Workbook.readCsv(bytes).sheets[0]!.toCsvText()).toBe('a,b\r\n');
    // A delimiter of its own still wins, both ways.
    const commas = ws.toCsv({ encoding: 'utf-16le', delimiter: ',' });
    expect(
      Workbook.readCsv(commas, { delimiter: ',' }).sheets[0]!.toCsvText(),
    ).toBe('a,b\r\n');
  });

  it('keeps a first row that reads like a sep= line', () => {
    const text = '"sep=;"\r\ndata\r\n';
    const ws = Workbook.readCsv(text).sheets[0]!;
    expect(ws.cell('A1').value).toEqual({ kind: 'string', value: 'sep=;' });
    // Without the quotes it would set the delimiter on the way back in.
    expect(ws.toCsvText()).toBe(text);
    expect(
      Workbook.readCsv(ws.toCsvText()).sheets[0]!.cell('A2').value,
    ).toEqual({ kind: 'string', value: 'data' });
    // Anywhere but the first row it is a field like any other.
    const second = Workbook.readCsv('a\r\n"sep=;"\r\n').sheets[0]!;
    expect(second.toCsvText()).toBe('a\r\nsep=;\r\n');
  });

  it('does not keep empty fields past the last value', () => {
    // A sheet has no empty cell to hold them with, so this is where the
    // round trip stops: `header,,` is a sheet of one cell.
    expect(Workbook.readCsv('header,,\r\n,,\r\n').sheets[0]!.toCsvText()).toBe(
      'header\r\n',
    );
  });

  it('guards a text field, never a number', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = '=1+1';
    ws.cell('B1').value = -3;
    expect(ws.toCsvText({ escapeFormulas: true })).toBe("'=1+1,-3\r\n");
    expect(ws.toCsvText()).toBe('=1+1,-3\r\n');
  });
});

describe('the windows a workbook opens in', () => {
  /** `xl/workbook.xml` of a written workbook. */
  const workbookXml = async (bytes: Uint8Array) => {
    const pkg = await OpcPackage.open(bytes);
    return new TextDecoder().decode(await pkg.read('/xl/workbook.xml'));
  };

  it('says what the file says, and changes one window where it stands', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    expect(wb.views).toEqual([
      expect.objectContaining({ x: 240, y: 15, width: 16095, height: 9660 }),
    ]);
    // Giving back what was read changes nothing at all.
    const held = wb.views;
    wb.views = held;
    expect(await workbookXml(await wb.write())).toContain(
      '<workbookView xWindow="240" yWindow="15" windowWidth="16095" windowHeight="9660"/>',
    );
    wb.views = [{ ...wb.views[0]!, activeTab: 1, tabRatio: 750 }];
    expect(await workbookXml(await wb.write())).toContain(
      '<workbookView xWindow="240" yWindow="15" windowWidth="16095" ' +
        'windowHeight="9660" tabRatio="750" activeTab="1"/>',
    );
  });

  it('takes the windows off and puts one back', async () => {
    const wb = new Workbook();
    wb.addSheet('A');
    wb.views = [];
    expect(wb.views).toEqual([]);
    const bare = await workbookXml(await wb.write());
    expect(bare).not.toContain('bookViews');
    const back = await Workbook.read(await wb.write());
    expect(back.views).toEqual([]);
    back.views = [{ activeTab: 0, tabRatio: 800 }];
    expect(await workbookXml(await back.write())).toContain(
      '<bookViews><workbookView tabRatio="800" activeTab="0"/></bookViews>',
    );
  });

  it('refuses a window that is not a window, or says what no window may', () => {
    const wb = new Workbook();
    wb.addSheet('A');
    expect(() => (wb.views = 'wide' as never)).toThrow(/must be an array/);
    expect(() => (wb.views = [null as never])).toThrow(
      /a workbook view must be an object: view 0/,
    );
    expect(() => (wb.views = [{ x: 1.5 }])).toThrow(/x must be an integer/);
    expect(() => (wb.views = [{ width: -1 }])).toThrow(
      /width must be an integer from 0 to 4294967295/,
    );
    expect(() => (wb.views = [{ y: '12' as never }])).toThrow(
      /y must be an integer/,
    );
    expect(() => (wb.views = [{ minimized: 'yes' as never }])).toThrow(
      /minimized must be true or false/,
    );
    expect(() => (wb.views = [{ visibility: 'gone' as never }])).toThrow(
      /visibility must be 'visible', 'hidden' or 'veryHidden'/,
    );
    // Nothing of a turned-down list reaches the workbook.
    expect(wb.views).toEqual([
      expect.objectContaining({ x: 0, y: 0, width: 16384, height: 8192 }),
    ]);
  });

  it('lets through what the file itself says', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const held = wb.views[0]!;
    // A file may say what xcelljs would not write itself; reading it,
    // changing one thing and giving it back is not refused for that.
    const document = wb.document;
    document.workbook.setViews([{ ...held, tabRatio: 1.5 }]);
    expect(
      () => (wb.views = [{ ...wb.views[0]!, activeTab: 0 }]),
    ).not.toThrow();
  });

  it('refuses a window picking a tab that is not there', async () => {
    const wb = new Workbook();
    wb.addSheet('A');
    wb.views = [{ activeTab: 1 }];
    await expect(wb.write()).rejects.toThrow(WriteError);
  });
});

describe('windows and the sheet views that name them', () => {
  /** A file whose second sheet has a view of a second window. */
  const twoWindows = async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    wb.views = [
      { ...wb.views[0]! },
      { x: 300, y: 100, width: 8000, height: 6000 },
    ];
    const sheet = wb.sheets[1]!;
    sheet.views = [{ workbookView: 0 }, { workbookView: 1, selected: true }];
    return Workbook.read(await wb.write());
  };

  it('refuses to take away a window a sheet view is of', async () => {
    const wb = await twoWindows();
    expect(wb.views).toHaveLength(2);
    expect(() => (wb.views = [{ ...wb.views[0]! }])).toThrow(
      /cannot open in 1 window: view 1 of Notes is of window 1/,
    );
    // The windows are left as they were, and both may still be said.
    expect(wb.views).toHaveLength(2);
    wb.views = [{ ...wb.views[0]!, tabRatio: 700 }, { ...wb.views[1]! }];
    expect((await Workbook.read(await wb.write())).views[0]!.tabRatio).toBe(
      700,
    );
  });

  it('says how many windows are left when more than one is', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    wb.views = [{ ...wb.views[0]! }, { x: 1 }, { x: 2 }];
    wb.sheets[0]!.views = [{ workbookView: 0 }, { workbookView: 2 }];
    const back = await Workbook.read(await wb.write());
    expect(() => (back.views = [{ x: 0 }, { x: 1 }])).toThrow(
      /cannot open in 2 windows: view 1 of Report is of window 2/,
    );
  });

  it('counts the windows it has been told to open in', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    wb.views = [{ ...wb.views[0]! }, { x: 1 }];
    // The second window is there to be named before it is written.
    expect(() => (wb.sheets[0]!.views = [{ workbookView: 1 }])).not.toThrow();
  });
});

describe('the names a workbook gives formulas', () => {
  it('gives a name a formula and takes it back out', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').value = 1;
    expect(wb.names).toEqual([]);
    wb.setName('rate', '=0.07');
    wb.setName('block', "'Data'!$A$1:$B$2", { sheet: 'Data', hidden: true });
    expect(wb.names).toEqual([
      // The `=` Excel's box shows is not in the file.
      { name: 'rate', formula: '0.07', sheet: undefined, hidden: false },
      {
        name: 'block',
        formula: "'Data'!$A$1:$B$2",
        sheet: 'Data',
        hidden: true,
      },
    ]);
    const back = await Workbook.read(await wb.write());
    expect(back.names).toEqual(wb.names);
    back.removeName('rate');
    expect(back.names.map((held) => held.name)).toEqual(['block']);
    // Taking out a name that is not there changes nothing at all.
    const quiet = await Workbook.read(await back.write());
    quiet.removeName('nothing');
    // The name of a sheet is not the workbook's name of the same word.
    quiet.removeName('block');
    expect(quiet.names).toHaveLength(1);
    quiet.removeName('block', 'Data');
    quiet.removeName('block', 'Data');
    expect(quiet.names).toEqual([]);
  });

  it('refuses a name Excel would not take', () => {
    const wb = new Workbook();
    wb.addSheet('Data');
    expect(() => wb.setName('2cool', 'Data!$A$1')).toThrow(
      /a defined name "2cool" must start with a letter/,
    );
    expect(() => wb.setName('A1', 'Data!$A$1')).toThrow(
      /reads as a cell reference/,
    );
    expect(() => wb.setName('_xlnm.Print_Area', 'Data!$A$1')).toThrow(
      /reserved for Excel's built-in names/,
    );
    expect(() => wb.setName('n', 'Data!$A$1', { sheet: 'Nope' })).toThrow(
      /no sheet named "Nope"/,
    );
    expect(() => wb.setName('n', '   ')).toThrow(/needs a formula/);
    expect(() => wb.setName('n', 'SUM(Data!$A$1')).toThrow(
      /unclosed parenthesis/,
    );
    expect(() => wb.setName('n', 1 as never)).toThrow(TypeError);
    expect(() => wb.removeName(1 as never)).toThrow(TypeError);
    expect(() => wb.setName('n', 'Data!\u0000')).toThrow(/U\+0000/);
    // Tables and names share one namespace in formulas.
    wb.sheets[0]!.cell('A1').value = 'a';
    wb.sheets[0]!.addTable({ name: 'Sales', ref: 'A1:A2' });
    expect(() => wb.setName('sales', 'Data!$A$1')).toThrow(/is a table's name/);
    expect(wb.names).toEqual([]);
  });

  it('counts a name set a moment ago as one the workbook holds', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 'a';
    ws.cell('A2').value = 1;
    wb.setName('SalesTable', 'Data!$A$1');
    // Tables and names share one namespace, whichever came first.
    expect(() => ws.addTable({ name: 'SalesTable', ref: 'A1:A2' })).toThrow(
      /is taken by another table or a defined name/,
    );
    expect(() => wb.setName('SalesTable', 'Data!$A$2')).not.toThrow();
  });

  it('frees a name for a table once it is taken out', async () => {
    const made = new Workbook();
    made.addSheet('Data').cell('A1').value = 'a';
    made.sheets[0]!.cell('A2').value = 1;
    made.setName('rate', 'Data!$A$1');
    const wb = await Workbook.read(await made.write());
    const ws = wb.sheets[0]!;
    // Changed, it is still the workbook's name and still in the way.
    wb.setName('rate', 'Data!$A$2');
    expect(() => ws.addTable({ name: 'rate', ref: 'A1:A2' })).toThrow(
      /is taken by another table or a defined name/,
    );
    // Taken out, the name is free, and the table may have it.
    wb.removeName('rate');
    expect(() => ws.addTable({ name: 'rate', ref: 'A1:A2' })).not.toThrow();
  });

  it('will not take a table a name set a moment ago refers to', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 'a';
    ws.cell('A2').value = 1;
    ws.addTable({ name: 'Sales', ref: 'A1:A2' });
    wb.setName('uses', 'SUM(Sales[a])');
    expect(() => ws.removeTable('Sales')).toThrow(/defined name "uses"/);
  });

  it('copies a name set a moment ago along with its sheet', async () => {
    const wb = new Workbook();
    wb.addSheet('Data').cell('A1').value = 1;
    wb.setName('local', 'Data!$A$1', { sheet: 'Data' });
    wb.copySheet('Data');
    const back = await Workbook.read(await wb.write());
    expect(back.names).toEqual([
      { name: 'local', formula: 'Data!$A$1', sheet: 'Data', hidden: false },
      {
        name: 'local',
        formula: "'Data (2)'!$A$1",
        sheet: 'Data (2)',
        hidden: false,
      },
    ]);
  });

  it('leaves a name hidden when only its formula is set again', async () => {
    const wb = new Workbook();
    wb.addSheet('Data');
    wb.setName('Flag', 'Data!$A$1', { hidden: true });
    wb.setName('Flag', 'Data!$A$2');
    expect(wb.names[0]!.hidden).toBe(true);
    const back = await Workbook.read(await wb.write());
    expect(back.names).toEqual([
      { name: 'Flag', formula: 'Data!$A$2', sheet: undefined, hidden: true },
    ]);
    // And saying so turns it off.
    back.setName('Flag', 'Data!$A$3', { hidden: false });
    expect((await Workbook.read(await back.write())).names[0]!.hidden).toBe(
      false,
    );
  });

  it('moves a name’s formula with the rows it names', async () => {
    const written = async (build: (wb: Workbook) => void) => {
      const wb = new Workbook();
      wb.addSheet('Data').cell('A3').value = 1;
      build(wb);
      return (await Workbook.read(await wb.write())).names;
    };
    // Set first, then move the rows under it.
    expect(
      await written((wb) => {
        wb.setName('below', 'Data!$A$3');
        wb.sheet('Data')!.insertRows(1, 1);
      }),
    ).toEqual([
      { name: 'below', formula: 'Data!$A$4', sheet: undefined, hidden: false },
    ]);
    // And the other way round, where the name is set after the move.
    expect(
      await written((wb) => {
        wb.sheet('Data')!.insertRows(1, 1);
        wb.setName('below', 'Data!$A$4');
      }),
    ).toEqual([
      { name: 'below', formula: 'Data!$A$4', sheet: undefined, hidden: false },
    ]);
    // A name the file already holds moves too, and setting it in the
    // same write says the last word.
    const held = new Workbook();
    held.addSheet('Data').cell('A3').value = 1;
    held.setName('below', 'Data!$A$3');
    const back = await Workbook.read(await held.write());
    back.sheet('Data')!.insertRows(1, 1);
    back.setName('below', 'Data!$B$9');
    expect((await Workbook.read(await back.write())).names[0]!.formula).toBe(
      'Data!$B$9',
    );
  });
});

describe('how many cells a workbook may hold', () => {
  const file = async () => {
    const wb = new Workbook();
    for (const name of ['One', 'Two']) {
      const sheet = wb.addSheet(name);
      sheet.cell('A1').value = 1;
      sheet.cell('B1').value = 2;
      // A row with nothing in it is held as well.
      sheet.row(3).height = 20;
    }
    return wb.write();
  };

  it('counts the sheets together, and an empty row as one', async () => {
    const bytes = await file();
    const wb = await Workbook.read(bytes, { limits: { maxCells: 6 } });
    expect(wb.sheets).toHaveLength(2);
    for (const maxCells of [5, 0, Number.NaN])
      await expect(
        Workbook.read(bytes, { limits: { maxCells } }),
      ).rejects.toThrow(
        `the workbook holds more than ${maxCells} cells; read it with WorkbookReader, or raise limits.maxCells`,
      );
  });

  it('counts a row the file writes twice once, as it is kept', async () => {
    const wb = new Workbook();
    wb.addSheet('One').cell('A1').value = 2;
    const pkg = await OpcPackage.open(await wb.write());
    const name = '/xl/worksheets/sheet1.xml';
    const text = await pkg.readText(name);
    const twice = (first: string) =>
      pkg.setPart(
        name,
        utf8Encode(text.replace('<sheetData>', `<sheetData>${first}`)),
      );
    const limits = { maxCells: 1 };
    for (const first of [
      '<row r="1"><c r="A1"><v>1</v></c></row>',
      '<row r="1"/>',
    ]) {
      twice(first);
      const read = await Workbook.read(await pkg.write(), { limits });
      expect(read.sheet('One')!.cell('A1').value).toEqual({
        kind: 'number',
        value: 2,
      });
    }
    // The later row adds to the first, and takes nothing of it away.
    twice('<row r="1"><c r="A1"/><c r="B1"/></row>');
    await expect(Workbook.read(await pkg.write(), { limits })).rejects.toThrow(
      'more than 1 cells',
    );
  });

  it('counts the rows of each sheet, and the cells of each row', async () => {
    const wb = new Workbook();
    for (const name of ['One', 'Two']) {
      const sheet = wb.addSheet(name);
      // Counted as the file writes them, not by how far they reach.
      sheet.cell('A1').value = 1;
      sheet.cell('Z900').value = 1;
      sheet.cell('AA900').value = 1;
    }
    const bytes = await wb.write();
    const read = (limits: object) => Workbook.read(bytes, { limits });
    expect((await read({ maxRows: 2, maxRowCells: 2 })).sheets).toHaveLength(2);
    for (const maxRows of [1, Number.NaN])
      await expect(read({ maxRows })).rejects.toThrow(
        `a sheet holds more than ${maxRows} rows; read it with WorkbookReader, or raise limits.maxRows`,
      );
    await expect(read({ maxRowCells: 1 })).rejects.toThrow(
      'a row holds more than 1 cells; read it with WorkbookReader, or raise limits.maxRowCells',
    );
  });

  it('is not asked of a reader that holds one row at a time', async () => {
    const reader = await WorkbookReader.open(await file(), {
      limits: { maxCells: 1 },
    });
    let rows = 0;
    for await (const _ of reader.sheets[0]!.rows()) rows += 1;
    expect(rows).toBe(2);
  });

  it('is sixteen full columns unless said otherwise', () => {
    expect(DEFAULT_MAX_CELLS).toBe(16_777_216);
  });
});

describe('showing and hiding sheets', () => {
  it('hides one, and shows it again', async () => {
    const wb = new Workbook();
    wb.addSheet('Data');
    wb.addSheet('Lists').state = 'veryHidden';
    const back = await Workbook.read(await wb.write());
    expect(back.sheets.map((sheet) => sheet.state)).toEqual([
      'visible',
      'veryHidden',
    ]);
    back.sheet('Lists')!.state = 'visible';
    const again = await Workbook.read(await back.write());
    expect(again.sheet('Lists')!.state).toBe('visible');
  });

  it('may hide the first sheet before another is added', async () => {
    const wb = new Workbook();
    wb.addSheet('Lists').state = 'hidden';
    await expect(wb.write()).rejects.toThrow(/a sheet that is not hidden/);
    wb.addSheet('Data');
    const back = await Workbook.read(await wb.write());
    expect(back.views[0]!.activeTab).toBe(1);
  });

  it('leaves the file as it came where nothing changed in the end', async () => {
    const wb = await Workbook.read(fixture('xlsxwriter-features.xlsx'));
    const before = await wb.write();
    const sheet = wb.sheets[0]!;
    const { state } = sheet;
    sheet.state = 'veryHidden';
    sheet.state = state;
    expect(await wb.write()).toEqual(before);
  });

  it('takes a hidden sheet out of the picked tabs, and only that', async () => {
    const wb = new Workbook();
    const lists = wb.addSheet('Lists');
    const data = wb.addSheet('Data');
    lists.views = [{ selected: true, zoom: 150 }];
    data.views = [{ selected: true }];
    wb.addSheet('Plain').state = 'hidden';
    lists.state = 'hidden';
    const back = await Workbook.read(await wb.write());
    expect(back.sheet('Lists')!.views[0]).toMatchObject({
      selected: false,
      zoom: 150,
    });
    expect(back.sheet('Data')!.views[0]!.selected).toBe(true);
  });

  it('leaves a sheet the file came with hidden as it is', async () => {
    const wb = new Workbook();
    wb.addSheet('Lists').state = 'hidden';
    const data = wb.addSheet('Data');
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const text = (await pkg.readText(part)).replace(
      '<sheetView ',
      '<sheetView tabSelected="1" ',
    );
    pkg.setPart(part, utf8Encode(text));
    expect(data.state).toBe('visible');
    const back = await Workbook.read(await pkg.write());
    back.sheet('Data')!.cell('A1').value = 1;
    const out = await OpcPackage.open(await back.write());
    expect(await out.readText(part)).toBe(text);
  });

  it('refuses a word Excel has no meaning for', () => {
    const wb = new Workbook();
    const sheet = wb.addSheet('S');
    expect(() => (sheet.state = 'gone' as never)).toThrow(
      /'visible', 'hidden' or 'veryHidden', not "gone"/,
    );
    expect(sheet.state).toBe('visible');
  });

  it('refuses a workbook written in Strict OOXML', async () => {
    const wb = new Workbook();
    wb.addSheet('S');
    const pkg = await OpcPackage.open(await wb.write());
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        (await pkg.readText('/xl/workbook.xml')).replace(
          NS_MAIN,
          NS_MAIN_STRICT,
        ),
      ),
    );
    const sheet = (await Workbook.read(await pkg.write())).sheets[0]!;
    sheet.state = 'visible';
    expect(() => (sheet.state = 'hidden')).toThrow(/Strict OOXML/);
  });
});
