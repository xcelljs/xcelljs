import { describe, expect, it } from 'vitest';

import { NS_MAIN } from '../codec/namespace';
import { SharedStringsPart } from '../codec/shared-strings';
import { StylesPart } from '../codec/styles';
import { WorksheetPart } from '../codec/worksheet';
import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { XcellError } from '../util/errors';
import { DEFAULT_MARGINS, localReferences } from './page-setup';
import { Workbook } from './workbook';
import { Worksheet } from './worksheet';

const context = {
  sharedStrings: SharedStringsPart.create(),
  styles: StylesPart.create(),
  dateSystem: 1900 as const,
};

/** A sheet over a part parsed from markup (not in a workbook's sheet list). */
function sheetOf(part: WorksheetPart): Worksheet {
  const handle = {
    entry: {
      name: 'F',
      sheetId: 1,
      relationshipId: 'rId1',
      state: 'visible' as const,
    },
    partName: '/xl/worksheets/sheet1.xml',
    worksheet: part,
  };
  return new Worksheet(new Workbook(), handle, part);
}

async function workbookXml(bytes: Uint8Array): Promise<string> {
  return utf8Decode(
    await (await OpcPackage.open(bytes)).read('/xl/workbook.xml'),
  );
}

async function sheetXml(bytes: Uint8Array): Promise<string> {
  return utf8Decode(
    await (await OpcPackage.open(bytes)).read('/xl/worksheets/sheet1.xml'),
  );
}

describe('page setup', () => {
  it('reads Excel’s defaults from a sheet without settings', () => {
    const ws = new Workbook().addSheet('S');
    // A new sheet has Excel's Normal margins, as Excel writes them.
    expect(ws.pageSetup).toEqual({ margins: DEFAULT_MARGINS });
    expect(ws.headerFooter).toEqual({
      differentOddEven: false,
      differentFirst: false,
      scaleWithDoc: true,
      alignWithMargins: true,
    });
  });

  it('writes, reads back and resets settings', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('My Sheet');
    ws.cell('A1').value = 1;
    ws.setPageSetup({
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      pageOrder: 'overThenDown',
      blackAndWhite: true,
      draft: false,
      firstPageNumber: 3,
      copies: 4,
      horizontalDpi: 300,
      verticalDpi: 4294967295,
      usePrinterDefaults: false,
      cellComments: 'atEnd',
      errors: 'dash',
      horizontalCentered: true,
      gridLines: true,
      headings: false,
      margins: { left: 0.5, top: 1 },
      printArea: 'D20:a1',
      printTitles: { rows: '2:1', columns: 'A' },
    });
    const expected = {
      orientation: 'landscape',
      paperSize: 9,
      fitToPage: true,
      fitToWidth: 1,
      fitToHeight: 0,
      pageOrder: 'overThenDown',
      blackAndWhite: true,
      firstPageNumber: 3,
      copies: 4,
      horizontalDpi: 300,
      verticalDpi: 4294967295,
      usePrinterDefaults: false,
      cellComments: 'atEnd',
      errors: 'dash',
      horizontalCentered: true,
      gridLines: true,
      margins: {
        left: 0.5,
        right: 0.7,
        top: 1,
        bottom: 0.75,
        header: 0.3,
        footer: 0.3,
      },
      printArea: 'A1:D20',
      printTitles: { rows: '1:2', columns: 'A:A' },
    };
    expect(ws.pageSetup).toEqual(expected);
    const bytes = await wb.write();
    const reopened = await Workbook.read(bytes);
    const back = reopened.sheet('My Sheet')!;
    expect(back.pageSetup).toEqual(expected);
    const xml = await sheetXml(bytes);
    // Schema order after the rows; fit-to-page in <sheetPr>.
    expect(xml).toMatch(
      /<sheetPr><pageSetUpPr fitToPage="1"\/><\/sheetPr>.*<\/sheetData><printOptions .*\/><pageMargins .*\/><pageSetup .*\/><\/worksheet>$/,
    );
    expect(await workbookXml(bytes)).toContain(
      `<definedName name="_xlnm.Print_Area" localSheetId="0">'My Sheet'!$A$1:$D$20</definedName>` +
        `<definedName name="_xlnm.Print_Titles" localSheetId="0">'My Sheet'!$A:$A,'My Sheet'!$1:$2</definedName>`,
    );

    back.setPageSetup({
      orientation: undefined,
      paperSize: undefined,
      fitToPage: false,
      fitToWidth: undefined,
      fitToHeight: undefined,
      pageOrder: undefined,
      blackAndWhite: undefined,
      firstPageNumber: undefined,
      copies: undefined,
      horizontalDpi: undefined,
      verticalDpi: undefined,
      usePrinterDefaults: true,
      cellComments: undefined,
      errors: undefined,
      horizontalCentered: undefined,
      gridLines: undefined,
      margins: undefined,
      printArea: undefined,
      printTitles: undefined,
    });
    // Excel's Normal margins are what a sheet without `<pageMargins>`
    // prints with, so they are what it reads as.
    expect(back.pageSetup).toEqual({
      margins: {
        left: 0.7,
        right: 0.7,
        top: 0.75,
        bottom: 0.75,
        header: 0.3,
        footer: 0.3,
      },
    });
    const again = await reopened.write();
    expect(await sheetXml(again)).not.toMatch(
      /printOptions|pageMargins|<pageSetup /,
    );
    expect(await workbookXml(again)).not.toContain('Print_');
  });

  it('merges margin changes and clears empty titles', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setPageSetup({ scale: 80, printTitles: { rows: '1' } });
    ws.setPageSetup({ margins: { right: 2 } });
    ws.setPageSetup({ margins: { left: 1 } }); // the right margin stays
    expect(ws.pageSetup.margins).toMatchObject({ left: 1, right: 2 });
    expect(ws.pageSetup.printTitles).toEqual({ rows: '1:1' });
    ws.setPageSetup({ printTitles: {} });
    expect(ws.pageSetup.printTitles).toBeUndefined();
  });

  it('refuses invalid settings before changing anything', () => {
    const ws = new Workbook().addSheet('S');
    const bad: [
      Record<string, unknown>,
      RegExp | (new (message: string) => Error),
    ][] = [
      [{ orientation: 'sideways' }, /orientation must be one of/],
      [{ scale: 5 }, /scale must be an integer from 10 to 400/],
      [{ paperSize: 1.5 }, /paperSize/],
      [{ fitToWidth: -1 }, /fitToWidth/],
      [{ firstPageNumber: 0 }, /firstPageNumber/],
      // Excel asks for 1 to 32767 copies and at least one dot an inch
      // (MS-OI29500 §2.1.638); the top of a resolution is the type's.
      [{ copies: 0 }, /copies must be an integer from 1 to 32767/],
      [{ copies: 32768 }, /copies/],
      [{ horizontalDpi: 0 }, /horizontalDpi/],
      [{ verticalDpi: 4294967296 }, /verticalDpi/],
      [{ horizontalDpi: 300.5 }, /horizontalDpi/],
      [
        { usePrinterDefaults: 'yes' },
        /usePrinterDefaults must be true or false/,
      ],
      [{ draft: 'yes' }, TypeError],
      [{ margins: { left: -1 } }, /left margin/],
      [{ margins: { top: 49 } }, /top margin/],
      [{ margins: 'wide' }, TypeError],
      [{ printArea: 'nope' }, XcellError],
      [{ printTitles: 'rows' }, TypeError],
      [{ printTitles: { rows: 'A' } }, /invalid print title rows/],
      [{ printTitles: { rows: '1:2:3' } }, /invalid print title rows/],
      [{ printTitles: { rows: '1048577' } }, /rows/],
      [{ printTitles: { columns: '1' } }, /invalid print title columns/],
      [{ printTitles: { columns: 5 } }, /invalid print title columns/],
    ];
    for (const [input, error] of bad)
      expect(() => ws.setPageSetup({ scale: 50, ...input })).toThrow(error);
    expect(() => ws.setPageSetup(null as never)).toThrow(TypeError);
    expect(ws.pageSetup).toEqual({ margins: DEFAULT_MARGINS });
  });

  it('orders title references', () => {
    const ws = new Workbook().addSheet('S');
    ws.setPageSetup({
      orientation: 'portrait',
      printTitles: { columns: '$B:$A' },
    });
    expect(ws.pageSetup).toMatchObject({
      orientation: 'portrait',
      printTitles: { columns: 'A:B' },
    });
    ws.setPageSetup({ orientation: undefined });
    expect(ws.pageSetup.orientation).toBeUndefined();
  });

  it('reads the printer flag, which Excel has on unless told not to', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    // Nothing said is the flag on, so nothing is written for it.
    ws.setPageSetup({ usePrinterDefaults: true, orientation: 'portrait' });
    expect(ws.pageSetup.usePrinterDefaults).toBeUndefined();
    expect(await sheetXml(await wb.write())).toContain(
      '<pageSetup orientation="portrait"/>',
    );
    ws.setPageSetup({ usePrinterDefaults: false });
    expect(ws.pageSetup.usePrinterDefaults).toBe(false);
    expect(await sheetXml(await wb.write())).toContain(
      'usePrinterDefaults="0"',
    );
    for (const [said, off] of [
      ['0', true],
      ['false', true],
      ['no', true],
      ['1', false],
      ['true', false],
    ] as const) {
      const part = WorksheetPart.parse(
        `<worksheet xmlns="${NS_MAIN}"><sheetData/>` +
          `<pageSetup usePrinterDefaults="${said}"/></worksheet>`,
        context,
      );
      expect(sheetOf(part).pageSetup.usePrinterDefaults).toBe(
        off ? false : undefined,
      );
    }
  });

  it('numbers the first page from either band Excel counts in', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    // A negative first page is written as the unsigned number that many
    // below 2^32: -7 is 4294967289 (MS-OI29500 §2.1.638).
    ws.setPageSetup({ firstPageNumber: 4294967289 });
    expect(ws.pageSetup.firstPageNumber).toBe(4294967289);
    expect(await sheetXml(await wb.write())).toContain(
      'firstPageNumber="4294967289" useFirstPageNumber="1"',
    );
    ws.setPageSetup({ firstPageNumber: 4294934531 }); // -32767, the last
    expect(ws.pageSetup.firstPageNumber).toBe(4294934531);
    // Between the bands is no page Excel counts.
    for (const page of [32768, 4294934530])
      expect(() => ws.setPageSetup({ firstPageNumber: page })).toThrow(
        /firstPageNumber must be an integer from 1 to 32767, or from 4294934531 to 4294967295/,
      );
  });

  it('reads a count only where the schema spells one', () => {
    // `xsd:unsignedInt` holds digits and nothing else, so a value
    // `Number` would take is still one the file does not say.
    const part = WorksheetPart.parse(
      `<worksheet xmlns="${NS_MAIN}"><sheetData/>` +
        '<pageSetup paperSize="9" scale="1e2" copies=" 4 " ' +
        'horizontalDpi="300.5" verticalDpi="4294967296" ' +
        'fitToWidth="-1" firstPageNumber="2.5" useFirstPageNumber="1"/>' +
        '</worksheet>',
      context,
    );
    expect(sheetOf(part).pageSetup).toEqual({
      paperSize: 9,
      copies: 4,
      // A first page nobody can read is the first page there is.
      firstPageNumber: 1,
      margins: DEFAULT_MARGINS,
    });
  });

  it('reads incomplete settings with Excel’s defaults', () => {
    const part = WorksheetPart.parse(
      `<worksheet xmlns="${NS_MAIN}"><sheetPr><tabColor rgb="FF000000"/></sheetPr><sheetData/>` +
        '<pageMargins left="1"/><pageSetup useFirstPageNumber="1"/></worksheet>',
      context,
    );
    const ws = sheetOf(part);
    expect(ws.pageSetup).toEqual({
      firstPageNumber: 1,
      margins: { ...DEFAULT_MARGINS, left: 1 },
    });
    ws.setPageSetup({ margins: { top: 2 }, fitToPage: false });
    expect(ws.pageSetup.margins).toEqual({
      ...DEFAULT_MARGINS,
      left: 1,
      top: 2,
    });
    ws.setPageSetup({ fitToPage: true });
    expect(part.section('sheetPr')).toBe(
      '<sheetPr><tabColor rgb="FF000000"/><pageSetUpPr fitToPage="1"/></sheetPr>',
    );
    const fresh = new Workbook().addSheet('S');
    fresh.setPageSetup({ fitToPage: false }); // nothing to write
    expect(fresh.pageSetup.fitToPage).toBeUndefined();
  });

  it('changes nothing for settings that are already so', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setPageSetup({ printArea: 'A1:B2,D1:E2', orientation: 'landscape' });
    expect(ws.pageSetup.printArea).toBe('A1:B2,D1:E2');
    const back = await Workbook.read(await wb.write());
    const sheet = back.sheet('S')!;
    sheet.setPageSetup({
      orientation: 'landscape',
      printArea: 'A1:B2,D1:E2',
      printTitles: undefined,
      fitToPage: undefined,
      scale: undefined,
      gridLines: undefined,
    });
    sheet.setHeaderFooter({ oddHeader: undefined, scaleWithDoc: undefined });
    sheet.protect(); // not protected before: this one is a change
    expect(back.document.isModified).toBe(true);
    const untouched = await Workbook.read(await back.write());
    const same = untouched.sheet('S')!;
    same.setPageSetup({ orientation: 'landscape', printTitles: undefined });
    same.setHeaderFooter({});
    same.unprotect();
    same.unprotect();
    expect(untouched.document.isModified).toBe(true); // unprotect changed it
    const clean = await Workbook.read(await untouched.write());
    clean.sheet('S')!.setPageSetup({ printArea: 'A1:B2,D1:E2', draft: false });
    clean.sheet('S')!.setHeaderFooter({ evenHeader: undefined });
    expect(clean.document.isModified).toBe(false);
  });

  it('keeps the markup of unchanged header and footer texts', async () => {
    const part = WorksheetPart.parse(
      `<worksheet xmlns="${NS_MAIN}"><sheetData/><headerFooter><oddHeader xml:space="preserve"> &amp;CTitle </oddHeader></headerFooter></worksheet>`,
      context,
    );
    const ws = sheetOf(part);
    ws.setHeaderFooter({ oddFooter: 'F' });
    expect(part.section('headerFooter')).toBe(
      '<headerFooter><oddHeader xml:space="preserve"> &amp;CTitle </oddHeader><oddFooter>F</oddFooter></headerFooter>',
    );
    expect(ws.headerFooter.oddHeader).toBe(' &CTitle ');
    expect(() => ws.setPageSetup({ printArea: 5 as never })).toThrow(TypeError);
  });

  it('splits references outside quoted sheet names', () => {
    expect(
      localReferences("'a,b''c'!$A$1:$B$2,'a,b''c'!$1:$1,Plain!$C:$D"),
    ).toEqual(['A1:B2', '1:1', 'C:D']);
  });
});

describe('headers and footers', () => {
  it('writes, reads back and removes texts', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.setHeaderFooter({
      oddHeader: '&C&"Arial,Bold"Report & <Draft>',
      oddFooter: '&CPage &P of &N',
      evenFooter: '&LEven',
      firstHeader: 'First',
      scaleWithDoc: false,
    });
    const expected = {
      oddHeader: '&C&"Arial,Bold"Report & <Draft>',
      oddFooter: '&CPage &P of &N',
      evenFooter: '&LEven',
      firstHeader: 'First',
      differentOddEven: true,
      differentFirst: true,
      scaleWithDoc: false,
      alignWithMargins: true,
    };
    expect(ws.headerFooter).toEqual(expected);
    const bytes = await wb.write();
    expect((await Workbook.read(bytes)).sheet('S')!.headerFooter).toEqual(
      expected,
    );
    ws.setHeaderFooter({
      evenFooter: undefined,
      firstHeader: '',
      differentOddEven: false,
      differentFirst: true,
      scaleWithDoc: true,
      alignWithMargins: false,
    });
    expect(ws.headerFooter).toEqual({
      oddHeader: '&C&"Arial,Bold"Report & <Draft>',
      oddFooter: '&CPage &P of &N',
      differentOddEven: false,
      differentFirst: true,
      scaleWithDoc: true,
      alignWithMargins: false,
    });
    // Turning on even pages explicitly off keeps it off.
    ws.setHeaderFooter({ evenHeader: 'E', differentOddEven: false });
    expect(ws.headerFooter.differentOddEven).toBe(false);
  });

  it('refuses invalid texts and flags', () => {
    const ws = new Workbook().addSheet('S');
    expect(() => ws.setHeaderFooter({ oddHeader: 'x'.repeat(256) })).toThrow(
      /255 characters/,
    );
    expect(() => ws.setHeaderFooter({ oddHeader: 5 as never })).toThrow(
      TypeError,
    );
    expect(() => ws.setHeaderFooter({ differentFirst: 1 as never })).toThrow(
      TypeError,
    );
    expect(() => ws.setHeaderFooter(undefined as never)).toThrow(TypeError);
    ws.setHeaderFooter({ oddHeader: 'x'.repeat(255) });
  });
});

describe('a sheet whose print area was written more than once', () => {
  it('keeps the names until one is set, and then leaves one', async () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    ws.cell('A1').value = 1;
    ws.setPageSetup({ printArea: 'A1:G10' });
    const pkg = await OpcPackage.open(await wb.write());
    // ExcelJS writes one `_xlnm.Print_Area` per printed range, all with
    // the same sheet id; Excel reads only the first.
    const doubled = utf8Decode(await pkg.read('/xl/workbook.xml')).replace(
      '</definedNames>',
      '<definedName name="_xlnm.Print_Area" localSheetId="0">\'S\'!$A11:$G20</definedName></definedNames>',
    );
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(doubled),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    );
    const bytes = await pkg.write();

    // Read and written back untouched, both names are still there.
    const kept = await Workbook.read(bytes);
    expect(kept.sheets[0]!.pageSetup.printArea).toBe('A1:G10');
    expect(
      (await workbookXml(await kept.write())).match(/Print_Area/g),
    ).toEqual(['Print_Area', 'Print_Area']);

    // Setting one takes the stale one with it.
    const changed = await Workbook.read(bytes);
    changed.sheets[0]!.setPageSetup({ printArea: 'A1:B2' });
    const xml = await workbookXml(await changed.write());
    expect(xml.match(/Print_Area/g)).toEqual(['Print_Area']);
    expect(xml).toContain('S!$A$1:$B$2');
  });
});
