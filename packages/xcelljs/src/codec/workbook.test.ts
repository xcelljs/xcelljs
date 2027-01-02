import { describe, expect, it } from 'vitest';

import { SpreadsheetError } from '../util/errors';
import { NS_MAIN, NS_MAIN_STRICT, NS_RELATIONSHIPS } from './namespace';
import { WorkbookPart, quoteSheetName } from './workbook';

const STRICT_REL = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
const root = `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">`;

describe('workbook part', () => {
  it('reads sheets, ids, states and the default date system', () => {
    const wb = WorkbookPart.parse(
      `${root}<sheets><sheet name="A" sheetId="3" r:id="rId1"/>` +
        '<sheet name="B" r:id="rId2" state="hidden"/>' +
        '<sheet name="C" sheetId="5" r:id="rId3" state="veryHidden"/>' +
        '<sheet name="D" sheetId="6" r:id="rId4" state="bogus"/><other/></sheets>' +
        '<sheets><sheet name="ignored" r:id="rId9"/></sheets></workbook>',
    );
    expect(wb.sheets).toEqual([
      { name: 'A', sheetId: 3, relationshipId: 'rId1', state: 'visible' },
      { name: 'B', sheetId: 0, relationshipId: 'rId2', state: 'hidden' },
      { name: 'C', sheetId: 5, relationshipId: 'rId3', state: 'veryHidden' },
      { name: 'D', sheetId: 6, relationshipId: 'rId4', state: 'visible' },
    ]);
    expect(wb.dateSystem).toBe(1900);
    expect(wb.ns.strict).toBe(false);
  });

  it('reads date1904 as 1 or true', () => {
    for (const value of ['1', 'true'])
      expect(
        WorkbookPart.parse(
          `${root}<workbookPr date1904="${value}"/><sheets/></workbook>`,
        ).dateSystem,
      ).toBe(1904);
    expect(
      WorkbookPart.parse(`${root}<workbookPr date1904="0"/></workbook>`)
        .dateSystem,
    ).toBe(1900);
  });

  it('honours a relationships prefix declared on the <sheet> itself', () => {
    const wb = WorkbookPart.parse(
      `<workbook xmlns="${NS_MAIN}"><sheets>` +
        `<sheet xmlns:rel="${NS_RELATIONSHIPS}" name="A" sheetId="1" rel:id="rId1"/>` +
        `<sheet xmlns:s="${STRICT_REL}" xmlns:o="urn:other" name="B" sheetId="2" s:id="rId2"/>` +
        '</sheets></workbook>',
    );
    expect(wb.ns.relationshipsPrefix).toBeUndefined();
    expect(wb.sheets.map((s) => s.relationshipId)).toEqual(['rId1', 'rId2']);
  });

  it('reads Strict workbooks', () => {
    const wb = WorkbookPart.parse(
      `<workbook xmlns="${NS_MAIN_STRICT}" xmlns:r="${STRICT_REL}">` +
        '<workbookPr date1904="true"/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>',
    );
    expect(wb.ns.strict).toBe(true);
    expect(wb.dateSystem).toBe(1904);
    expect(wb.sheets[0]!.relationshipId).toBe('rId1');
  });

  it('rejects malformed parts', () => {
    expect(() => WorkbookPart.parse(`<sst xmlns="${NS_MAIN}"/>`)).toThrow(
      /expected <workbook>/,
    );
    expect(() =>
      WorkbookPart.parse(
        `${root}<sheets><sheet r:id="rId1"/></sheets></workbook>`,
      ),
    ).toThrow(SpreadsheetError);
    expect(() =>
      WorkbookPart.parse(
        `${root}<sheets><sheet name="A" x:id="rId1"/></sheets></workbook>`,
      ),
    ).toThrow('<sheet> needs name and r:id');
    const noSheets = WorkbookPart.parse(`${root}<workbookPr/></workbook>`);
    expect(noSheets.sheets).toEqual([]);
    noSheets.addSheet('A', 'rId1');
    expect(() => noSheets.serialize()).toThrow(
      'workbook has no <sheets> element',
    );
  });

  it('is unchanged until something is added', () => {
    const text = `${root}<sheets><sheet name="A" sheetId="1" r:id="rId1"/></sheets></workbook>`;
    const wb = WorkbookPart.parse(text);
    expect(wb.isModified).toBe(false);
    expect(wb.serialize()).toBeUndefined();
  });

  it('adds sheets after the highest sheetId, escaping names', () => {
    const wb = WorkbookPart.parse(
      `${root}<sheets><sheet name="A" sheetId="7" r:id="rId1"/></sheets></workbook>`,
    );
    expect(wb.addSheet('B&"C"', 'rId2')).toEqual({
      name: 'B&"C"',
      sheetId: 8,
      relationshipId: 'rId2',
      state: 'visible',
    });
    wb.addSheet('D', 'rId3');
    expect(wb.isModified).toBe(true);
    expect(wb.serialize()).toBe(
      `${root}<sheets><sheet name="A" sheetId="7" r:id="rId1"/>` +
        '<sheet name="B&amp;&quot;C&quot;" sheetId="8" r:id="rId2"/>' +
        '<sheet name="D" sheetId="9" r:id="rId3"/></sheets></workbook>',
    );
  });

  it('adds to a self-closing <sheets/> with the part prefix', () => {
    const wb = WorkbookPart.parse(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:rel="${NS_RELATIONSHIPS}"><x:sheets /></x:workbook>`,
    );
    expect(wb.addSheet('S', 'rId1').sheetId).toBe(1);
    expect(wb.serialize()).toBe(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:rel="${NS_RELATIONSHIPS}">` +
        '<x:sheets><x:sheet name="S" sheetId="1" rel:id="rId1"/></x:sheets></x:workbook>',
    );
  });

  it('declares xmlns:r on the new <sheet> when the root does not bind it', () => {
    const wb = WorkbookPart.parse(
      `<workbook xmlns="${NS_MAIN}"><sheets/></workbook>`,
    );
    wb.addSheet('S', 'rId1');
    expect(wb.serialize()).toBe(
      `<workbook xmlns="${NS_MAIN}"><sheets>` +
        `<sheet name="S" sheetId="1" xmlns:r="${NS_RELATIONSHIPS}" r:id="rId1"/>` +
        '</sheets></workbook>',
    );
  });

  it('sets fullCalcOnLoad on an existing calcPr', () => {
    const wb = WorkbookPart.parse(
      `${root}<sheets/><calcPr calcId="191029" fullCalcOnLoad="0"/></workbook>`,
    );
    wb.requestFullCalculation();
    expect(wb.isModified).toBe(true);
    expect(wb.serialize()).toBe(
      `${root}<sheets/><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>`,
    );
  });

  it('counts dates the other way, on an existing workbookPr or without one', () => {
    const held = WorkbookPart.parse(
      `${root}<workbookPr defaultThemeVersion="164011"/><sheets/></workbook>`,
    );
    expect(held.isModified).toBe(false);
    held.setDateSystem(1904);
    expect(held.dateSystem).toBe(1904);
    expect(held.serialize()).toBe(
      `${root}<workbookPr defaultThemeVersion="164011" date1904="1"/><sheets/></workbook>`,
    );
    // Back to 1900 is what a workbook that says nothing counts in, so the
    // attribute goes rather than saying so.
    const was1904 = WorkbookPart.parse(
      `${root}<workbookPr date1904="1"/><sheets/></workbook>`,
    );
    was1904.setDateSystem(1900);
    expect(was1904.serialize()).toBe(
      `${root}<workbookPr/><sheets/></workbook>`,
    );
    // Saying what it already counts in changes nothing.
    const same = WorkbookPart.parse(`${root}<sheets/></workbook>`);
    same.setDateSystem(1900);
    expect(same.isModified).toBe(false);
    // Put back what the file said and there is nothing to write: a
    // workbook that never said `date1904` counts from 1900 either way.
    const there = WorkbookPart.parse(`${root}<sheets/></workbook>`);
    there.setDateSystem(1904);
    there.setDateSystem(1900);
    expect(there.dateSystem).toBe(1900);
    expect(there.isModified).toBe(false);
    expect(there.serialize()).toBeUndefined();

    // A workbook with no workbookPr gets one, where the schema puts it.
    const none = WorkbookPart.parse(
      `${root}<sheets/><calcPr calcId="1"/></workbook>`,
    );
    none.setDateSystem(1904);
    expect(none.serialize()).toBe(
      `${root}<workbookPr date1904="1"/><sheets/><calcPr calcId="1"/></workbook>`,
    );
    // Nothing after it either: it goes last, before the close tag.
    const bare = WorkbookPart.parse(`${root}</workbook>`);
    bare.setDateSystem(1904);
    expect(bare.serialize()).toBe(
      `${root}<workbookPr date1904="1"/></workbook>`,
    );
  });

  it('takes fullCalcOnLoad off again, and reads what the file says', () => {
    const on = WorkbookPart.parse(
      `${root}<sheets/><calcPr calcId="1" fullCalcOnLoad="1"/></workbook>`,
    );
    expect(on.fullCalcOnLoad).toBe(true);
    on.setFullCalculation(false);
    expect(on.fullCalcOnLoad).toBe(false);
    expect(on.serialize()).toBe(
      `${root}<sheets/><calcPr calcId="1"/></workbook>`,
    );
    // What the writing needs still wins over what it was told: a stale
    // cached result is worse than a recalculation nobody asked for.
    on.requestFullCalculation();
    expect(on.fullCalcOnLoad).toBe(true);
    // Asking for what the file already says changes nothing.
    expect(on.isModified).toBe(false);
  });

  it('inserts a missing calcPr before the first later element', () => {
    const wb = WorkbookPart.parse(
      `${root}<sheets/><definedNames/><pivotCaches/><extLst/></workbook>`,
    );
    wb.requestFullCalculation();
    expect(wb.serialize()).toBe(
      `${root}<sheets/><definedNames/><calcPr fullCalcOnLoad="1"/><pivotCaches/><extLst/></workbook>`,
    );
  });

  it('inserts a missing calcPr at the end, and with sheets added', () => {
    const wb = WorkbookPart.parse(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><x:sheets/><e:x xmlns:e="urn:e"/></x:workbook>`,
    );
    wb.addSheet('S', 'rId1');
    wb.requestFullCalculation();
    expect(wb.serialize()).toBe(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">` +
        '<x:sheets><x:sheet name="S" sheetId="1" r:id="rId1"/></x:sheets><e:x xmlns:e="urn:e"/>' +
        '<x:calcPr fullCalcOnLoad="1"/></x:workbook>',
    );
  });

  it('creates a minimal workbook', () => {
    const wb = WorkbookPart.create();
    expect(wb.sheets).toEqual([]);
    expect(wb.isModified).toBe(false);
    wb.addSheet('Sheet1', 'rId1');
    expect(wb.serialize()).toContain(
      '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/>',
    );
  });
});

describe('showing and hiding sheets', () => {
  const sheets =
    '<sheets><sheet name="A" sheetId="1" r:id="rId1"/>' +
    '<sheet name="B" sheetId="2" state="hidden" r:id="rId2"/>' +
    '<sheet name="C" sheetId="3" state="visible" r:id="rId3"/></sheets>';
  const book = (views: string) =>
    WorkbookPart.parse(`${root}${views}${sheets}</workbook>`);

  it('says it on the tag a new name is on, in one edit', () => {
    const wb = book('<bookViews><workbookView activeTab="2"/></bookViews>');
    wb.renameSheet(0, 'First');
    wb.sheets[0]!.state = 'veryHidden';
    wb.sheets[1]!.state = 'visible';
    expect(wb.isModified).toBe(true);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><workbookView activeTab="2"/></bookViews>` +
        '<sheets><sheet name="First" sheetId="1" r:id="rId1" state="veryHidden"/>' +
        '<sheet name="B" sheetId="2" r:id="rId2"/>' +
        '<sheet name="C" sheetId="3" state="visible" r:id="rId3"/></sheets></workbook>',
    );
  });

  it('changes nothing where a sheet is hidden and shown again', () => {
    const wb = book('<bookViews><workbookView/></bookViews>');
    wb.sheets[0]!.state = 'hidden';
    wb.sheets[0]!.state = 'visible';
    expect(wb.isModified).toBe(false);
    expect(wb.serialize()).toBeUndefined();
  });

  it('picks the nearest tab shown in a window picking a hidden one', () => {
    const wb = book(
      '<bookViews><workbookView xWindow="5"/><workbookView activeTab="2"/></bookViews>',
    );
    wb.sheets[0]!.state = 'hidden';
    expect(wb.serialize()).toContain(
      '<bookViews><workbookView xWindow="5" activeTab="2"/><workbookView activeTab="2"/></bookViews>',
    );
    // What the workbook was told stays as it was told.
    expect(wb.views.map((view) => view.activeTab)).toEqual([undefined, 2]);
  });

  it('gives a workbook naming no window one that picks a tab shown', () => {
    const wb = book('');
    wb.sheets[0]!.state = 'hidden';
    expect(wb.serialize()).toContain(
      '<bookViews><workbookView activeTab="2"/></bookViews><sheets>',
    );
  });

  it('still refuses a window picking a tab that is not there', () => {
    const wb = book('<bookViews><workbookView/></bookViews>');
    wb.sheets[0]!.state = 'hidden';
    wb.setViews([{ activeTab: 9 }]);
    expect(() => wb.serialize()).toThrow(/picks tab 9/);
  });

  it('wants a sheet shown, unless the file came without one', () => {
    const wb = book('');
    wb.sheets[0]!.state = 'hidden';
    expect(() => wb.checkShown()).not.toThrow();
    wb.sheets[2]!.state = 'hidden';
    expect(() => wb.checkShown()).toThrow(/a sheet that is not hidden/);
    const came = WorkbookPart.parse(
      `${root}<sheets><sheet name="A" r:id="rId1" state="hidden"/></sheets></workbook>`,
    );
    expect(() => came.checkShown()).not.toThrow();
  });
});

describe('taking a sheet out of the part', () => {
  it('leaves a window where it was when no sheet is shown', () => {
    // The document never lets the last shown sheet go; the part alone
    // takes what it is told, and then there is no tab to move to.
    const wb = WorkbookPart.parse(
      `${root}<sheets><sheet name="A" r:id="rId1" state="hidden"/>` +
        '<sheet name="B" r:id="rId2" state="hidden"/>' +
        '<sheet name="C" r:id="rId3" state="hidden"/></sheets>' +
        '<bookViews><workbookView activeTab="2"/></bookViews></workbook>',
    );
    wb.removeSheet(0);
    expect(wb.views.map((view) => view.activeTab)).toEqual([1]);
    expect(wb.sheets.map((sheet) => sheet.name)).toEqual(['B', 'C']);
  });
});

describe('moving a sheet in the part', () => {
  it('leaves a window at a place no sheet has', () => {
    const wb = WorkbookPart.parse(
      `${root}<sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets>` +
        '<bookViews><workbookView activeTab="7" firstSheet="1"/></bookViews></workbook>',
    );
    wb.moveSheet(1, 0);
    expect(wb.views.map((view) => [view.activeTab, view.firstSheet])).toEqual([
      [7, 0],
    ]);
  });
});

describe('_xlnm._FilterDatabase names', () => {
  const sheets =
    '<sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="My Sheet" sheetId="2" r:id="rId2"/></sheets>';
  const range = { top: 1, left: 1, bottom: 30, right: 3 };

  it('lists defined names', () => {
    const part = WorkbookPart.parse(
      `${root}${sheets}<definedNames><definedName name="A&amp;B">1</definedName><definedName>2</definedName></definedNames></workbook>`,
    );
    expect(part.definedNames()).toEqual(['A&B']);
    expect(part.definedNameEntries()).toEqual([{ name: 'A&B', formula: '1' }]);
    expect(WorkbookPart.create().definedNames()).toEqual([]);
  });

  it('updates, removes and adds names next to unrelated ones', () => {
    const part = WorkbookPart.parse(
      `${root}${sheets}<definedNames><definedName name="Keep">Data!$A$1</definedName>` +
        '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1" z="1">Data!$A$1:$D$4</definedName></definedNames><calcPr/></workbook>',
    );
    part.setFilterDatabase(0, range);
    part.setFilterDatabase(1, { top: 2, left: 2, bottom: 2, right: 2 });
    expect(part.serialize()).toContain(
      '<definedNames><definedName name="Keep">Data!$A$1</definedName>' +
        '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1" z="1">Data!$A$1:$C$30</definedName>' +
        `<definedName name="_xlnm._FilterDatabase" localSheetId="1" hidden="1">'My Sheet'!$B$2</definedName></definedNames>`,
    );
    const removed = WorkbookPart.parse(
      `${root}${sheets}<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0"/></definedNames></workbook>`,
    );
    removed.setFilterDatabase(0, undefined);
    removed.setFilterDatabase(1, undefined); // nothing there
    expect(removed.serialize()).toContain('<definedNames></definedNames>');
    const selfClosing = WorkbookPart.parse(
      `${root}${sheets}<definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0"/></definedNames></workbook>`,
    );
    selfClosing.setFilterDatabase(0, range);
    expect(selfClosing.serialize()).toContain(
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0">Data!$A$1:$C$30</definedName>',
    );
  });

  it('creates <definedNames> in schema order when there is none', () => {
    const beforeCalc = WorkbookPart.parse(
      `${root}${sheets}<calcPr/></workbook>`,
    );
    beforeCalc.setFilterDatabase(0, range);
    expect(beforeCalc.serialize()).toContain(
      '</sheets><definedNames><definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$C$30</definedName></definedNames><calcPr/>',
    );
    const atEnd = WorkbookPart.parse(`${root}${sheets}</workbook>`);
    atEnd.setFilterDatabase(0, range);
    atEnd.requestFullCalculation(); // both insert at the end: names first
    expect(atEnd.serialize()).toMatch(
      /<\/definedNames><calcPr fullCalcOnLoad="1"\/><\/workbook>$/,
    );
  });

  it('reads and writes print names, visible unlike the filter name', () => {
    const part = WorkbookPart.parse(
      `${root}${sheets}<definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">'My Sheet'!$A$1:$B$2</definedName>` +
        '<definedName name="_xlnm.Print_Area" localSheetId="0"/></definedNames></workbook>',
    );
    expect(part.builtInName('Print_Area', 1)).toBe("'My Sheet'!$A$1:$B$2");
    expect(part.builtInName('Print_Area', 0)).toBe('');
    expect(part.builtInName('Print_Titles', 0)).toBeUndefined();
    part.setBuiltInName('Print_Titles', 0, 'Data!$1:$1');
    part.setBuiltInName('Print_Area', 1, undefined);
    expect(part.builtInName('Print_Titles', 0)).toBe('Data!$1:$1');
    expect(part.builtInName('Print_Area', 1)).toBeUndefined();
    const xml = part.serialize()!;
    expect(xml).toContain(
      '<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!$1:$1</definedName>',
    );
    expect(xml).not.toContain('$A$1:$B$2');
  });

  it('quotes sheet names that are not plain identifiers', () => {
    expect(quoteSheetName('Data_1')).toBe('Data_1');
    for (const name of [
      'My Sheet',
      '1st',
      'A1',
      'XFD99',
      'R1',
      'C',
      "O'Neil",
      '시트',
    ])
      expect(quoteSheetName(name)).toBe(`'${name.replace(/'/g, "''")}'`);
  });
});

describe('the windows a workbook opens in', () => {
  // Two sheets, so that a window may pick either tab.
  const sheets =
    '<sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets>';
  const bookViews = (markup: string) =>
    WorkbookPart.parse(`${root}${markup}${sheets}</workbook>`);

  it('reads what the window says, and nothing where it says nothing', () => {
    const wb = bookViews(
      '<bookViews><workbookView visibility="veryHidden" minimized="1" ' +
        'showHorizontalScroll="0" showVerticalScroll="true" showSheetTabs="0" ' +
        'xWindow="-240" yWindow="15" windowWidth="16095" windowHeight="9660" ' +
        'tabRatio="750" firstSheet="1" activeTab="2" autoFilterDateGrouping="0"/>' +
        '<workbookView/></bookViews>',
    );
    expect(wb.views).toEqual([
      {
        x: -240,
        y: 15,
        width: 16095,
        height: 9660,
        firstSheet: 1,
        activeTab: 2,
        tabRatio: 750,
        visibility: 'veryHidden',
        minimized: true,
        showHorizontalScroll: false,
        showVerticalScroll: true,
        showSheetTabs: false,
        autoFilterDateGrouping: false,
      },
      {
        x: undefined,
        y: undefined,
        width: undefined,
        height: undefined,
        firstSheet: undefined,
        activeTab: undefined,
        tabRatio: undefined,
        visibility: undefined,
        minimized: undefined,
        showHorizontalScroll: undefined,
        showVerticalScroll: undefined,
        showSheetTabs: undefined,
        autoFilterDateGrouping: undefined,
      },
    ]);
    expect(wb.windows).toBe(2);
  });

  it('says nothing for a number that is not one, and visible for a visibility that is not one', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="far left" visibility="somewhat"/></bookViews>',
    );
    expect(wb.views[0]!.x).toBeUndefined();
    expect(wb.views[0]!.visibility).toBe('visible');
    // Neither is changed by reading it: the file keeps what it says.
    expect(wb.isModified).toBe(false);
  });

  it('writes nothing when the windows wanted are the ones the file says', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="240" windowWidth="16095" tabRatio="600"/></bookViews>',
    );
    wb.setViews(wb.views);
    expect(wb.isModified).toBe(false);
    expect(wb.serialize()).toBeUndefined();
  });

  it('changes a window where it stands and keeps what it does not model', () => {
    const wb = bookViews(
      '<bookViews><!-- the one window --><workbookView x15ac:mine="keep" ' +
        'xmlns:x15ac="urn:x15ac" xWindow="240" windowWidth="16095"/></bookViews>',
    );
    wb.setViews([{ ...wb.views[0]!, activeTab: 1, tabRatio: 750 }]);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><!-- the one window --><workbookView x15ac:mine="keep" ` +
        'xmlns:x15ac="urn:x15ac" xWindow="240" windowWidth="16095" tabRatio="750" ' +
        'activeTab="1"/></bookViews>' +
        sheets +
        '</workbook>',
    );
  });

  it('writes the file’s own default for a field left out', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="240" windowWidth="16095" tabRatio="750"/></bookViews>',
    );
    wb.setViews([{ activeTab: 0 }]);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><workbookView activeTab="0"/></bookViews>${sheets}</workbook>`,
    );
    // And what it now says is what it was told, not what the file said.
    expect(wb.views).toEqual([
      expect.objectContaining({
        activeTab: 0,
        x: undefined,
        tabRatio: undefined,
      }),
    ]);
  });

  it('adds the windows past the end and takes the ones past it off', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="1"/><workbookView xWindow="2"/></bookViews>',
    );
    wb.setViews([
      { x: 1 },
      { x: 2 },
      { visibility: 'hidden', minimized: true, showSheetTabs: false },
    ]);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><workbookView xWindow="1"/><workbookView xWindow="2"/>` +
        '<workbookView visibility="hidden" minimized="1" showSheetTabs="0"/></bookViews>' +
        sheets +
        '</workbook>',
    );
    const fewer = bookViews(
      '<bookViews><workbookView xWindow="1"/><workbookView xWindow="2"/></bookViews>',
    );
    fewer.setViews([{ x: 1 }]);
    expect(fewer.serialize()).toBe(
      `${root}<bookViews><workbookView xWindow="1"/></bookViews>${sheets}</workbook>`,
    );
  });

  it('opens a bookViews written as one tag to take a window', () => {
    const wb = bookViews('<bookViews/>');
    expect(wb.views).toEqual([]);
    wb.setViews([{ activeTab: 0 }]);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><workbookView activeTab="0"/></bookViews>${sheets}</workbook>`,
    );
  });

  it('inserts a missing bookViews before the first later element', () => {
    const wb = WorkbookPart.parse(
      `${root}<workbookPr/><sheets/><calcPr/></workbook>`,
    );
    wb.setViews([{ x: 0, y: 0 }]);
    expect(wb.serialize()).toBe(
      `${root}<workbookPr/><bookViews><workbookView xWindow="0" yWindow="0"/></bookViews>` +
        '<sheets/><calcPr/></workbook>',
    );
  });

  it('inserts a missing bookViews at the end, after a workbookPr of its own', () => {
    const wb = WorkbookPart.parse(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"></x:workbook>`,
    );
    wb.setDateSystem(1904);
    wb.setViews([{ tabRatio: 750 }]);
    expect(wb.serialize()).toBe(
      `<x:workbook xmlns:x="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}">` +
        '<x:workbookPr date1904="1"/><x:bookViews><x:workbookView tabRatio="750"/></x:bookViews>' +
        '</x:workbook>',
    );
  });

  it('takes the whole of bookViews off when no window is left', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="1"/><workbookView xWindow="2"/></bookViews>',
    );
    wb.setViews([]);
    expect(wb.serialize()).toBe(`${root}${sheets}</workbook>`);
  });

  it('refuses to take off a bookViews holding what it does not model', () => {
    const wb = bookViews(
      '<bookViews><workbookView xWindow="1"/><extLst/></bookViews>',
    );
    wb.setViews([]);
    expect(() => wb.serialize()).toThrow(/does not model/);
  });

  it('refuses a window picking a tab the workbook has not got', () => {
    const wb = WorkbookPart.parse(
      `${root}<bookViews><workbookView activeTab="9"/></bookViews>` +
        '<sheets><sheet name="A" r:id="rId1"/></sheets></workbook>',
    );
    wb.setViews([{ activeTab: 1 }]);
    expect(() => wb.serialize()).toThrow(
      /window 0 picks tab 1, and the workbook has 1 sheet:/,
    );
    // What the file already says is let through, and so is a tab the
    // workbook has.
    wb.setViews([{ activeTab: 9 }]);
    expect(wb.serialize()).toBeUndefined();
    wb.addSheet('B', 'rId2');
    wb.setViews([{ activeTab: 1 }]);
    expect(wb.serialize()).toContain('<workbookView activeTab="1"/>');
    wb.setViews([{ activeTab: 5 }]);
    expect(() => wb.serialize()).toThrow(
      /window 0 picks tab 5, and the workbook has 2 sheets:/,
    );
  });
});

describe('a window written with a prefix of its own', () => {
  const W = `xmlns:w="${NS_MAIN}"`;

  it('is found and changed where it stands, not written again', () => {
    const wb = WorkbookPart.parse(
      `${root}<bookViews><w:workbookView ${W} xWindow="1" windowWidth="900"/></bookViews>` +
        '<sheets><sheet name="A" r:id="rId1"/></sheets></workbook>',
    );
    expect(wb.views).toEqual([expect.objectContaining({ x: 1, width: 900 })]);
    expect(wb.windows).toBe(1);
    wb.setViews([{ ...wb.views[0]!, activeTab: 0 }]);
    expect(wb.serialize()).toBe(
      `${root}<bookViews><w:workbookView ${W} xWindow="1" windowWidth="900" activeTab="0"/></bookViews>` +
        '<sheets><sheet name="A" r:id="rId1"/></sheets></workbook>',
    );
  });

  it('is found under a bookViews with a prefix of its own', () => {
    const wb = WorkbookPart.parse(
      `${root}<w:bookViews ${W}><w:workbookView xWindow="2"/></w:bookViews>` +
        '<sheets/></workbook>',
    );
    expect(wb.views).toEqual([expect.objectContaining({ x: 2 })]);
    wb.setViews([{ x: 3 }]);
    expect(wb.serialize()).toBe(
      `${root}<w:bookViews ${W}><w:workbookView xWindow="3"/></w:bookViews>` +
        '<sheets/></workbook>',
    );
  });
});

describe('the names a workbook gives formulas', () => {
  const sheets =
    '<sheets><sheet name="A" r:id="rId1"/><sheet name="B" r:id="rId2"/></sheets>';
  const part = (names: string) =>
    WorkbookPart.parse(
      `${root}${sheets}<definedNames>${names}</definedNames></workbook>`,
    );

  it('reads what the file says, and leaves Excel’s own names out', () => {
    const wb = part(
      '<definedName name="rate">0.07</definedName>' +
        '<definedName name="block" localSheetId="1" hidden="1">B!$A$1:$B$2</definedName>' +
        '<definedName name="_xlnm.Print_Area" localSheetId="0">A!$A$1</definedName>' +
        '<definedName name="stray" localSheetId="9">A!$A$1</definedName>' +
        '<other/>',
    );
    expect(wb.definedNameList).toEqual([
      { name: 'rate', formula: '0.07', sheet: undefined, hidden: false },
      { name: 'block', formula: 'B!$A$1:$B$2', sheet: 'B', hidden: true },
      // A name of a sheet that is not there belongs to no sheet here.
      { name: 'stray', formula: 'A!$A$1', sheet: undefined, hidden: false },
    ]);
  });

  it('changes a name where it stands and keeps what it does not model', () => {
    const wb = part(
      '<definedName name="rate" comment="why" xml:space="preserve">0.07</definedName>',
    );
    wb.setDefinedName('rate', undefined, '0.08');
    expect(wb.serialize()).toContain(
      '<definedName name="rate" comment="why" xml:space="preserve">0.08</definedName>',
    );
    expect(wb.definedNameList[0]).toEqual({
      name: 'rate',
      formula: '0.08',
      sheet: undefined,
      hidden: false,
    });
  });

  it('spells a name anew, hides it, and takes it out', () => {
    const wb = part('<definedName name="rate">0.07</definedName>');
    wb.setDefinedName('RATE', undefined, '0.08', true);
    expect(wb.serialize()).toContain(
      '<definedName name="RATE" hidden="1">0.08</definedName>',
    );
    const gone = part('<definedName name="rate">0.07</definedName>');
    gone.setDefinedName('rate', undefined, undefined);
    expect(gone.serialize()).toBe(
      `${root}${sheets}<definedNames></definedNames></workbook>`,
    );
  });

  it('tells a name of a sheet from a name of the workbook', () => {
    const wb = part(
      '<definedName name="n">A!$A$1</definedName>' +
        '<definedName name="n" localSheetId="1">B!$A$1</definedName>',
    );
    wb.setDefinedName('n', 'B', 'B!$A$9');
    expect(wb.serialize()).toContain(
      '<definedName name="n">A!$A$1</definedName>' +
        '<definedName name="n" localSheetId="1">B!$A$9</definedName>',
    );
  });

  it('writes a new name, and makes the element to hold it', () => {
    const wb = part('');
    wb.setDefinedName('rate', undefined, '0.07');
    wb.setDefinedName('shy', 'B', 'B!$A$1', true);
    expect(wb.serialize()).toBe(
      `${root}${sheets}<definedNames>` +
        '<definedName name="rate">0.07</definedName>' +
        '<definedName name="shy" localSheetId="1" hidden="1">B!$A$1</definedName>' +
        '</definedNames></workbook>',
    );
    const bare = WorkbookPart.parse(`${root}${sheets}</workbook>`);
    bare.setDefinedName('rate', undefined, '0.07');
    expect(bare.serialize()).toBe(
      `${root}${sheets}<definedNames>` +
        '<definedName name="rate">0.07</definedName></definedNames></workbook>',
    );
    // Taking out a name that is not there writes nothing of it.
    const nothing = part('');
    nothing.setDefinedName('gone', undefined, undefined);
    expect(nothing.serialize()).toBe(
      `${root}${sheets}<definedNames></definedNames></workbook>`,
    );
  });

  it('says nothing of a name it was told to take out and never had', () => {
    const wb = part('<definedName name="rate">0.07</definedName>');
    wb.setDefinedName('gone', undefined, undefined);
    // Nor does the workbook count it among the names it holds.
    expect(wb.definedNames()).toEqual(['rate']);
    // A sheet the workbook has not got is no sheet to belong to.
    wb.setDefinedName('n', 'Nope', 'A!$A$1');
    expect(wb.definedNameList).toEqual([
      { name: 'rate', formula: '0.07', sheet: undefined, hidden: false },
      { name: 'n', formula: 'A!$A$1', sheet: undefined, hidden: false },
    ]);
    expect(wb.serialize()).toContain(
      '<definedName name="n">A!$A$1</definedName>',
    );
  });

  it('changes the twin it was named, and leaves the other alone', () => {
    // Excel holds two names differing only in case and opens the file
    // unrepaired (16.115 measured, 2026-12-01), so neither goes.
    const twins = () =>
      part(
        '<definedName name="ab">A!$A$1</definedName>' +
          '<definedName name="AB">A!$A$2</definedName>',
      );
    const named = twins();
    named.setDefinedName('AB', undefined, 'A!$A$3');
    expect(named.serialize()).toBe(
      `${root}${sheets}<definedNames>` +
        '<definedName name="ab">A!$A$1</definedName>' +
        '<definedName name="AB">A!$A$3</definedName></definedNames></workbook>',
    );
    // Spelled a third way, the first of them is the one that changes.
    const neither = twins();
    neither.setDefinedName('Ab', undefined, 'A!$A$4');
    expect(neither.serialize()).toBe(
      `${root}${sheets}<definedNames>` +
        '<definedName name="Ab">A!$A$4</definedName>' +
        '<definedName name="AB">A!$A$2</definedName></definedNames></workbook>',
    );
  });

  it('leaves a name hidden or shown unless it is told', () => {
    const wb = part('<definedName name="shy" hidden="1">0.07</definedName>');
    wb.setDefinedName('shy', undefined, '0.08');
    expect(wb.serialize()).toContain(
      '<definedName name="shy" hidden="1">0.08</definedName>',
    );
    expect(wb.definedNameList[0]!.hidden).toBe(true);
    const shown = part('<definedName name="shy" hidden="1">0.07</definedName>');
    shown.setDefinedName('shy', undefined, '0.08', false);
    expect(shown.serialize()).toContain(
      '<definedName name="shy">0.08</definedName>',
    );
  });

  it('moves a name set in this session with the rows it names', () => {
    const wb = part('');
    wb.setDefinedName('below', undefined, 'A!$A$3');
    // A name on its way out has no formula to move.
    wb.setDefinedName('gone', undefined, undefined);
    wb.mapDefinedNames((formula) => formula.replace('$A$3', '$A$4'));
    expect(wb.definedNameList[0]!.formula).toBe('A!$A$4');
    expect(wb.serialize()).toContain(
      '<definedName name="below">A!$A$4</definedName>',
    );
  });
});
