import { describe, expect, it } from 'vitest';

import { Workbook } from './index';

const FULL = {
  margins: {
    left: 0.1,
    right: 0.2,
    top: 0.3,
    bottom: 0.4,
    header: 0.5,
    footer: 0.6,
  },
  orientation: 'landscape',
  paperSize: 9,
  scale: 80,
  fitToPage: true,
  fitToWidth: 2,
  fitToHeight: 3,
  pageOrder: 'overThenDown',
  blackAndWhite: true,
  draft: true,
  firstPageNumber: 7,
  useFirstPageNumber: true,
  copies: 4,
  horizontalDpi: 300,
  verticalDpi: 600,
  // A whole assignment leaves this one alone; see its own test below.
  usePrinterDefaults: true,
  cellComments: 'asDisplayed',
  errors: 'NA',
  horizontalCentered: true,
  verticalCentered: true,
  showRowColHeaders: true,
  showGridLines: true,
  printArea: 'A1:B2',
  printTitlesRow: '1:1',
  printTitlesColumn: 'A:A',
} as const;

describe('a whole page setup at once', () => {
  it('takes every field, and gives every one back', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup = { ...FULL };
    expect({ ...ws.pageSetup, margins: { ...ws.pageSetup.margins } }).toEqual(
      FULL,
    );
  });

  it('takes one side of the margins and the titles at a time', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup = { margins: { left: 0.1 }, printTitlesRow: '1:1' };
    expect(ws.pageSetup.margins.left).toBe(0.1);
    // The sides left out are Excel's defaults again.
    expect(ws.pageSetup.margins.right).toBe(0.7);
    expect(ws.pageSetup.printTitlesRow).toBe('1:1');
    expect(ws.pageSetup.printTitlesColumn).toBeUndefined();
    ws.pageSetup = { printTitlesColumn: 'A:A' };
    expect(ws.pageSetup.printTitlesRow).toBeUndefined();
    expect(ws.pageSetup.printTitlesColumn).toBe('A:A');
  });

  it('spells the comments as ExcelJS does, both ways', () => {
    const ws = new Workbook().addWorksheet('S');
    for (const comments of ['asDisplayed', 'atEnd'] as const) {
      ws.pageSetup.cellComments = comments;
      expect(ws.pageSetup.cellComments).toBe(comments);
    }
    ws.pageSetup.cellComments = 'None';
    // The file spells it `none`; ExcelJS leaves the attribute out, which
    // means the same thing.
    expect(ws.core.pageSetup.cellComments).toBe('none');
    expect(ws.pageSetup.cellComments).toBe('None');
    ws.pageSetup.cellComments = 'atEnd';
    ws.pageSetup.cellComments = undefined;
    expect(ws.pageSetup.cellComments).toBe('None');
  });
});

describe('a whole set of headers and footers at once', () => {
  it('switches the first and even pages on with their texts', async () => {
    // Giving a text one at a time turns the flag on; giving the whole
    // set must do the same, or the file holds a header Excel never
    // shows (ExcelJS writes exactly that one).
    const wb = new Workbook();
    for (const [name, ws] of [
      ['assigned', wb.addWorksheet('assigned')],
      [
        'made with',
        wb.addWorksheet('made with', {
          headerFooter: { firstHeader: 'First', evenFooter: 'Even' },
        }),
      ],
    ] as const) {
      if (name === 'assigned')
        ws.headerFooter = { firstHeader: 'First', evenFooter: 'Even' };
      ws.getCell('A1').value = 1;
    }
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    for (const name of ['assigned', 'made with']) {
      const back = read.getWorksheet(name)!;
      expect([back.headerFooter.differentFirst, name]).toEqual([true, name]);
      expect([back.headerFooter.differentOddEven, name]).toEqual([true, name]);
      expect(back.headerFooter.firstHeader).toBe('First');
      expect(back.headerFooter.evenFooter).toBe('Even');
    }
  });

  it('leaves the switches off when nothing asks for them', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.headerFooter = { firstHeader: 'F', differentFirst: false };
    expect(ws.headerFooter.differentFirst).toBe(false);
    ws.headerFooter.differentOddEven = true;
    ws.headerFooter = { oddHeader: 'H' };
    expect(ws.headerFooter.differentOddEven).toBe(false);
  });
});

describe('a setting that is handed back and forth', () => {
  it('can be handed straight to another sheet', async () => {
    // Everything a sheet reads back must be something a sheet can be
    // given, or copying the printing between two quietly changes it.
    const wb = new Workbook();
    const full = wb.addWorksheet('full');
    full.pageSetup = { ...FULL };
    full.headerFooter = { oddHeader: 'H', differentFirst: true };
    for (const from of [wb.addWorksheet('fresh'), full]) {
      const to = wb.addWorksheet(`copy of ${from.name}`);
      to.pageSetup = { ...from.pageSetup };
      to.headerFooter = { ...from.headerFooter };
      expect({ ...to.pageSetup, margins: { ...to.pageSetup.margins } }).toEqual(
        { ...from.pageSetup, margins: { ...from.pageSetup.margins } },
      );
      expect({ ...to.headerFooter }).toEqual({ ...from.headerFooter });
    }
    const read = new Workbook();
    await read.xlsx.load(await wb.xlsx.writeBuffer());
    const back = read.getWorksheet('full')!;
    const to = read.getWorksheet('fresh')!;
    to.pageSetup = { ...back.pageSetup };
    to.headerFooter = { ...back.headerFooter };
    expect({ ...to.pageSetup, margins: { ...to.pageSetup.margins } }).toEqual({
      ...back.pageSetup,
      margins: { ...back.pageSetup.margins },
    });
  });

  it('takes a setting given as nothing as one not given', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup = { paperSize: null, orientation: 'landscape' } as never;
    expect(ws.pageSetup.paperSize).toBeUndefined();
    expect(ws.pageSetup.orientation).toBe('landscape');
    ws.headerFooter = { oddHeader: null, oddFooter: 'F' };
    expect(ws.headerFooter.oddHeader).toBeNull();
    expect(ws.headerFooter.oddFooter).toBe('F');
    // ExcelJS's own object carries `rowBreaks: null`, and copying one
    // over must not fail on it.
    ws.pageSetup = { rowBreaks: null, colBreaks: null } as never;
    expect(ws.pageSetup.orientation).toBe('portrait');
  });

  it('takes what ExcelJS puts in its own object for "not set"', () => {
    // `compatWs.pageSetup = exceljsWs.pageSetup` is how printing gets
    // copied over, and ExcelJS's object carries all of these. The two
    // resolutions are the last `unsignedInt`, which is what ExcelJS
    // writes into every sheet it saves and what it means by "none".
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup = {
      horizontalDpi: 4294967295,
      verticalDpi: 4294967295,
      rowBreaks: null,
      colBreaks: null,
      copies: 1,
      useFirstPageNumber: false,
      usePrinterDefaults: false,
      orientation: 'landscape',
    } as never;
    expect(ws.pageSetup.orientation).toBe('landscape');
    expect(ws.pageSetup.horizontalDpi).toBe(4294967295);
    expect(ws.pageSetup.firstPageNumber).toBeUndefined();
    ws.headerFooter = { scaleWithDoc: true, alignWithMargins: true } as never;
    // Breaks given as anything but ExcelJS's "nothing" are refused: it
    // never writes a `<brk>` from them, so taking them would drop them.
    expect(() => {
      ws.pageSetup = { rowBreaks: [{ id: 4 }] } as never;
    }).toThrow(/`rowBreaks`/);
  });

  it('refuses a margin that is no side of the page', () => {
    const ws = new Workbook().addWorksheet('S');
    ws.pageSetup.margins.bottom = 0.4;
    expect(() => {
      ws.pageSetup = { margins: { botom: 0.2 } } as never;
    }).toThrow(/a page margin is one of/);
    expect(() => {
      ws.pageSetup.margins = { botom: 0.2 } as never;
    }).toThrow(/a page margin is one of/);
    // The one that was there is untouched.
    expect(ws.pageSetup.margins.bottom).toBe(0.4);
  });

  it('refuses a setting it would otherwise drop', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(() => {
      ws.pageSetup = {
        colBreaks: [{ id: 2 }],
        orientation: 'landscape',
      } as never;
    }).toThrow(/`colBreaks`/);
    expect(ws.pageSetup.orientation).toBe('portrait');
    expect(() => {
      ws.headerFooter = { scaleWithDoc: false } as never;
    }).toThrow(/`scaleWithDoc`/);
    expect(() =>
      new Workbook().addWorksheet('S', {
        pageSetup: { rowBreaks: [{ id: 4 }] },
      } as never),
    ).toThrow(/`rowBreaks`/);
  });

  it('counts the first page from the flag the file holds', () => {
    const ws = new Workbook().addWorksheet('S');
    expect(ws.pageSetup.useFirstPageNumber).toBe(false);
    // Turning the flag on with no number given starts at page one.
    ws.pageSetup.useFirstPageNumber = true;
    expect(ws.pageSetup.firstPageNumber).toBe(1);
    ws.pageSetup.firstPageNumber = 7;
    expect(ws.pageSetup.useFirstPageNumber).toBe(true);
    // On again leaves the number the sheet already starts at.
    ws.pageSetup.useFirstPageNumber = true;
    expect(ws.pageSetup.firstPageNumber).toBe(7);
    // Off takes the number away: the file's flag is what says to use it.
    ws.pageSetup.useFirstPageNumber = false;
    expect(ws.pageSetup.firstPageNumber).toBeUndefined();
    expect(() => {
      ws.pageSetup.useFirstPageNumber = 'yes' as never;
    }).toThrow(/useFirstPageNumber must be true or false/);
    // A whole setup honours the flag too, which ExcelJS ignores there.
    ws.pageSetup = { firstPageNumber: 7, useFirstPageNumber: false };
    expect(ws.pageSetup.firstPageNumber).toBeUndefined();
    ws.pageSetup = { useFirstPageNumber: true };
    expect(ws.pageSetup.firstPageNumber).toBe(1);
    ws.pageSetup = { firstPageNumber: 7, useFirstPageNumber: true };
    expect(ws.pageSetup.firstPageNumber).toBe(7);
  });

  it("has the printer's own settings on unless the file says not to", () => {
    const ws = new Workbook().addWorksheet('S');
    expect(ws.pageSetup.usePrinterDefaults).toBe(true);
    ws.pageSetup.usePrinterDefaults = false;
    expect(ws.pageSetup.usePrinterDefaults).toBe(false);
    ws.pageSetup.usePrinterDefaults = true;
    expect(ws.pageSetup.usePrinterDefaults).toBe(true);
    // A whole assignment leaves this one exactly as it was, whatever it
    // says: ExcelJS reads a file with no such attribute as `false` and never
    // means it, so taking that for an answer would turn off what the
    // source file never did — and putting it back to Excel's default
    // would throw away a sheet's own `usePrinterDefaults="0"`.
    ws.pageSetup.usePrinterDefaults = false;
    ws.pageSetup = { usePrinterDefaults: false, orientation: 'landscape' };
    expect(ws.pageSetup.usePrinterDefaults).toBe(false);
    ws.pageSetup = { usePrinterDefaults: true };
    expect(ws.pageSetup.usePrinterDefaults).toBe(false);
    // A value that is no flag is still refused there.
    expect(() => {
      ws.pageSetup = { copies: 2, usePrinterDefaults: 'bad' } as never;
    }).toThrow(/usePrinterDefaults must be true or false/);
    expect(ws.pageSetup.copies).toBe(1);
  });
});

describe('a whole set of headers and footers at once', () => {
  it('takes every field, and gives every one back', () => {
    const ws = new Workbook().addWorksheet('S');
    const all = {
      oddHeader: 'oh',
      oddFooter: 'of',
      evenHeader: 'eh',
      evenFooter: 'ef',
      firstHeader: 'fh',
      firstFooter: 'ff',
      differentOddEven: true,
      differentFirst: true,
    };
    ws.headerFooter = { ...all };
    expect({ ...ws.headerFooter }).toEqual(all);
    ws.headerFooter.differentOddEven = false;
    ws.headerFooter.differentFirst = false;
    expect(ws.headerFooter.differentOddEven).toBe(false);
    expect(ws.headerFooter.differentFirst).toBe(false);
  });
});
