import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { Workbook } from './workbook';

/** A workbook of these sheets, each with a number in `A1`. */
function book(...names: string[]): Workbook {
  const wb = new Workbook();
  names.forEach((name, at) => {
    wb.addSheet(name).cell('A1').value = 10 ** at;
  });
  return wb;
}

const names = (wb: Workbook) => wb.sheets.map((sheet) => sheet.name);

async function textOf(bytes: Uint8Array, part: string): Promise<string> {
  const pkg = await OpcPackage.open(bytes);
  expect(await pkg.check()).toEqual([]);
  return utf8Decode(await pkg.read(part));
}

/** The workbook's file with its workbook part written over. */
async function edited(
  wb: Workbook,
  change: (text: string) => string,
): Promise<Workbook> {
  const pkg = await OpcPackage.open(await wb.write());
  const text = utf8Decode(await pkg.read('/xl/workbook.xml'));
  const now = change(text);
  expect(now).not.toBe(text);
  pkg.setPart('/xl/workbook.xml', utf8Encode(now));
  return Workbook.read(await pkg.write());
}

describe('moving a sheet', () => {
  it('puts it where it is told, in a new workbook and in a file', async () => {
    for (const wb of [
      book('Aa', 'Bb', 'Cc'),
      await Workbook.read(await book('Aa', 'Bb', 'Cc').write()),
    ]) {
      wb.moveSheet('cc', 0);
      expect(names(wb)).toEqual(['Cc', 'Aa', 'Bb']);
      wb.moveSheet('Aa', 2);
      wb.addSheet('Dd').cell('A1').value = 1000;
      wb.moveSheet('Dd', 1);
      const back = await Workbook.read(await wb.write());
      expect(names(back)).toEqual(['Cc', 'Dd', 'Bb', 'Aa']);
      expect(back.sheets.map((sheet) => sheet.cell('A1').value)).toMatchObject(
        [100, 1000, 10, 1].map((value) => ({ value })),
      );
    }
  });

  it('leaves the file as it is when the sheet already stands there', async () => {
    const bytes = await book('Aa', 'Bb').write();
    const wb = await Workbook.read(bytes);
    wb.moveSheet('Bb', 1);
    expect(await wb.write()).toEqual(bytes);
  });

  it('says which places there are', () => {
    const wb = book('Aa', 'Bb');
    for (const to of [-1, 2, 0.5, Number.NaN])
      expect(() => wb.moveSheet('Aa', to)).toThrow(/from 0 to 1, not/);
    expect(() => wb.moveSheet('Nope', 0)).toThrow(XcellError);
    const one = book('Aa');
    one.moveSheet('Aa', 0);
    expect(names(one)).toEqual(['Aa']);
  });

  it('carries the names of a sheet and the tab a window has picked', async () => {
    const made = book('Aa', 'Bb', 'Cc');
    made.setName('wide', 'Aa!$A$1');
    made.setName('local', 'Aa!$B$1', { sheet: 'Aa' });
    made.setName('local', 'Cc!$B$1', { sheet: 'Cc' });
    made.sheet('Cc')!.setPageSetup({ printArea: 'A1:B2' });
    made.views = [{ activeTab: 2 }, {}];
    const wb = await Workbook.read(await made.write());
    // One set here, waiting to be written, goes along as well.
    wb.setName('fresh', 'Bb!$A$1', { sheet: 'Bb' });
    wb.sheet('Aa')!.setPageSetup({ printArea: 'A1:C3' });
    const copy = wb.copySheet('Cc');
    wb.moveSheet(copy.name, 0);
    wb.moveSheet('Aa', 3);
    wb.sheet('Bb')!.state = 'hidden';
    const back = await Workbook.read(await wb.write());
    expect(names(back)).toEqual(['Cc (2)', 'Bb', 'Cc', 'Aa']);
    expect(
      back.names
        .map(({ name, formula, sheet }) => [name, formula, sheet])
        .sort(),
    ).toEqual(
      [
        ['wide', 'Aa!$A$1', undefined],
        ['local', 'Aa!$B$1', 'Aa'],
        ['local', 'Cc!$B$1', 'Cc'],
        ['local', "'Cc (2)'!$B$1", 'Cc (2)'],
        ['fresh', 'Bb!$A$1', 'Bb'],
      ].sort(),
    );
    expect(back.sheets.map((sheet) => sheet.pageSetup.printArea)).toEqual([
      'A1:B2',
      undefined,
      'A1:B2',
      'A1:C3',
    ]);
    // The second window says nothing: the first tab, whichever it is.
    expect(back.views.map((view) => view.activeTab)).toEqual([2, undefined]);
  });

  it('keeps what stands between the sheets of the file', async () => {
    const wb = await edited(book('Aa', 'Bb', 'Cc'), (text) =>
      text.replace(
        /(<sheet [^>]*name="Bb")/u,
        '<!-- here -->$1 state="hidden"',
      ),
    );
    wb.removeSheet('Aa');
    wb.moveSheet('Cc', 0);
    wb.sheet('Bb')!.state = 'visible';
    wb.sheet('Cc')!.name = 'Last';
    const text = await textOf(await wb.write(), '/xl/workbook.xml');
    expect(
      /<sheets>.*<\/sheets>/u
        .exec(text)![0]
        .replace(/ (?:sheetId|r:id)="[^"]*"/gu, ''),
    ).toBe(
      '<sheets><sheet name="Last"/><!-- here --><sheet name="Bb"/></sheets>',
    );
  });

  it('keeps the window on the sheet the file has picked', async () => {
    const made = book('Aa', 'Bb', 'Cc');
    made.sheet('Aa')!.views = [{ selected: true }];
    for (const windows of [
      '',
      '<bookViews><workbookView xWindow="7"/></bookViews>',
    ]) {
      const open = () =>
        edited(made, (text) =>
          text.replace(/<bookViews>.*<\/bookViews>/u, windows),
        );
      const wb = await open();
      wb.moveSheet('Aa', 1);
      // Otherwise Excel opens `Bb` with `Aa` picked beside it, and what is
      // typed into the one goes into both.
      const back = await Workbook.read(await wb.write());
      expect(back.views.map((view) => view.activeTab)).toEqual([1]);
      expect(back.views[0]!.x).toBe(windows === '' ? undefined : 7);
      // A sheet that stays first needs nothing said.
      const other = await open();
      other.moveSheet('Cc', 1);
      expect(other.views).toEqual((await open()).views);
    }
  });

  it('asks for a new calculation where a span reads other sheets now', async () => {
    const made = book('Aa', 'Bb', 'Cc', 'Dd');
    const formula = (text: string) => {
      made.sheet('Dd')!.cell('B1').value = { kind: 'formula', formula: text };
    };
    const asks = async (name: string, to: number) => {
      const wb = await edited(made, (text) =>
        text.replace(/ fullCalcOnLoad="1"/u, ''),
      );
      wb.moveSheet(name, to);
      const text = await textOf(await wb.write(), '/xl/workbook.xml');
      return text.includes('fullCalcOnLoad="1"');
    };
    // 16.118 works `SUM(Aa:Cc!A1)` out as 101 once `Bb` is out of it.
    formula('SUM(Aa:Cc!A1)');
    expect(await asks('Bb', 3)).toBe(true);
    // None of these reads another sheet than it did.
    for (const text of ['SUM(Aa:Bb!A1)', '[1]Aa:Cc!A1', 'Aa:Gone!A1']) {
      formula(text);
      expect([text, await asks('Dd', 2)]).toEqual([text, false]);
    }
  });

  it('refuses a move that turns a span round', () => {
    const wb = book('Aa', 'Bb', 'Cc');
    wb.setName('all', "SUM('Aa:Cc'!$A$1)");
    expect(() => wb.moveSheet('Aa', 2)).toThrow(WriteError);
    expect(() => wb.moveSheet('Cc', 0)).toThrow(
      /cannot move sheet "Cc": a reference spanning sheets would run from its last/,
    );
    expect(names(wb)).toEqual(['Aa', 'Bb', 'Cc']);
    wb.moveSheet('Bb', 0);
    expect(names(wb)).toEqual(['Bb', 'Aa', 'Cc']);
  });
});
