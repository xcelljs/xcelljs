import type { Worksheet } from './worksheet';

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { MAX_HYPERLINKS } from '../codec/hyperlinks';
import { columnName } from '../model/address';
import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { utf8Decode, utf8Encode } from '../util/bytes';
import { WriteError, XcellError } from '../util/errors';
import { FALLBACK_COLUMN_WIDTH } from './column';
import { Workbook } from './workbook';

const FIXTURE = new URL(
  '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
  import.meta.url,
);

function workbook() {
  const wb = new Workbook();
  const data = wb.addSheet('Data');
  const other = wb.addSheet('Other');
  for (let r = 1; r <= 12; r++) data.cell(r, 1).value = r;
  return { wb, data, other };
}

/** A sheet's part, for shapes only a file holds. */
function partOf(wb: Workbook, name: string) {
  return wb.document.sheet(name)!.worksheet!;
}

async function xml(wb: Workbook, part: string): Promise<string> {
  return utf8Decode(await (await OpcPackage.open(await wb.write())).read(part));
}

describe('inserting and deleting rows', () => {
  it('moves cells, row properties and formulas on every sheet', async () => {
    const { wb, data, other } = workbook();
    data.row(6).height = 30;
    data.cell('C1').formula = 'SUM(A3:A6)';
    data.cell('C12').formula = 'A5+Other!A5';
    other.cell('A1').formula = "SUM(Data!A5:A9)+'Data'!A4";
    data.insertRows(3, 2);
    expect(data.cell('A3').value).toEqual({ kind: 'empty' });
    expect(data.cell('A5').value).toEqual({ kind: 'number', value: 3 });
    expect(data.row(8).height).toBe(30);
    expect(data.cell('C1').formula).toBe('SUM(A5:A8)');
    expect(data.cell('C14').formula).toBe('A7+Other!A5');
    expect(other.cell('A1').formula).toBe("SUM(Data!A7:A11)+'Data'!A6");
    data.deleteRows(5, 2);
    expect(data.cell('A5').value).toEqual({ kind: 'number', value: 5 });
    expect(data.cell('C1').formula).toBe('SUM(A5:A6)');
    expect(other.cell('A1').formula).toBe("SUM(Data!A5:A9)+'Data'!#REF!");
    // Formulas must be recalculated: their results may have changed.
    expect(await xml(wb, '/xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  });

  it('moves merges, the autofilter and defined names', async () => {
    const { wb, data } = workbook();
    data.merge('C2:D3');
    data.merge('C5:D6');
    data.merge('E4:F5');
    data.autoFilter = 'A1:B10';
    data.setPageSetup({ printArea: 'A1:D12', printTitles: { rows: '2:3' } });
    data.insertRows(3, 2);
    expect(data.autoFilter).toBe('A1:B12');
    expect(data.pageSetup.printArea).toBe('A1:D14');
    expect(data.pageSetup.printTitles).toEqual({ rows: '2:5' });
    expect(data.cell('C2').merge).toBe('C2:D5');
    expect(data.cell('C7').merge).toBe('C7:D8');
    data.deleteRows(6, 2);
    // E6:F7 was deleted whole; C7:D8 lost a row and spans two cells.
    expect(data.cell('E6').merge).toBeUndefined();
    expect(data.cell('C6').merge).toBe('C6:D6');
    // Print titles and area deleted whole read as Excel leaves them.
    const titled = workbook();
    titled.data.setPageSetup({
      printArea: 'A3:D4',
      printTitles: { rows: '3:4' },
    });
    titled.data.deleteRows(3, 2);
    expect(titled.data.pageSetup).toMatchObject({
      printArea: '#REF!',
      printTitles: {},
    });
    expect(await xml(titled.wb, '/xl/workbook.xml')).toContain(
      '<definedName name="_xlnm.Print_Titles" localSheetId="0">Data!#REF!</definedName>',
    );
    const sheet = await xml(wb, '/xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<autoFilter ref="A1:B10"/>');
    expect(await xml(wb, '/xl/workbook.xml')).toContain(
      '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Data!$A$1:$B$10</definedName>',
    );
    // An autofilter deleted entirely goes, with its hidden name.
    data.deleteRows(1, 10);
    expect(data.autoFilter).toBeUndefined();
    expect(await xml(wb, '/xl/workbook.xml')).not.toContain('_FilterDatabase');
  });

  it('expands shared formulas and moves array formulas', async () => {
    const { wb, data, other } = workbook();
    data.cell('J1').value = { kind: 'formula', formula: 'A1*2' };
    data.shareFormula('J1', 'J1:J4');
    data.cell('L1').value = {
      kind: 'formula',
      formula: 'SUM(A1:A3*2)',
      array: { ref: 'L1:L2' },
    };
    other.cell('A1').value = { kind: 'formula', formula: 'Data!A1' };
    other.shareFormula('A1', 'A1:A2');
    other.cell('B1').value = { kind: 'formula', formula: 'C1' };
    other.shareFormula('B1', 'B1:B2');
    // A member whose anchor is missing stays as it is. Only a file holds
    // that shape: `shareFormula` writes the anchor and its members in one.
    partOf(wb, 'Other').setCell(1, 4, {
      kind: 'formula',
      formula: '',
      shared: { index: 7 },
    });
    data.insertRows(3);
    expect([1, 2, 4, 5].map((r) => data.cell(r, 10).value)).toEqual([
      { kind: 'formula', formula: 'A1*2' },
      { kind: 'formula', formula: 'A2*2' },
      { kind: 'formula', formula: 'A4*2' },
      { kind: 'formula', formula: 'A5*2' },
    ]);
    expect(data.cell('L1').value).toEqual({
      kind: 'formula',
      formula: 'SUM(A1:A4*2)',
      array: { ref: 'L1:L2' },
    });
    expect(other.cell('A2').value).toEqual({
      kind: 'formula',
      formula: 'Data!A2',
    });
    // Once one group mentions the sheet, all of that sheet's are expanded.
    expect(other.cell('B2').value).toEqual({ kind: 'formula', formula: 'C2' });
    expect(other.cell('D1').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 7 },
    });
    // An array formula moves with its range; deleted, it goes.
    data.cell('L9').value = {
      kind: 'formula',
      formula: 'A1',
      array: { ref: 'L9:L10' },
    };
    data.insertRows(1);
    expect(data.cell('L2').value).toMatchObject({ array: { ref: 'L2:L3' } });
    expect(data.cell('L10').value).toMatchObject({ array: { ref: 'L10:L11' } });
    data.deleteRows(10, 2);
    expect(data.cell('L10').value).toEqual({ kind: 'empty' });
    // Legacy array formulas cannot be cut; dynamic ones move.
    expect(() => data.insertRows(3)).toThrow(/part of the array formula L2:L3/);
    expect(() => data.deleteRows(3)).toThrow(/part of the array formula L2:L3/);
    data.deleteRows(1, 3);
    data.cell('M5').value = {
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(A1:A3)',
      array: { ref: 'M5:M7' },
      dynamic: true,
    };
    data.insertRows(6);
    expect(data.cell('M5').value).toMatchObject({ array: { ref: 'M5:M8' } });
    expect(await xml(wb, '/xl/worksheets/sheet1.xml')).toContain(
      '<f t="array" ref="M5:M8">',
    );
  });

  it('refuses what cannot follow yet, changing nothing', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    const report = wb.sheets[0]!;
    // The chart on Report draws Report's cells, and follows them.
    report.insertRows(1);
    const chart = await xml(wb, '/xl/charts/chart1.xml');
    expect(chart).toContain('<c:f>Report!$A$3:$A$5</c:f>');
    expect(chart).toContain('<c:f>Report!$B$3:$B$5</c:f>');
    const { wb: plain, data } = workbook();
    data.cell('Z1').value = 1;
    expect(() => wb.sheets[1]!.insertRows(1)).not.toThrow();
    void plain;
    // A reference spanning sheets cannot move.
    const span = workbook();
    span.other.cell('A1').formula = 'SUM(Data:Other!A5)';
    expect(() => span.data.insertRows(1)).toThrow(/across sheets/);
    expect(span.data.cell('A1').value).toEqual({ kind: 'number', value: 1 });
    // Nor one in a defined name.
    const named = workbook();
    named.data.setPageSetup({ printArea: 'A1:B2' });
    // Pushing a cell past the last row.
    const full = workbook();
    full.data.cell(1_048_576, 1).value = 1;
    expect(() => full.data.insertRows(1)).toThrow(/push row 1048576 past/);
    expect(() => full.data.insertRows(1_048_576)).toThrow(
      /push row 1048576 past/,
    );
    // Rows inserted below every cell push nothing off, nor does a row with
    // no cells.
    const low = workbook();
    low.data.row(1_048_576).height = 20;
    low.data.insertRows(1_048_570, 10);
    expect(low.data.cell('A12').value).toEqual({ kind: 'number', value: 12 });
  });

  /**
   * The rules and links of the Excel check (Excel 16.114, 2026-11-11): the
   * same workbook edited by Excel (rows 3:4 inserted, rows 4:5 deleted) and
   * by xcelljs, then read cell by cell in Excel, gave the same links, rule
   * ranges and formulas. On insert Excel also copies the row above's rules
   * into the new rows (F3:F4 here); xcelljs inserts blank rows.
   */
  async function rulesWorkbook() {
    const { wb, data, other } = workbook();
    data.cell('B2').hyperlink = { url: 'https://a.example/2' };
    data.cell('B4').hyperlink = { location: 'Data!A5' };
    data.cell('B5').hyperlink = { location: "'Other'!A5" };
    data.cell('B7').hyperlink = { location: 'Data!A9' };
    data.cell('B9').hyperlink = { url: 'https://a.example/9', location: 'f' };
    const custom = (formula1: string) =>
      ({ type: 'custom', formula1 }) as const;
    data.addDataValidation('C2:C3', {
      type: 'whole',
      operator: 'greaterThan',
      formula1: 'A2',
    });
    data.addDataValidation('C4:C10', custom('A4>0'));
    data.addDataValidation(['D4:D5', 'E8:E9'], custom('AND(D4>0,$A$5>0,A4>1)'));
    data.addDataValidation('F5:F6', { type: 'list', formula1: '$A$1:$A$6' });
    data.addDataValidation('F2', custom('A1<9'));
    data.addDataValidation('G4:G5', custom('G4<>1'));
    const bold = { font: { bold: true } };
    const expression = (formula: string) =>
      ({ type: 'expression', formula, style: bold }) as const;
    data.addConditionalFormat('H2:H10', expression('A2>3'));
    data.addConditionalFormat('I4:I10', expression('A4>3'));
    data.addConditionalFormat(['J4:J5', 'K8:K9'], expression('A4>$A$6'));
    data.addConditionalFormat('L2:L10', {
      type: 'cellIs',
      operator: 'between',
      formula1: '$A$5',
      formula2: 'A7',
      style: bold,
    });
    data.addConditionalFormat('M4:M5', expression('M4=1'));
    other.addDataValidation('A1', { type: 'list', formula1: 'Data!$A$4:$A$8' });
    other.addDataValidation('A2:A3', custom('Data!A5>0'));
    other.addConditionalFormat('B1:B3', expression('Data!$A5>0'));
    const read = await Workbook.read(await wb.write());
    return { wb: read, data: read.sheets[0]!, other: read.sheets[1]! };
  }

  function rules(ws: Worksheet): string[] {
    const links = [];
    for (let r = 1; r <= 14; r++) {
      const link = ws.cell(`B${r}`).hyperlink;
      if (link) links.push(`B${r} ${link.url ?? ''} ${link.location ?? ''}`);
    }
    return [
      ...links,
      ...ws.dataValidations.map(
        (v) => `DV ${v.ranges.join(' ')} ${'formula1' in v ? v.formula1 : ''}`,
      ),
      ...ws.conditionalFormats.map(
        (f) =>
          `CF ${f.ranges.join(' ')} ${[
            'formula' in f ? f.formula : undefined,
            'formula1' in f ? f.formula1 : undefined,
            'formula2' in f ? f.formula2 : undefined,
          ]
            .filter((x) => x !== undefined)
            .join(' ')}`,
      ),
    ];
  }

  it('moves hyperlinks, data validations and conditional formats as Excel does', async () => {
    const inserted = await rulesWorkbook();
    inserted.data.insertRows(3, 2);
    expect(rules(inserted.data)).toEqual([
      'B2 https://a.example/2 ',
      // A link's place in the workbook is text, and stays.
      'B6  Data!A5',
      "B7  'Other'!A5",
      'B9  Data!A9',
      'B11 https://a.example/9 f',
      'DV C2:C5 A2',
      'DV C6:C12 A6>0',
      'DV D6:D7 E10:E11 AND(D6>0,$A$7>0,A6>1)',
      'DV F7:F8 $A$1:$A$8',
      'DV F2 A1<9',
      'DV G6:G7 G6<>1',
      'CF H2:H12 A2>3',
      'CF I6:I12 A6>3',
      'CF J6:J7 K10:K11 A6>$A$8',
      // The new rows read on from L2, and L5 on as before: two rules.
      'CF L2:L4 $A$7 A9',
      'CF L5:L12 $A$7 A10',
      'CF M6:M7 M6=1',
    ]);
    expect(rules(inserted.other)).toEqual([
      'DV A1 Data!$A$6:$A$10',
      'DV A2:A3 Data!A7>0',
      'CF B1:B3 Data!$A7>0',
    ]);
    const deleted = await rulesWorkbook();
    deleted.data.deleteRows(4, 2);
    expect(rules(deleted.data)).toEqual([
      'B2 https://a.example/2 ',
      'B5  Data!A9',
      'B7 https://a.example/9 f',
      'DV C2:C3 A2',
      // Its top-left cell went: the rule counts from the next one.
      'DV C4:C8 A4>0',
      'DV E6:E7 AND(E6>0,#REF!>0,B6>1)',
      'DV F4 $A$1:$A$4',
      'DV F2 A1<9',
      'CF H2:H8 A2>3',
      'CF I4:I8 A4>3',
      'CF K6:K7 B6>$A$4',
      'CF L2:L3 #REF! A5',
      'CF L4:L8 #REF! A9',
    ]);
    // A rule whose cells read into the deleted rows from some cells only
    // splits there.
    expect(rules(deleted.other)).toEqual([
      'DV A1 Data!$A$4:$A$6',
      'DV A2 Data!#REF!>0',
      'DV A3 Data!A4>0',
      'CF B1 Data!#REF!>0',
      'CF B2:B3 Data!$A4>0',
    ]);
    // Links whose cells all go take their relationships with them.
    const out = await xml(deleted.wb, '/xl/worksheets/_rels/sheet1.xml.rels');
    expect(out).toContain('https://a.example/9');
    deleted.data.deleteRows(2);
    expect(
      await xml(deleted.wb, '/xl/worksheets/_rels/sheet1.xml.rels'),
    ).not.toContain('https://a.example/2');
    // Priorities stay unique after a split, in the order rules applied.
    const priorities = [
      ...(await xml(deleted.wb, '/xl/worksheets/sheet1.xml')).matchAll(
        /priority="(\d+)"/g,
      ),
    ].map((m) => Number(m[1]));
    expect(priorities).toEqual([1, 2, 3, 4, 5]);
  });

  it('splits an element of several rules as Excel splits one', async () => {
    // Excel cuts the element wherever any of its rules comes to read
    // something else, and puts every rule in every piece (Excel 16.115,
    // 2026-11-20: `B2:B6` reading `B8` and `B9`, a row inserted at 10,
    // comes back as `B2`, `B3` and `B4:B6`).
    const { wb, data } = workbook();
    data.addConditionalFormat('B2:B6', [
      { type: 'expression', formula: 'B8>0', style: { font: { bold: true } } },
      { type: 'expression', formula: 'B9>0', style: { font: { bold: true } } },
    ]);
    const read = await Workbook.read(await wb.write());
    const ws = read.sheets[0]!;
    ws.insertRows(10);
    expect(
      ws.conditionalFormats.map(
        (one) =>
          `${one.ranges.join(' ')} p${one.priority} ${'formula' in one ? one.formula : ''}`,
      ),
    ).toEqual([
      // Each piece reads what Excel's does, and its rules keep the
      // order they applied in; the numbers are xcelljs's own, as they
      // are for a single rule.
      'B2 p1 B8>0',
      'B2 p4 B9>0',
      'B3 p2 B9>0',
      'B3 p5 B11>0',
      'B4:B6 p3 B11>0',
      'B4:B6 p6 B12>0',
    ]);
    // Read back, the pieces are elements of their own, and each moves
    // on from where it is when the sheet is edited again.
    const again = await Workbook.read(await read.write());
    const back = again.sheets[0]!;
    expect(back.conditionalFormats).toHaveLength(6);
    back.insertRows(1);
    expect(
      back.conditionalFormats.map(
        (one) =>
          `${one.ranges.join(' ')} ${'formula' in one ? one.formula : ''}`,
      ),
    ).toEqual([
      'B3 B9>0',
      'B3 B10>0',
      'B4 B10>0',
      'B4 B12>0',
      'B5:B7 B12>0',
      'B5:B7 B13>0',
    ]);
  });

  it('edits rules read from the file again and again', async () => {
    const { wb, data } = workbook();
    data.addDataValidation('C9:C10', { type: 'custom', formula1: 'A9>0' });
    data.addConditionalFormat('B2:B6', {
      type: 'expression',
      formula: 'A5>0',
      style: { font: { bold: true } },
    });
    const read = await Workbook.read(await wb.write());
    const ws = read.sheets[0]!;
    ws.insertRows(1);
    ws.insertRows(1);
    expect(ws.dataValidations).toMatchObject([
      { ranges: ['C11:C12'], formula1: 'A11>0' },
    ]);
    const again = await Workbook.read(await read.write());
    expect(again.sheets[0]!.dataValidations).toMatchObject([
      { ranges: ['C11:C12'], formula1: 'A11>0' },
    ]);
    // A split format keeps one revision id over repeated edits.
    const pkg = await OpcPackage.open(await read.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '<conditionalFormatting sqref="B4:B8">',
          '<conditionalFormatting sqref="B4:B8" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xr:uid="{U}">',
        ),
      ),
    );
    const uid = await Workbook.read(await pkg.write());
    uid.sheets[0]!.deleteRows(6, 2);
    uid.sheets[0]!.insertRows(1);
    const out = await xml(uid, '/xl/worksheets/sheet1.xml');
    expect(out.match(/xr:uid="\{U\}"/g)).toHaveLength(1);
    expect(uid.sheets[0]!.conditionalFormats.map((f) => f.ranges)).toEqual([
      ['B5'],
      ['B6'],
      ['B7'],
    ]);
  });

  it('refuses to drop or copy what it does not model, and lets other sheets be', async () => {
    const { wb } = workbook();
    const pkg = await OpcPackage.open(await wb.write());
    const sheet1 = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    const sheet2 = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    const withData = (extra: string) =>
      sheet1.replace('</sheetData>', `</sheetData>${extra}`);
    for (const extra of [
      '<conditionalFormatting sqref="C2"><cfRule type="expression" priority="1"><formula>TRUE</formula></cfRule><z:meta xmlns:z="urn:z"/></conditionalFormatting>',
      '<conditionalFormatting sqref="C2"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FF000000"/><color rgb="FFFFFFFF"/><z:x xmlns:z="urn:z"/></colorScale></cfRule></conditionalFormatting>',
      '<dataValidations count="1"><dataValidation sqref="C2"><z:meta xmlns:z="urn:z"/></dataValidation></dataValidations>',
      // Below a threshold, ignorable or not.
      '<conditionalFormatting sqref="C2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:z="urn:z" mc:Ignorable="z"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"><z:x/></cfvo><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule></conditionalFormatting>',
    ]) {
      pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(withData(extra)));
      const read = await Workbook.read(await pkg.write());
      expect(() => read.sheets[0]!.deleteRows(2)).toThrow(
        /holds elements xcelljs does not model, which would be lost/,
      );
      read.sheets[0]!.insertRows(1);
    }
    // Inside a formula, rewriting its text would lose it; a formula that
    // stays is no obstacle.
    const held = '<z:meta xmlns:z="urn:z"/>';
    const noted = '<!-- why -->';
    for (const [extra, inside] of [
      [
        `<conditionalFormatting sqref="C2"><cfRule type="expression" priority="1"><formula>A2${held}&gt;0</formula></cfRule></conditionalFormatting>`,
        held,
      ],
      [
        `<dataValidations count="1"><dataValidation type="custom" sqref="C2"><formula1>A2${held}&gt;0</formula1></dataValidation></dataValidations>`,
        held,
      ],
      // A comment there is no element of the rule, and would be lost
      // the same way.
      [
        `<conditionalFormatting sqref="C2"><cfRule type="expression" priority="1"><formula>A2${noted}&gt;0</formula></cfRule></conditionalFormatting>`,
        noted,
      ],
      [
        `<dataValidations count="1"><dataValidation type="custom" sqref="C2"><formula1>A2${noted}&gt;0</formula1></dataValidation></dataValidations>`,
        noted,
      ],
    ]) {
      pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(withData(extra!)));
      const read = await Workbook.read(await pkg.write());
      expect(() => read.sheets[0]!.insertRows(1)).toThrow(
        /a formula of the .* holds elements .* rewriting it would lose/,
      );
      read.sheets[0]!.insertRows(5);
      expect(await xml(read, '/xl/worksheets/sheet1.xml')).toContain(inside!);
    }
    // Split, it would be copied.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        withData(
          '<conditionalFormatting sqref="C2:C6"><cfRule type="expression" priority="1"><formula>A5</formula></cfRule><z:meta xmlns:z="urn:z"/></conditionalFormatting>',
        ),
      ),
    );
    const split = await Workbook.read(await pkg.write());
    expect(() => split.sheets[0]!.deleteRows(4, 2)).toThrow(/would be copied/);
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        withData(
          '<dataValidations count="1"><dataValidation type="custom" sqref="C2:C6"><formula1>A5</formula1><z:meta xmlns:z="urn:z"/></dataValidation></dataValidations>',
        ),
      ),
    );
    const splitRule = await Workbook.read(await pkg.write());
    expect(() => splitRule.sheets[0]!.deleteRows(4, 2)).toThrow(
      /data validation over C2:C6 holds elements .* would be copied/,
    );
    // Copied, a rule reads from where it lands, so one whose formula
    // moves is written again there — without the markup inside it.
    const copying = async (extra: string) => {
      pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(withData(extra)));
      return (await Workbook.read(await pkg.write())).sheets[0]!;
    };
    const dv = await copying(
      `<dataValidations count="1"><dataValidation type="custom" sqref="C2"><formula1>A2${noted}&gt;0</formula1></dataValidation></dataValidations>`,
    );
    expect(() => dv.insertCopiedRows(25, 2, 1)).toThrow(
      /data validation over C2 holds elements .* copying it would lose/,
    );
    // The check reads the cells where the insert leaves them: copying
    // `B6:B7` up to row 4 moves the copies' formulas, though the rule's
    // own first range stays where it is.
    const apart = await copying(
      `<conditionalFormatting sqref="B2 B6:B7"><cfRule type="expression" priority="1"><formula>A2${noted}&gt;0</formula></cfRule></conditionalFormatting>`,
    );
    expect(() => apart.insertCopiedRows(4, 6, 2)).toThrow(
      /conditional format over B2 B6:B7 holds elements .* copying it would lose/,
    );
    // A copy landing beside the rule joins it, and the element reads
    // from its own corner, which has not moved: nothing is rewritten.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        withData(
          `<conditionalFormatting sqref="B2:B6"><cfRule type="expression" priority="1"><formula>A2${noted}&gt;0</formula></cfRule></conditionalFormatting>`,
        ),
      ),
    );
    const beside = await Workbook.read(await pkg.write());
    beside.sheets[0]!.insertCopiedRows(7, 6, 1);
    const grown = await xml(beside, '/xl/worksheets/sheet1.xml');
    expect(grown).toContain('sqref="B2:B7"');
    expect(grown).toContain(noted);
    // Copies the insert takes into the rule's own cells write nothing
    // of their own, so there is nothing to lose.
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        withData(
          `<conditionalFormatting sqref="B2:B10"><cfRule type="expression" priority="1"><formula>A2${noted}&gt;0</formula></cfRule></conditionalFormatting>`,
        ),
      ),
    );
    const absorbed = await Workbook.read(await pkg.write());
    absorbed.sheets[0]!.insertCopiedRows(5, 3, 1);
    expect(await xml(absorbed, '/xl/worksheets/sheet1.xml')).toContain(noted);
    // An Excel 2010 data bar on another sheet follows an edit here by what
    // it reads, as any other rule does.
    pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(sheet1));
    const bar = (cfvo: string) =>
      sheet2.replace(
        '<sheetData/>',
        `<sheetData/><conditionalFormatting sqref="A1:A9"><cfRule type="dataBar" priority="1"><dataBar><cfvo type="min"/><cfvo type="num" val="${cfvo}"/><color rgb="FF638EC6"/></dataBar><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id xmlns:x14="urn:x14">{1}</x14:id></ext></extLst></cfRule></conditionalFormatting>`,
      );
    pkg.setPart('/xl/worksheets/sheet2.xml', utf8Encode(bar('$B$1')));
    const own = await Workbook.read(await pkg.write());
    own.sheets[0]!.insertRows(1);
    pkg.setPart('/xl/worksheets/sheet2.xml', utf8Encode(bar('Data!$A$1')));
    const reads = await Workbook.read(await pkg.write());
    reads.sheets[0]!.insertRows(1);
    expect(await xml(reads, '/xl/worksheets/sheet2.xml')).toContain(
      '<cfvo type="num" val="Data!$A$2"/>',
    );
  });

  /**
   * Tables, as Excel moved them (Excel 16.114, 2026-11-11): the same
   * workbook edited by Excel and by xcelljs, then read in Excel (table
   * range, filter range, header names, cells), was the same for inserts
   * inside, at and below tables and deletes of data rows or whole tables.
   * Excel's scripted edit did nothing to a header row, a table's every data
   * row or several tables cut at once: xcelljs refuses those.
   */
  it('moves tables with their rows, read again after each write', async () => {
    const { wb, data } = workbook();
    data.addTable({ name: 'TabA', ref: 'C2:E8', columns: ['a', 'b', 'c'] });
    data.addTable({ name: 'TabB', ref: 'G11:H13', columns: ['x', 'y'] });
    let read = await Workbook.read(await wb.write());
    const ranges = () =>
      read.sheets[0]!.tables.map((t) => `${t.name} ${t.ref}`);
    read.sheets[0]!.insertRows(3, 2);
    read = await Workbook.read(await read.write());
    expect(ranges()).toEqual(['TabA C2:E10', 'TabB G13:H15']);
    read.sheets[0]!.deleteRows(4);
    read = await Workbook.read(await read.write());
    expect(ranges()).toEqual(['TabA C2:E9', 'TabB G12:H14']);
    expect(read.sheets[0]!.cell('G12').value).toEqual({
      kind: 'string',
      value: 'x',
    });
    expect(() => read.sheets[0]!.deleteRows(12)).toThrow(
      /header row of table "TabB"/,
    );
    // Deleting one table whole and cutting another is refused too.
    expect(() => read.sheets[0]!.deleteRows(9, 6)).toThrow(
      /several tables at once/,
    );
    // A table whose rows all go goes, unless something refers to it.
    read.sheets[1]!.cell('A1').formula = 'SUM(TabB[x])';
    expect(() => read.sheets[0]!.deleteRows(12, 3)).toThrow(
      /delete table "TabB", and cell Other!A1 refers to it/,
    );
    read.sheets[1]!.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await read.write());
    pkg.setPart(
      '/xl/pivotCache/pivotCacheDefinition1.xml',
      utf8Encode(
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource><worksheetSource name="TabB"/></cacheSource></pivotCacheDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
    );
    const pivoted = await Workbook.read(await pkg.write());
    expect(() => pivoted.sheets[0]!.deleteRows(12, 3)).toThrow(
      /delete table "TabB", and a pivot table or chart may refer to it/,
    );
    // Its own cells go with it, whatever they refer to.
    read.sheets[0]!.cell('H13').formula = 'TabB[[#This Row],[x]]';
    read.sheets[0]!.deleteRows(12, 3);
    expect(ranges()).toEqual(['TabA C2:E9']);
    const out = await OpcPackage.open(await read.write());
    expect(out.partNames.filter((n) => n.startsWith('/xl/tables/'))).toEqual([
      '/xl/tables/table1.xml',
    ]);
  });

  it('grows a totals table’s filter with rows inserted at its totals row', async () => {
    const { wb, data } = workbook();
    data.addTable({ name: 'Tot', ref: 'A2:B6', columns: ['a', 'b'] });
    const pkg = await OpcPackage.open(await wb.write());
    const part = utf8Decode(await pkg.read('/xl/tables/table1.xml'));
    pkg.setPart(
      '/xl/tables/table1.xml',
      utf8Encode(
        part
          .replace('totalsRowShown="0"', 'totalsRowCount="1"')
          .replace(
            '<autoFilter ref="A2:B6"/>',
            '<autoFilter ref="A2:B5"/><sortState ref="A3:B5"><sortCondition ref="A3:A5"/></sortState>',
          ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    read.sheets[0]!.insertRows(6);
    const out = await xml(read, '/xl/tables/table1.xml');
    expect(out).toContain('ref="A2:B7"');
    expect(out).toContain(
      '<autoFilter ref="A2:B6"/><sortState ref="A3:B6"><sortCondition ref="A3:A6"/></sortState>',
    );
    read.sheets[0]!.deleteRows(3);
    expect(await xml(read, '/xl/tables/table1.xml')).toContain(
      '<autoFilter ref="A2:B5"/><sortState ref="A3:B5"><sortCondition ref="A3:A5"/></sortState>',
    );
  });

  it('keeps a table others refer to by its name alone or in column formulas', async () => {
    const { wb, data, other } = workbook();
    data.addTable({ name: 'TabA', ref: 'C2:D4', columns: ['a', 'b'] });
    data.addTable({ name: 'TabB', ref: 'F8:G10', columns: ['x', 'y'] });
    other.cell('A1').formula = 'ROWS(TabA)';
    expect(() => data.deleteRows(2, 3)).toThrow(
      /delete table "TabA", and cell Other!A1 refers to it/,
    );
    // A column of another table named like it is no reference to it.
    const named = workbook();
    named.data.addTable({ name: 'TabA', ref: 'C2:D4', columns: ['a', 'b'] });
    named.data.addTable({
      name: 'TabB',
      ref: 'F8:G10',
      columns: ['TabA', 'y'],
    });
    named.other.cell('A1').formula = 'SUM(TabB[TabA])';
    // A bracket in a string does not hide a real reference after it.
    named.other.cell('A2').formula = '"["&SUM(TabA[a])';
    expect(() => named.data.deleteRows(2, 3)).toThrow(
      /delete table "TabA", and cell Other!A2 refers to it/,
    );
    named.other.cell('A2').value = 1;
    named.data.deleteRows(2, 3);
    expect(named.data.tables.map((t) => t.name)).toEqual(['TabB']);
    other.cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const part = utf8Decode(await pkg.read('/xl/tables/table2.xml'));
    pkg.setPart(
      '/xl/tables/table2.xml',
      utf8Encode(
        part.replace(
          '<tableColumn id="2" name="y"/>',
          '<tableColumn id="2" name="y"><calculatedColumnFormula>SUM(TabA[a])</calculatedColumnFormula></tableColumn>',
        ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    expect(() => read.sheets[0]!.deleteRows(2, 3)).toThrow(
      /delete table "TabA", and the column formula of table "TabB" refers to it/,
    );
    expect(() => read.sheets[0]!.removeTable('TabA')).toThrow(
      /column formula of table "TabB"/,
    );
    // Its own column formula goes with it.
    const own = await OpcPackage.open(await wb.write());
    const first = utf8Decode(await own.read('/xl/tables/table1.xml'));
    own.setPart(
      '/xl/tables/table1.xml',
      utf8Encode(
        first.replace(
          '<tableColumn id="2" name="b"/>',
          '<tableColumn id="2" name="b"><calculatedColumnFormula>TabA[[#This Row],[a]]</calculatedColumnFormula></tableColumn>',
        ),
      ),
    );
    const self = await Workbook.read(await own.write());
    self.sheets[0]!.deleteRows(2, 3);
    expect(self.sheets[0]!.tables.map((t) => t.name)).toEqual(['TabB']);
  });

  /**
   * Notes, as Excel moved them (Excel 16.114, 2026-11-11): the same
   * workbook edited by Excel and by xcelljs, then read in Excel (cell,
   * author, text, shown or not, box position), was the same for inserts and
   * deletes above, at and below notes, including the first row. A note whose
   * cell is deleted goes; a box moves as far as its cell and keeps its size.
   */
  it('moves notes with their cells, read again after each write', async () => {
    const { wb, data } = workbook();
    data.cell('B3').note = 'n3';
    data.cell('B5').note = { text: 'n5', visible: true };
    data.cell('C6').note = { text: 'n6', author: 'Kim' };
    let read = await Workbook.read(await wb.write());
    const notes = () =>
      read.sheets[0]!.notes.map(
        (n) => `${n.address} ${n.text} ${n.author ?? ''} ${n.visible}`,
      );
    read.sheets[0]!.insertRows(3, 2);
    read = await Workbook.read(await read.write());
    expect(notes()).toEqual(['B5 n3  false', 'B7 n5  true', 'C8 n6 Kim false']);
    const vml = await xml(read, '/xl/drawings/vmlDrawing1.vml');
    // The box of B7 moved two rows with it: rows 5 to 9 (from 0).
    expect(vml).toContain('<x:Anchor>2, 15, 5, 10, 4, 15, 9, 4</x:Anchor>');
    expect(vml).toContain('<x:Row>6</x:Row><x:Column>1</x:Column>');
    read.sheets[0]!.deleteRows(7);
    read = await Workbook.read(await read.write());
    expect(notes()).toEqual(['B5 n3  false', 'C7 n6 Kim false']);
    // Notes added in memory move too, and the last one takes its parts along.
    read.sheets[0]!.cell('D9').note = 'new';
    read.sheets[0]!.insertRows(1);
    expect(notes()).toEqual([
      'B6 n3  false',
      'C8 n6 Kim false',
      'D10 new  false',
    ]);
    read.sheets[0]!.deleteRows(1, 12);
    expect(notes()).toEqual([]);
    const out = await OpcPackage.open(await read.write());
    expect(out.partNames.some((n) => /comments|vml/i.test(n))).toBe(false);
  });

  it('refuses notes it cannot move', async () => {
    const { wb, data } = workbook();
    data.cell('B3').note = 'n3';
    // A note pushed off the sheet would be lost.
    const end = workbook();
    end.data.cell(1_048_576, 2).note = 'last';
    expect(() => end.data.insertRows(1)).toThrow(
      /push the note on B1048576 off the sheet/,
    );
    const pkg = await OpcPackage.open(await wb.write());
    const vml = utf8Decode(await pkg.read('/xl/drawings/vmlDrawing1.vml'));
    pkg.setPart(
      '/xl/drawings/vmlDrawing1.vml',
      utf8Encode(
        vml.replace(
          '</xml>',
          '<v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><x:ClientData ObjectType="Checkbox"/></v:shape></xml>',
        ),
      ),
    );
    const controls = await Workbook.read(await pkg.write());
    expect(() => controls.sheets[0]!.insertRows(1)).toThrow(
      /VML drawing holds shapes xcelljs does not model/,
    );
    // A note shape without a note, or a second one for a cell.
    const shape = (row: number) =>
      `<v:shape xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><x:ClientData ObjectType="Note"><x:Row>${row}</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>`;
    for (const [row, error] of [
      [6, /note shape on B7 without a note/],
      [2, /several note shapes for one cell/],
    ] as const) {
      pkg.setPart(
        '/xl/drawings/vmlDrawing1.vml',
        utf8Encode(vml.replace('</xml>', shape(row))),
      );
      const odd = await Workbook.read(await pkg.write());
      expect(() => odd.sheets[0]!.insertRows(1)).toThrow(error);
    }
    // Notes without a drawing to show them, not read before the edit.
    pkg.setPart('/xl/drawings/vmlDrawing1.vml', utf8Encode(vml));
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(sheet.replace(/<legacyDrawing[^>]*\/>/, '')),
    );
    const bare = await Workbook.read(await pkg.write());
    expect(() => bare.sheets[0]!.insertRows(1)).toThrow(
      /its notes have no VML drawing/,
    );
    expect(bare.sheets[0]!.cell('A2').value).toEqual({
      kind: 'number',
      value: 2,
    });
    pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(sheet));
    pkg.setPart('/xl/drawings/vmlDrawing1.vml', utf8Encode(vml));
    const comments = utf8Decode(await pkg.read('/xl/comments1.xml'));
    pkg.setPart(
      '/xl/comments1.xml',
      utf8Encode(
        comments.replace(
          '</commentList>',
          '<comment ref="bad" authorId="0"><text><t>x</t></text></comment></commentList>',
        ),
      ),
    );
    const unread = await Workbook.read(await pkg.write());
    expect(() => unread.sheets[0]!.insertRows(1)).toThrow(
      /comments xcelljs cannot read/,
    );
  });

  it('refuses bad arguments', () => {
    const { data } = workbook();
    expect(() => data.insertRows(0)).toThrow(XcellError);
    expect(() => data.insertRows(1.5)).toThrow(/whole number from 1/);
    expect(() => data.insertRows(1, 0)).toThrow(/count must be/);
    expect(() => data.deleteRows(1_048_576, 2)).toThrow(/past the last row/);
  });

  it('refuses when other parts of the workbook refer to the sheet', async () => {
    const wb = await Workbook.read(readFileSync(FIXTURE));
    // Report's chart refers to Report; the Notes sheet has nothing in the way.
    wb.sheets[1]!.cell('A20').value = 1;
    wb.sheets[1]!.insertRows(1);
    expect(wb.sheets[1]!.cell('A21').value).toEqual({
      kind: 'number',
      value: 1,
    });
    // Rules on another sheet that name it.
    const pkg = await OpcPackage.open(await workbook().wb.write());
    const sheet2 = utf8Decode(await pkg.read('/xl/worksheets/sheet2.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        sheet2.replace(
          '<sheetData/>',
          '<sheetData/><dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>Data!$A$1:$A$3</formula1></dataValidation></dataValidations>',
        ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    read.sheets[0]!.insertRows(1);
    expect(read.sheets[1]!.dataValidations[0]!.formula1).toBe('Data!$A$2:$A$4');
    // Excel 2010 rules there are only kept, so they cannot follow.
    const ext = await OpcPackage.open(await workbook().wb.write());
    ext.setPart(
      '/xl/worksheets/sheet2.xml',
      utf8Encode(
        sheet2.replace(
          '<sheetData/>',
          '<sheetData/><extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"><x14:dataValidations xmlns:x14="urn:x14" count="1"><x14:dataValidation><x14:formula1><xm:f xmlns:xm="urn:xm">Data!$A$1:$A$3</xm:f></x14:formula1></x14:dataValidation></x14:dataValidations></ext></extLst>',
        ),
      ),
    );
    const extended = await Workbook.read(await ext.write());
    expect(() => extended.sheets[0]!.insertRows(1)).toThrow(
      /the Excel 2010 rules of "Other" refer to it/,
    );
    // Quoted, split by CDATA or a comment, or spanning sheets.
    for (const [f, refused] of [
      ["'Data'!A1", true],
      ['Da<![CDATA[ta!]]>A1', true],
      ['Da<!-- x -->ta!A1', true],
      ['SUM(Other:Other!A1)', true],
      ['Other!A1', false],
    ] as const) {
      const other = await OpcPackage.open(await workbook().wb.write());
      other.setPart(
        '/xl/worksheets/sheet2.xml',
        utf8Encode(
          sheet2.replace(
            '<sheetData/>',
            `<sheetData/><extLst><ext uri="{X}"><xm:f xmlns:xm="urn:xm">${f}</xm:f></ext></extLst>`,
          ),
        ),
      );
      const q = await Workbook.read(await other.write());
      if (refused)
        expect(() => q.sheets[0]!.insertRows(1)).toThrow(/Excel 2010 rules/);
      else expect(() => q.sheets[0]!.insertRows(1)).not.toThrow();
    }
    // Links whose cells all go cannot take other children of <hyperlinks>
    // with them.
    const links = await OpcPackage.open(await workbook().wb.write());
    const sheet1 = utf8Decode(await links.read('/xl/worksheets/sheet1.xml'));
    links.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet1.replace(
          '</sheetData>',
          '</sheetData><hyperlinks><hyperlink ref="B1" location="Data!A1"/><z:x xmlns:z="urn:z"/></hyperlinks>',
        ),
      ),
    );
    const linked = await Workbook.read(await links.write());
    expect(() => linked.sheets[0]!.deleteRows(1)).toThrow(/every hyperlink/);
    linked.sheets[0]!.insertRows(1);
    expect(linked.sheets[0]!.cell('B2').hyperlink).toEqual({
      location: 'Data!A1',
    });
    expect(() => wb.sheets[0]!.cell('A1').value).not.toThrow();
    void WriteError;
  });

  it('moves defined names read from the file', async () => {
    const pkg = await OpcPackage.open(await workbook().wb.write());
    const book = utf8Decode(await pkg.read('/xl/workbook.xml'));
    pkg.setPart(
      '/xl/workbook.xml',
      utf8Encode(
        book.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="Total">SUM(Data!$A$3:$A$9)</definedName>' +
            '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$4</definedName></definedNames>',
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    const data = wb.sheets[0]!;
    data.setPageSetup({ printTitles: { rows: '1:1' } });
    data.setPageSetup({ printTitles: undefined }); // a removal waiting to be written
    data.setPageSetup({ printArea: 'A1:C9' });
    data.insertRows(3, 2);
    expect(data.pageSetup.printTitles).toBeUndefined();
    expect(data.pageSetup.printArea).toBe('A1:C11');
    const out = await xml(wb, '/xl/workbook.xml');
    expect(out).toContain(
      '<definedName name="Total">SUM(Data!$A$5:$A$11)</definedName>',
    );
    expect(out).toContain(
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$C$11</definedName>',
    );
  });

  it('refuses sheets with extensions, data tables or charts drawing them', async () => {
    const patched = async (
      edit: (sheet: string) => string,
      extra?: (pkg: OpcPackage) => void,
    ) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
      pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode(edit(sheet)));
      extra?.(pkg);
      return (await Workbook.read(await pkg.write())).sheets[0]!;
    };
    const ext = await patched((sheet) =>
      sheet.replace(
        '</worksheet>',
        '<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"><x14:sparklineGroups xmlns:x14="urn:x14"/></ext></extLst></worksheet>',
      ),
    );
    expect(() => ext.insertRows(1)).toThrow(/extensions \(Excel 2010 rules/);
    const plainExt = await patched((sheet) =>
      sheet.replace(
        '</worksheet>',
        '<extLst><ext uri="x"><y:z xmlns:y="urn:y"/></ext></extLst></worksheet>',
      ),
    );
    expect(() => plainExt.insertRows(1)).not.toThrow();
    // An autofilter without a range is kept as it is.
    const filter = await patched((sheet) =>
      sheet.replace('</sheetData>', '</sheetData><autoFilter/>'),
    );
    filter.insertRows(1);
    expect(filter.cell('A2').value).toEqual({ kind: 'number', value: 1 });
    // A name of the file's own, which every object answers to.
    const odd = await patched((sheet) =>
      sheet.replace('</worksheet>', '<constructor/></worksheet>'),
    );
    expect(() => odd.insertRows(1)).toThrow(
      'the sheet has <constructor>, which cannot follow',
    );
    const table = await patched((sheet) =>
      sheet.replace(
        '<c r="A2"><v>2</v></c>',
        '<c r="A2"><f t="dataTable" ref="A2:A3" dt2D="0" dtr="0" r1="B1"/></c>',
      ),
    );
    expect(() => table.insertRows(1)).toThrow(/data tables/);
    const charted = await patched(
      (sheet) => sheet,
      (pkg) =>
        pkg.setPart(
          '/xl/charts/chart1.xml',
          utf8Encode(
            '<c:chartSpace xmlns:c="urn:c"><c:f>Data!$A$1:$A$3</c:f></c:chartSpace>',
          ),
          'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
        ),
    );
    // A chart whose references are not the ones xcelljs reads names the
    // sheet apart from them, and cannot be moved.
    expect(() => charted.insertRows(1)).toThrow(
      /a chart of the workbook names it apart from its references/,
    );
  });

  it('moves the references of charts, and refuses what it cannot move', async () => {
    const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
    const chart = (body: string) =>
      utf8Encode(`<c:chartSpace xmlns:c="${C}">${body}</c:chartSpace>`);
    const CHART =
      'application/vnd.openxmlformats-officedocument.drawingml.chart+xml';
    const charted = async (body: string, type = CHART) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart('/xl/charts/chart1.xml', chart(body), type);
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]!, other: wb.sheets[1]! };
    };
    const series =
      '<c:ser><c:tx><c:strRef><c:f>Data!$B$1</c:f></c:strRef></c:tx>' +
      '<c:val><c:numRef><c:f>Data!$A$2:$A$4</c:f><c:numCache>' +
      '<c:ptCount val="3"/><c:pt idx="0"><c:v>2</c:v></c:pt>' +
      '<c:pt idx="1"><c:v>3</c:v></c:pt><c:pt idx="2"><c:v>4</c:v></c:pt>' +
      '</c:numCache></c:numRef></c:val>' +
      '<c:cat><c:strRef><c:f>Other!$A$1:$A$3</c:f></c:strRef></c:cat></c:ser>';
    // An insert inside the range grows it and moves the points after it.
    const rows = await charted(series);
    rows.data.insertRows(3);
    let text = await xml(rows.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Data!$A$2:$A$5</c:f>');
    expect(text).toContain('<c:ptCount val="4"/>');
    expect(text).toContain('<c:pt idx="2"><c:v>3</c:v></c:pt>');
    // A reference on another sheet is left as it was.
    expect(text).toContain('<c:f>Other!$A$1:$A$3</c:f>');
    // An edit of the other sheet moves that one instead.
    rows.other.deleteRows(2);
    text = await xml(rows.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Other!$A$1:$A$2</c:f>');
    expect(text).toContain('<c:f>Data!$A$2:$A$5</c:f>');
    // Columns move the same way, and a reference left reading nothing
    // keeps the points it had, as Excel keeps them.
    const columns = await charted(series);
    columns.data.deleteColumns('A');
    text = await xml(columns.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Data!$A$1</c:f>');
    expect(text).toContain('<c:f>Data!#REF!</c:f>');
    expect(text).toContain('<c:ptCount val="3"/>');
    // A chart xcelljs does not read (a chartex part) refuses the edit.
    const foreign = await charted(
      '<cx:f xmlns:cx="urn:cx">Data!$A$1</cx:f>',
      'application/vnd.ms-office.chartex+xml',
    );
    expect(() => foreign.data.insertRows(1)).toThrow(
      /a chart or pivot table refers to it/,
    );
    // A reference spanning sheets cannot move, and nothing changes.
    const spanning = await charted('<c:f>Data:Other!$A$1</c:f>');
    expect(() => spanning.data.insertRows(1)).toThrow(
      /a chart of the workbook cannot follow it \(.*across sheets/,
    );
    expect(spanning.data.cell('A1').value).toEqual({
      kind: 'number',
      value: 1,
    });
    expect(await xml(spanning.wb, '/xl/charts/chart1.xml')).toContain(
      '<c:f>Data:Other!$A$1</c:f>',
    );
    // Insert Copied Cells fills the cells it makes, which Excel caches as
    // the points the grown reference reads; xcelljs writes no cached point
    // of its own, so a copy a reference grows over is refused.
    const copies = await charted(series);
    expect(() => copies.data.insertCopiedRows(3, 8)).toThrow(
      /a chart of the workbook reads over the copies/,
    );
    expect(await xml(copies.wb, '/xl/charts/chart1.xml')).toContain(
      '<c:f>Data!$A$2:$A$4</c:f>',
    );
    // So is one a reference whose points xcelljs does not place grows
    // over: a range spanning columns, and one naming several ranges.
    for (const reference of [
      '<c:cat><c:multiLvlStrRef><c:f>Data!$A$2:$B$4</c:f>' +
        '<c:multiLvlStrCache><c:ptCount val="3"/></c:multiLvlStrCache>' +
        '</c:multiLvlStrRef></c:cat>',
      '<c:val><c:numRef><c:f>(Data!$A$2:$A$3,Data!$A$5:$A$6)</c:f>' +
        '<c:numCache><c:ptCount val="4"/></c:numCache></c:numRef></c:val>',
    ]) {
      const wide = await charted(`<c:ser>${reference}</c:ser>`);
      expect(() => wide.data.insertCopiedRows(3, 8)).toThrow(
        /a chart of the workbook reads over the copies/,
      );
    }
    // A range reaching the sheet's last row keeps the text it has, and
    // reads other cells all the same: its points move, the one pushed off
    // the sheet goes, and a copy landing in it is refused.
    const last = (body: string) =>
      charted(
        `<c:ser><c:val><c:numRef><c:f>Data!$A$1048574:$A$1048576</c:f>${body}` +
          '</c:numRef></c:val></c:ser>',
      );
    const edge = await last(
      '<c:numCache><c:ptCount val="3"/>' +
        '<c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt>' +
        '<c:pt idx="2"><c:v>3</c:v></c:pt></c:numCache>',
    );
    edge.data.insertRows(1048575);
    text = await xml(edge.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Data!$A$1048574:$A$1048576</c:f>');
    expect(text).toContain('<c:ptCount val="3"/>');
    expect(text).toContain('<c:pt idx="0"><c:v>1</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="2"><c:v>2</c:v></c:pt>');
    expect(text).not.toContain('<c:v>3</c:v>');
    const edgeCopy = await last('');
    expect(() => edgeCopy.data.insertCopiedRows(1048575, 1048574)).toThrow(
      /a chart of the workbook reads over the copies/,
    );
    // A reference to whole columns reads a range too: an insert moves the
    // points down the column, as Excel moves them, and a copy landing in
    // it is refused like any other.
    const whole = await charted(
      '<c:ser><c:val><c:numRef><c:f>Data!$A:$A</c:f><c:numCache>' +
        '<c:ptCount val="3"/><c:pt idx="0"><c:v>1</c:v></c:pt>' +
        '<c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache>' +
        '</c:numRef></c:val></c:ser>',
    );
    whole.data.insertRows(1);
    text = await xml(whole.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Data!$A:$A</c:f>');
    // The column is as long as it was, so the count it has is kept.
    expect(text).toContain('<c:ptCount val="3"/>');
    expect(text).toContain('<c:pt idx="1"><c:v>1</c:v></c:pt>');
    expect(text).toContain('<c:pt idx="2"><c:v>2</c:v></c:pt>');
    expect(() => whole.data.insertCopiedRows(2, 1)).toThrow(
      /a chart of the workbook reads over the copies/,
    );
    // One the reference only moves over reads the cells it always read.
    copies.data.insertCopiedRows(2, 8);
    text = await xml(copies.wb, '/xl/charts/chart1.xml');
    expect(text).toContain('<c:f>Data!$A$3:$A$5</c:f>');
    expect(text).toContain('<c:ptCount val="3"/>');
    expect(text).toContain('<c:pt idx="2"><c:v>4</c:v></c:pt>');
  });

  it('moves the form controls of a sheet with their cells', async () => {
    const SHEET = '/xl/worksheets/sheet1.xml';
    const DRAWING = '/xl/drawings/drawing1.xml';
    const VML = '/xl/drawings/vmlDrawing1.vml';
    const PROPS = '/xl/ctrlProps/ctrlProp1.xml';
    const XDR =
      'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
    const X = 'urn:schemas-microsoft-com:office:excel';
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const REL =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const corner = (col: number, row: number, side: string, prefix = 'xdr:') =>
      `<${prefix}${side}><xdr:col>${col}</xdr:col><xdr:colOff>7</xdr:colOff>` +
      `<xdr:row>${row}</xdr:row><xdr:rowOff>8</xdr:rowOff></${prefix}${side}>`;
    /** A workbook with one check box drawn over C3:D4, linked to C3. */
    const controlled = async (vml = true, named = true) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        SHEET,
        utf8Encode(
          utf8Decode(await pkg.read(SHEET)).replace(
            '</worksheet>',
            (named ? `<drawing r:id="rId8" xmlns:r="${REL}"/>` : '') +
              (vml ? `<legacyDrawing r:id="rId9" xmlns:r="${REL}"/>` : '') +
              (named
                ? `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">` +
                  `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">` +
                  '<control shapeId="1025" r:id="rId7" name="Check Box 1">' +
                  '<controlPr defaultSize="0"><anchor moveWithCells="1">' +
                  `${corner(2, 2, 'from', '')}${corner(3, 3, 'to', '')}` +
                  '</anchor></controlPr></control></controls>' +
                  '</mc:Choice></mc:AlternateContent>'
                : '') +
              '</worksheet>',
          ),
        ),
        pkg.contentTypeOf(SHEET)!,
      );
      if (named)
        pkg.setPart(
          DRAWING,
          utf8Encode(
            `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">` +
              `<mc:AlternateContent xmlns:mc="${MC}">` +
              `<mc:Choice xmlns:a14="${A14}" Requires="a14">` +
              `<xdr:twoCellAnchor editAs="oneCell">${corner(2, 2, 'from')}${corner(3, 3, 'to')}` +
              '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1025" name="Check Box 1">' +
              '<a:extLst><a:ext uri="{63B3BB69}">' +
              '<a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst>' +
              '</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>' +
              '<xdr:clientData/></xdr:twoCellAnchor>' +
              '</mc:Choice><mc:Fallback/></mc:AlternateContent></xdr:wsDr>',
          ),
          'application/vnd.openxmlformats-officedocument.drawing+xml',
        );
      if (vml)
        pkg.setPart(
          VML,
          utf8Encode(
            `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="${X}">` +
              '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">' +
              '<x:FmlaLink>$C$3</x:FmlaLink>' +
              '<x:Anchor>2, 14, 2, 10, 3, 51, 3, 13</x:Anchor>' +
              '</x:ClientData></v:shape></xml>',
          ),
          'application/vnd.openxmlformats-officedocument.vmlDrawing',
        );
      pkg.setPart(
        PROPS,
        utf8Encode(
          '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"' +
            ' objectType="CheckBox" fmlaLink="$C$3"/>',
        ),
        'application/vnd.ms-excel.controlproperties+xml',
      );
      await pkg.setRelationships(SHEET, [
        ...(vml
          ? [
              {
                id: 'rId9',
                type: `${REL}/vmlDrawing`,
                target: '../drawings/vmlDrawing1.vml',
              },
            ]
          : []),
        {
          id: 'rId7',
          type: `${REL}/ctrlProp`,
          target: '../ctrlProps/ctrlProp1.xml',
        },
        ...(named
          ? [
              {
                id: 'rId8',
                type: `${REL}/drawing`,
                target: '../drawings/drawing1.xml',
              },
            ]
          : []),
      ]);
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    // Two rows inserted above it move it, its shapes and its linked cell.
    const moved = await controlled();
    moved.data.insertRows(1, 2);
    const out = await OpcPackage.open(await moved.wb.write());
    const text = async (part: string) => utf8Decode(await out.read(part));
    expect(await text(SHEET)).toContain(
      '<from><xdr:col>2</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>4</xdr:row>',
    );
    expect(await text(SHEET)).toContain(
      '<to><xdr:col>3</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>5</xdr:row>',
    );
    expect(await text(DRAWING)).toContain('<xdr:row>4</xdr:row>');
    expect(await text(DRAWING)).toContain('<xdr:row>5</xdr:row>');
    expect(await text(VML)).toContain(
      '<x:Anchor>2, 14, 4, 10, 3, 51, 5, 13</x:Anchor>',
    );
    expect(await text(VML)).toContain('<x:FmlaLink>$C$5</x:FmlaLink>');
    expect(await text(PROPS)).toContain('fmlaLink="$C$5"');
    // The cell it is linked to going leaves it naming none, as in Excel.
    const cut = await controlled();
    cut.data.deleteColumns('C');
    const after = await OpcPackage.open(await cut.wb.write());
    expect(utf8Decode(await after.read(PROPS))).toContain('fmlaLink="#REF!"');
    // An edit of another sheet leaves the controls where they are, and
    // their formulas name no cell of it.
    const other = await controlled();
    other.wb.sheets[1]!.insertRows(1, 2);
    const away = await OpcPackage.open(await other.wb.write());
    expect(utf8Decode(await away.read(PROPS))).toContain('fmlaLink="$C$3"');
    expect(utf8Decode(await away.read(VML))).toContain(
      '<x:Anchor>2, 14, 2, 10, 3, 51, 3, 13</x:Anchor>',
    );
    // Copies of rows it is not on are no trouble.
    const copied = await controlled();
    copied.data.insertCopiedRows(10, 1, 1);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await copied.wb.write())).read(SHEET),
      ),
    ).toContain('<xdr:row>2</xdr:row>');
    // A sheet with no VML drawing of its own moves all the same.
    const bare = await controlled(false);
    bare.data.insertRows(1, 2);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await bare.wb.write())).read(SHEET),
      ),
    ).toContain('<xdr:row>4</xdr:row>');
    // A copy of the sheet takes the controls where the edit left them,
    // and a copy edited afterwards keeps what its own edit did.
    const both = await controlled();
    both.data.insertRows(1, 2);
    both.wb.copySheet('Data');
    let made = await OpcPackage.open(await both.wb.write());
    const copyVml = '/xl/drawings/vmlDrawing2.vml';
    expect(utf8Decode(await made.read(copyVml))).toContain(
      '<x:Anchor>2, 14, 4, 10, 3, 51, 5, 13</x:Anchor>',
    );
    expect(
      utf8Decode(await made.read('/xl/ctrlProps/ctrlProp2.xml')),
    ).toContain('fmlaLink="$C$5"');
    const later = await controlled();
    const copy = later.wb.copySheet('Data');
    copy.insertRows(1, 2);
    made = await OpcPackage.open(await later.wb.write());
    expect(
      utf8Decode(await made.read('/xl/ctrlProps/ctrlProp2.xml')),
    ).toContain('fmlaLink="$C$5"');
    expect(utf8Decode(await made.read(PROPS))).toContain('fmlaLink="$C$3"');
    // Edit after edit moves it on from where it is, and saves.
    const again = await controlled();
    again.data.insertRows(1);
    again.data.insertRows(1);
    again.data.insertColumns('A');
    const twice = await OpcPackage.open(await again.wb.write());
    expect(utf8Decode(await twice.read(PROPS))).toContain('fmlaLink="$D$5"');
    expect(utf8Decode(await twice.read(VML))).toContain(
      '<x:Anchor>3, 14, 4, 10, 4, 51, 5, 13</x:Anchor>',
    );
    expect(utf8Decode(await twice.read(SHEET))).toContain(
      '<from><xdr:col>3</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>4</xdr:row>',
    );
    expect(utf8Decode(await twice.read(DRAWING))).toContain(
      '<xdr:col>3</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>4</xdr:row>',
    );
    // A control the VML drawing alone holds moves too, and its rows
    // cannot be copied either.
    const vmlOnly = await controlled(true, false);
    vmlOnly.data.insertRows(1, 2);
    const lone = await OpcPackage.open(await vmlOnly.wb.write());
    expect(utf8Decode(await lone.read(VML))).toContain(
      '<x:Anchor>2, 14, 4, 10, 3, 51, 5, 13</x:Anchor>',
    );
    expect(utf8Decode(await lone.read(PROPS))).toContain('fmlaLink="$C$5"');
    const alone = await controlled(true, false);
    expect(() => alone.data.insertCopiedRows(12, 3, 2)).toThrow(
      /form control the sheet does not name \(shape 1025\)/,
    );
    // An edit that would push it off the sheet is refused.
    const far = await controlled();
    expect(() => far.data.insertRows(1, 1048575)).toThrow(
      /push the form control/,
    );
    // The room left is counted where the control is now, not where it was.
    const room = await controlled();
    room.data.deleteColumns(1, 1);
    room.data.insertColumns(1, 16381);
    const fits = await OpcPackage.open(await room.wb.write());
    expect(utf8Decode(await fits.read(VML))).toContain(
      '<x:Anchor>16382, 14, 2, 10, 16383, 51, 3, 13</x:Anchor>',
    );
  });

  /**
   * Insert Copied Cells puts a form control on the copies, as Excel does
   * (Excel 16.115, 2026-11-18): a file with a check box, a drop down and a
   * button, copied four ways by Excel and by xcelljs, named the same
   * controls on the same cells with the same linked cells, and Excel read
   * our files back without repair.
   */
  it('copies the form controls of a sheet onto the copies', async () => {
    const SHEET = '/xl/worksheets/sheet1.xml';
    const DRAWING = '/xl/drawings/drawing1.xml';
    const VML = '/xl/drawings/vmlDrawing1.vml';
    const PROPS = '/xl/ctrlProps/ctrlProp1.xml';
    const COPY = '/xl/ctrlProps/ctrlProp2.xml';
    const XDR =
      'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
    const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
    const X = 'urn:schemas-microsoft-com:office:excel';
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const REL =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const corner = (col: number, row: number, side: string, prefix = 'xdr:') =>
      `<${prefix}${side}><xdr:col>${col}</xdr:col><xdr:colOff>7</xdr:colOff>` +
      `<xdr:row>${row}</xdr:row><xdr:rowOff>8</xdr:rowOff></${prefix}${side}>`;
    /** A workbook with one check box drawn over C3:D4, linked to C3. */
    const controlled = async () => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        SHEET,
        utf8Encode(
          utf8Decode(await pkg.read(SHEET)).replace(
            '</worksheet>',
            `<drawing r:id="rId8" xmlns:r="${REL}"/>` +
              `<legacyDrawing r:id="rId9" xmlns:r="${REL}"/>` +
              '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">' +
              '<mc:Choice Requires="x14">' +
              `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">` +
              '<control shapeId="1025" r:id="rId7" name="Check Box 1">' +
              '<controlPr defaultSize="0"><anchor moveWithCells="1">' +
              `${corner(2, 2, 'from', '')}${corner(3, 3, 'to', '')}` +
              '</anchor></controlPr></control></controls>' +
              '</mc:Choice></mc:AlternateContent></worksheet>',
          ),
        ),
        pkg.contentTypeOf(SHEET)!,
      );
      pkg.setPart(
        DRAWING,
        utf8Encode(
          `<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}">` +
            `<mc:AlternateContent xmlns:mc="${MC}">` +
            `<mc:Choice xmlns:a14="${A14}" Requires="a14">` +
            `<xdr:twoCellAnchor editAs="oneCell">${corner(2, 2, 'from')}${corner(3, 3, 'to')}` +
            '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1025" name="Check Box 1">' +
            '<a:extLst><a:ext uri="{63B3BB69}">' +
            '<a14:compatExt spid="_x0000_s1025"/></a:ext></a:extLst>' +
            '</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>' +
            '<xdr:clientData/></xdr:twoCellAnchor>' +
            '</mc:Choice><mc:Fallback>' +
            `<xdr:twoCellAnchor>${corner(2, 2, 'from')}${corner(3, 3, 'to')}` +
            '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="0"/><xdr:cNvSpPr/>' +
            '</xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>' +
            '</mc:Fallback></mc:AlternateContent>' +
            // A shape of the sheet's own on the same rows: its copy takes
            // an id of its own, which the control's copy steps past.
            `<xdr:twoCellAnchor>${corner(4, 2, 'from')}${corner(5, 3, 'to')}` +
            '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="1026" name="Rect 1"/>' +
            '<xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>' +
            '<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
        ),
        'application/vnd.openxmlformats-officedocument.drawing+xml',
      );
      pkg.setPart(
        VML,
        utf8Encode(
          `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="${X}">` +
            '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
            '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">' +
            '<x:FmlaLink>$C$3</x:FmlaLink>' +
            '<x:Anchor>2, 14, 2, 10, 3, 51, 3, 13</x:Anchor>' +
            '</x:ClientData></v:shape></xml>',
        ),
        'application/vnd.openxmlformats-officedocument.vmlDrawing',
      );
      pkg.setPart(
        PROPS,
        utf8Encode(
          '<formControlPr xmlns="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"' +
            ' objectType="CheckBox" fmlaLink="$C$3"/>',
        ),
        'application/vnd.ms-excel.controlproperties+xml',
      );
      await pkg.setRelationships(SHEET, [
        {
          id: 'rId9',
          type: `${REL}/vmlDrawing`,
          target: '../drawings/vmlDrawing1.vml',
        },
        {
          id: 'rId7',
          type: `${REL}/ctrlProp`,
          target: '../ctrlProps/ctrlProp1.xml',
        },
        {
          id: 'rId8',
          type: `${REL}/drawing`,
          target: '../drawings/drawing1.xml',
        },
      ]);
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    /** What each side of the file says about the controls now. */
    const sides = async (wb: Workbook) => {
      const out = await OpcPackage.open(await wb.write());
      const read = async (part: string) => utf8Decode(await out.read(part));
      const sheet = await read(SHEET);
      return {
        controls: [
          ...sheet.matchAll(
            /<control shapeId="(\d+)" r:id="(\w+)" name="([^"]*)"/g,
          ),
        ].map((one) => one.slice(1)),
        cells: [
          ...sheet.matchAll(
            /<from><xdr:col>(\d+)<[^]*?<xdr:row>(\d+)<[^]*?<to><xdr:col>(\d+)<[^]*?<xdr:row>(\d+)</g,
          ),
        ].map((one) => one.slice(1).join(',')),
        shapes: [...(await read(VML)).matchAll(/<v:shape id="([^"]*)"/g)].map(
          (one) => one[1],
        ),
        anchors: [...(await read(VML)).matchAll(/<x:Anchor>([^<]*)</g)].map(
          (one) => one[1],
        ),
        drawn: [
          ...(await read(DRAWING)).matchAll(
            /<xdr:cNvPr id="(\d+)" name="([^"]*)"/g,
          ),
        ].map((one) => one.slice(1).join(' ')),
        spids: [...(await read(DRAWING)).matchAll(/spid="([^"]*)"/g)].map(
          (one) => one[1],
        ),
        links: await Promise.all(
          [PROPS, COPY].map(async (part) =>
            out.has(part)
              ? /fmlaLink="([^"]*)"/.exec(await read(part))?.[1]
              : undefined,
          ),
        ),
      };
    };
    // The copy is a control of its own: a shape, a properties part and a
    // `<control>` naming both, over the cells it is copied onto.
    const rows = await controlled();
    rows.data.insertCopiedRows(10, 3, 2);
    const made = await sides(rows.wb);
    // The copy's shape keeps clear of the drawing's own ids, so the two
    // sides name it by the same number.
    expect(made.controls).toEqual([
      ['1025', 'rId7', 'Check Box 1'],
      ['1028', 'rId1', 'Check Box 2'],
    ]);
    expect(made.cells).toEqual(['2,2,3,3', '2,9,3,10']);
    expect(made.shapes).toEqual(['_x0000_s1025', '_x0000_s1028']);
    expect(made.anchors).toEqual([
      '2, 14, 2, 10, 3, 51, 3, 13',
      '2, 14, 9, 10, 3, 51, 10, 13',
    ]);
    expect(made.drawn).toEqual([
      '1025 Check Box 1',
      '1026 Rect 1',
      '1027 Rect 1',
      '1028 Check Box 2',
    ]);
    expect(made.spids).toEqual(['_x0000_s1025', '_x0000_s1028']);
    expect(made.links).toEqual(['$C$3', '$C$3']);
    // Columns are copied the same way.
    const cols = await controlled();
    cols.data.insertCopiedColumns('F', 'C', 2);
    const sideways = await sides(cols.wb);
    expect(sideways.cells).toEqual(['2,2,3,3', '5,2,6,3']);
    expect(sideways.anchors[1]).toBe('5, 14, 2, 10, 6, 51, 3, 13');
    // A copy whose source row is only part of the control takes it whole.
    const part = await controlled();
    part.data.insertCopiedRows(12, 3, 1);
    expect((await sides(part.wb)).cells).toEqual(['2,2,3,3', '2,11,3,12']);
    // The copy reads what the control reads where the insert left it,
    // not what the file wrote.
    const above = await controlled();
    above.data.insertCopiedRows(2, 3, 2);
    const moved = await sides(above.wb);
    expect(moved.cells).toEqual(['2,4,3,5', '2,1,3,2']);
    expect(moved.links).toEqual(['$C$5', '$C$5']);
    // An edit before the copy, and one after it, are both followed.
    const edited = await controlled();
    edited.data.insertRows(1, 2);
    edited.data.insertCopiedRows(12, 5, 2);
    edited.data.insertColumns('A');
    const after = await sides(edited.wb);
    expect(after.cells).toEqual(['3,4,4,5', '3,11,4,12']);
    expect(after.links).toEqual(['$D$5', '$D$5']);
    // A copy of a copy is a control of its own again.
    const twice = await controlled();
    twice.data.insertCopiedRows(10, 3, 2);
    twice.data.insertCopiedRows(20, 10, 2);
    const three = await sides(twice.wb);
    expect(three.controls.map((one) => one[0])).toEqual([
      '1025',
      '1028',
      '1031',
    ]);
    expect(three.cells).toEqual(['2,2,3,3', '2,9,3,10', '2,19,3,20']);
    expect(new Set(three.controls.map((one) => one[1])).size).toBe(3);
    // What copying a control cannot carry is refused before anything
    // changes: a control naming no properties part, a part the sheet
    // relates to but has not got, one of a kind xcelljs does not model,
    // one relating to parts of its own, and a shape the drawing has not.
    const refused = async (
      change: (text: string) => string,
      error: RegExp,
      parts?: (pkg: OpcPackage) => Promise<void> | void,
    ) => {
      const pkg = await OpcPackage.open(await (await controlled()).wb.write());
      pkg.setPart(
        SHEET,
        utf8Encode(change(utf8Decode(await pkg.read(SHEET)))),
        pkg.contentTypeOf(SHEET)!,
      );
      await parts?.(pkg);
      const wb = await Workbook.read(await pkg.write());
      expect(() => wb.sheets[0]!.insertCopiedRows(10, 3, 2)).toThrow(error);
    };
    await refused(
      (text) => text.replace(' r:id="rId7"', ''),
      /names no properties part/,
    );
    await refused(
      (text) => text.replace('r:id="rId7"', 'r:id="rId6"'),
      /has no properties part to copy/,
    );
    // A sheet relating to no properties part at all says the same.
    await refused(
      (text) => text,
      /has no properties part to copy/,
      (pkg) =>
        pkg.setRelationships(SHEET, [
          {
            id: 'rId9',
            type: `${REL}/vmlDrawing`,
            target: '../drawings/vmlDrawing1.vml',
          },
          {
            id: 'rId8',
            type: `${REL}/drawing`,
            target: '../drawings/drawing1.xml',
          },
        ]),
    );
    await refused(
      (text) => text.replace('shapeId="1025"', 'shapeId="1030"'),
      /names shape 1030, which its VML drawing has not got/,
      (pkg) =>
        pkg.setPart(
          VML,
          utf8Encode(
            `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="${X}">` +
              '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">' +
              '<x:Anchor>2, 14, 20, 10, 3, 51, 21, 13</x:Anchor>' +
              '</x:ClientData></v:shape></xml>',
          ),
          'application/vnd.openxmlformats-officedocument.vmlDrawing',
        ),
    );
    await refused(
      (text) => text,
      /is of a kind xcelljs does not model/,
      (pkg) =>
        pkg.setPart(
          PROPS,
          utf8Encode('<other xmlns="urn:z"/>'),
          'application/vnd.ms-excel.controlproperties+xml',
        ),
    );
    await refused(
      (text) => text,
      /relates to other parts, which copying cannot carry yet/,
      (pkg) =>
        pkg.setRelationships(PROPS, [
          { id: 'rId1', type: `${REL}/image`, target: '../media/image1.png' },
        ]),
    );
    // A sheet naming a control with no VML drawing of its own has no
    // shape to copy.
    {
      const pkg = await OpcPackage.open(await (await controlled()).wb.write());
      pkg.setPart(
        SHEET,
        utf8Encode(
          utf8Decode(await pkg.read(SHEET)).replace(
            `<legacyDrawing r:id="rId9" xmlns:r="${REL}"/>`,
            '',
          ),
        ),
        pkg.contentTypeOf(SHEET)!,
      );
      const wb = await Workbook.read(await pkg.write());
      expect(() => wb.sheets[0]!.insertCopiedRows(10, 3, 2)).toThrow(
        /names shape 1025, which its VML drawing has not got/,
      );
    }
    // A control the drawing has no shape for cannot be copied either.
    await refused(
      (text) => text,
      /has no shape in the sheet's drawing/,
      (pkg) =>
        pkg.setPart(
          DRAWING,
          utf8Encode(`<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}"/>`),
          'application/vnd.openxmlformats-officedocument.drawing+xml',
        ),
    );
    // A name that does not end in a number the copy keeps, as Excel keeps
    // a renamed one.
    const plain = await OpcPackage.open(await (await controlled()).wb.write());
    plain.setPart(
      SHEET,
      utf8Encode(
        utf8Decode(await plain.read(SHEET)).replaceAll('Check Box 1', 'Tick'),
      ),
      plain.contentTypeOf(SHEET)!,
    );
    const kept = await Workbook.read(await plain.write());
    kept.sheets[0]!.insertCopiedRows(10, 3, 2);
    expect((await sides(kept)).controls.map((one) => one[2])).toEqual([
      'Tick',
      'Tick',
    ]);
    // A copy landing off the sheet is refused, at either edge of either
    // axis, counting from where the insert leaves the control.
    const edges: [(sheet: Worksheet) => void, RegExp][] = [
      [
        (sheet) => sheet.insertCopiedRows(1, 4, 1),
        /start before the sheet's first row/,
      ],
      [
        (sheet) => sheet.insertCopiedRows(1048576, 3, 1),
        /go past the sheet's end/,
      ],
      [
        (sheet) => sheet.insertCopiedColumns(1, 'D', 1),
        /start before the sheet's first column/,
      ],
      [
        (sheet) => sheet.insertCopiedColumns(16384, 'C', 1),
        /go past the sheet's end/,
      ],
    ];
    for (const [call, error] of edges) {
      const { data } = await controlled();
      expect(() => call(data)).toThrow(error);
    }
    // An insert that would push a control off the sheet says so itself.
    {
      const pkg = await OpcPackage.open(await (await controlled()).wb.write());
      pkg.setPart(
        SHEET,
        utf8Encode(
          utf8Decode(await pkg.read(SHEET))
            .replace('<xdr:row>2</xdr:row>', '<xdr:row>1048574</xdr:row>')
            .replace('<xdr:row>3</xdr:row>', '<xdr:row>1048575</xdr:row>'),
        ),
        pkg.contentTypeOf(SHEET)!,
      );
      pkg.setPart(
        VML,
        utf8Encode(
          `<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="${X}">` +
            '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
            '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">' +
            '<x:Anchor>2, 14, 1048574, 10, 3, 51, 1048575, 13</x:Anchor>' +
            '</x:ClientData></v:shape></xml>',
        ),
        'application/vnd.openxmlformats-officedocument.vmlDrawing',
      );
      const wb = await Workbook.read(await pkg.write());
      expect(() => wb.sheets[0]!.insertCopiedRows(1, 2, 2)).toThrow(
        /push the form control/,
      );
    }
    // Two controls written in one wrapper would be copied as one.
    const second =
      '<control shapeId="1025" r:id="rId7" name="Check Box 1">' +
      '<controlPr defaultSize="0"><anchor moveWithCells="1">' +
      `${corner(2, 2, 'from', '')}${corner(3, 3, 'to', '')}` +
      '</anchor></controlPr></control>';
    await refused(
      (text) =>
        text
          .replace(
            `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">`,
            `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">` +
              `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">`,
          )
          .replace(
            '</control></controls>',
            `</control>${second}</mc:Choice></mc:AlternateContent></controls>`,
          ),
      /two of its form controls are written in one element/,
    );
    // A picture added here takes a shape id too, which the control's
    // copy keeps clear of.
    const pictured = await controlled();
    const png = new Uint8Array(24);
    png.set([
      0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48,
      0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1,
    ]);
    pictured.data.addImage({ data: png, at: 'H3' });
    pictured.data.insertCopiedRows(12, 3, 2);
    const shapes = (await sides(pictured.wb)).drawn.map((one) =>
      Number(one.split(' ')[0]),
    );
    expect(new Set(shapes).size).toBe(shapes.length);
    // A copy of the sheet takes the copies with it.
    const sheeted = await controlled();
    sheeted.data.insertCopiedRows(10, 3, 2);
    sheeted.wb.copySheet('Data');
    const copied = await OpcPackage.open(await sheeted.wb.write());
    expect(
      [
        ...utf8Decode(
          await copied.read('/xl/drawings/vmlDrawing2.vml'),
        ).matchAll(/<x:Anchor>([^<]*)</g),
      ].map((one) => one[1]),
    ).toEqual(['2, 14, 2, 10, 3, 51, 3, 13', '2, 14, 9, 10, 3, 51, 10, 13']);
    // The copy's sheet relates to properties of its own for both.
    const parts = (await copied.relationships('/xl/worksheets/sheet3.xml'))
      .filter((one) => one.type === `${REL}/ctrlProp`)
      .map((one) => one.target.replace('..', '/xl'));
    expect(parts).toHaveLength(2);
    for (const target of parts) expect(copied.has(target)).toBe(true);
  });

  /**
   * The Excel 2010 conditional formats of `<extLst>`, as Excel moved them
   * (Excel 16.115, 2026-11-18): a file with a data bar and an icon set
   * twinned in `<extLst>` and a rule living there alone, edited twelve
   * ways by Excel and by xcelljs, named the same cells and read the same
   * thresholds each time, and Excel read our files back without repair.
   */
  it('moves the Excel 2010 conditional formats of a sheet', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
    const sheeted = async (markup: string, rest = '', part = PART) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        part,
        utf8Encode(
          utf8Decode(await pkg.read(part)).replace(
            '</worksheet>',
            `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
              `<x14:conditionalFormattings>${markup}</x14:conditionalFormattings>` +
              `</ext>${rest}</extLst></worksheet>`,
          ),
        ),
        pkg.contentTypeOf(part)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    const bar = (sqref: string, threshold: string) =>
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="dataBar" id="{1}"><x14:dataBar>' +
      `<x14:cfvo type="formula"><xm:f>${threshold}</xm:f></x14:cfvo>` +
      `</x14:dataBar></x14:cfRule><xm:sqref>${sqref}</xm:sqref>` +
      '</x14:conditionalFormatting>';
    // The cells follow the edit and the threshold follows its cell.
    const moved = await sheeted(bar('B2:B6 D9', '$A$2'));
    moved.data.insertRows(1, 2);
    const after = await xml(moved.wb, PART);
    expect(after).toContain('<xm:sqref>B4:B8 D11</xm:sqref>');
    expect(after).toContain('<xm:f>$A$4</xm:f>');
    // Edited again, it moves on from where it is.
    moved.data.deleteRows(1);
    expect(await xml(moved.wb, PART)).toContain(
      '<xm:sqref>B3:B7 D10</xm:sqref>',
    );
    // A rule on another sheet reading this one follows what it reads,
    // and stays on the cells it is written on.
    const sheet2 = '/xl/worksheets/sheet2.xml';
    const across = await sheeted(bar('B2:B6', 'Data!$A$5'), '', sheet2);
    across.data.insertRows(1);
    const away = await xml(across.wb, sheet2);
    expect(away).toContain('<xm:f>Data!$A$6</xm:f>');
    expect(away).toContain('<xm:sqref>B2:B6</xm:sqref>');
    // The last format leaves the extension list, and what is not modelled
    // keeps it.
    const dropped = await sheeted(bar('B2:B3', '$A$2'));
    dropped.data.deleteRows(2, 2);
    expect(await xml(dropped.wb, PART)).not.toContain('extLst');
    const kept = await sheeted(
      bar('B2:B3', '$A$2'),
      '<ext uri="{z}"><z:meta xmlns:z="urn:z"/></ext>',
    );
    kept.data.deleteRows(2, 2);
    const left = await xml(kept.wb, PART);
    expect(left).toContain('<z:meta xmlns:z="urn:z"/>');
    expect(left).not.toContain('x14:conditionalFormattings');
    // Cells xcelljs cannot read, and a format that would split, are refused.
    const bad = await sheeted(bar('nope', '$A$2'));
    expect(() => bad.data.insertRows(1)).toThrow(/cannot be read/);
    // A format whose cells come to read different things splits in
    // place, as Excel splits it: the piece names the same rule, reads
    // from where it is, and takes a number of its own.
    const splits = await sheeted(bar('B2:B6', 'A20'));
    splits.data.insertRows(22);
    const pieces = await xml(splits.wb, PART);
    expect(
      [...pieces.matchAll(/<xm:sqref>([^<]*)</g)].map((one) => one[1]),
    ).toEqual(['B2:B3', 'B4:B6']);
    expect(
      [...pieces.matchAll(/<xm:f>([^<]*)</g)].map((one) => one[1]),
    ).toEqual(['A20', 'A23']);
    // One writing a number of its own gives the piece the next free one.
    const numbers = await sheeted(
      bar('B2:B6', 'A20').replace(
        '<x14:cfRule type="dataBar" id="{1}">',
        '<x14:cfRule type="dataBar" priority="3" id="{1}">',
      ),
    );
    numbers.data.insertRows(22);
    expect(
      [
        ...(await xml(numbers.wb, PART)).matchAll(
          /<x14:cfRule [^>]*priority="(\d+)"/g,
        ),
      ].map((one) => one[1]),
    ).toEqual(['3', '4']);
    // Several rules in one element go into the piece together, each
    // keeping the id it was written under and taking a number of its
    // own, new to the sheet, as Excel writes them (Excel 16.115,
    // 2026-11-20).
    const many = await sheeted(
      bar('B2:B6', 'A20')
        .replace(
          '<x14:cfRule type="dataBar" id="{1}">',
          '<x14:cfRule type="dataBar" priority="2" id="{1}">',
        )
        .replace(
          '</x14:cfRule>',
          '</x14:cfRule><x14:cfRule type="cellIs" priority="4" id="{2}">' +
            '<xm:f>$A$2</xm:f></x14:cfRule>',
        ) + bar('D2:D6', '$A$9').replace('id="{1}"', 'priority="3" id="{3}"'),
    );
    many.data.insertRows(22);
    expect(
      [
        ...(await xml(many.wb, PART)).matchAll(
          /<x14:cfRule [^>]*priority="(\d+)" id="(\{\d\})"/g,
        ),
      ].map((one) => `${one[2]}p${one[1]}`),
    ).toEqual(['{1}p2', '{2}p4', '{3}p3', '{1}p5', '{2}p6']);
    // A rule written under a compatibility wrapper is one of the
    // sheet's: the number it holds is not given out again.
    const wrapped = await sheeted(
      `<x14:conditionalFormatting xmlns:xm="${XM}" xmlns:mc="${MC}">` +
        '<mc:AlternateContent><mc:Choice Requires="x14">' +
        '<x14:cfRule type="dataBar" priority="5">' +
        '<x14:dataBar minLength="0" maxLength="100">' +
        '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/>' +
        '<x14:negativeFillColor rgb="FFFF0000"/>' +
        '</x14:dataBar></x14:cfRule>' +
        '</mc:Choice></mc:AlternateContent><xm:sqref>F2</xm:sqref>' +
        '</x14:conditionalFormatting>' +
        bar('B2:B6', 'A20').replace(
          '<x14:cfRule type="dataBar" id="{1}">',
          '<x14:cfRule type="dataBar" priority="4" id="{1}">',
        ),
    );
    wrapped.data.insertRows(22);
    const given = [
      ...(await xml(wrapped.wb, PART)).matchAll(
        /<x14:cfRule [^>]*priority="(\d+)"/g,
      ),
    ].map((one) => one[1]);
    expect(given).toEqual(['5', '4', '6']);
    // A sheet whose numbers reach the highest a rule can be given has
    // none left for a piece, and the edit is refused before anything
    // changes rather than writing one Excel cannot read.
    const full = await sheeted(
      bar('B2:B6', 'A20')
        .replace(
          '<x14:cfRule type="dataBar" id="{1}">',
          '<x14:cfRule type="dataBar" priority="2147483645" id="{1}">',
        )
        .replace(
          '</x14:cfRule>',
          '</x14:cfRule><x14:cfRule type="cellIs" priority="2147483646"' +
            ' id="{2}"><xm:f>$A$2</xm:f></x14:cfRule>',
        ),
    );
    expect(() => full.data.insertRows(22)).toThrow(
      /numbers a piece takes would pass the highest a rule can be given/,
    );
    expect(await xml(full.wb, PART)).toContain('<xm:sqref>B2:B6</xm:sqref>');
    // One number left is enough for a single rule.
    const last = await sheeted(
      bar('B2:B6', 'A20').replace(
        '<x14:cfRule type="dataBar" id="{1}">',
        '<x14:cfRule type="dataBar" priority="2147483646" id="{1}">',
      ),
    );
    last.data.insertRows(22);
    expect(await xml(last.wb, PART)).toContain('priority="2147483647"');
    // Markup inside the cells or a threshold is not written again, so
    // the edit is refused before anything changes.
    const held = await sheeted(bar('B2:B6', '<z:meta xmlns:z="urn:z"/>$A$2'));
    expect(() => held.data.insertRows(1)).toThrow(/the edit would lose/);
    expect(await xml(held.wb, PART)).toContain('<z:meta xmlns:z="urn:z"/>');
    // Copying reads the rules where the insert leaves them: one over
    // `C3:C6` is on row 7 once a row is inserted above it, so a copy of
    // that row carries it — and would lose the markup it holds.
    const carried = await sheeted(
      bar('C3:C6', '<z:meta xmlns:z="urn:z"/>$A$2'),
    );
    expect(() => carried.data.insertCopiedRows(2, 6, 1)).toThrow(
      /Excel 2010 conditional format \(x14\) over C3:C6 holds elements xcelljs does not model, which copying would lose/,
    );
    // One that is not written as sparklines are is not guessed at.
    const spark = await sheeted(
      bar('B2:B6', '$A$2'),
      `<ext uri="{s}"><x14:sparklineGroups xmlns:x14="${X14}">` +
        `<xm:sqref xmlns:xm="${XM}">C1</xm:sqref></x14:sparklineGroups></ext>`,
    );
    expect(() => spark.data.insertRows(1)).toThrow(/extensions \(Excel 2010/);
    // Copies the insert would grow a rule over, without the rule covering
    // what is copied, are refused: Excel's paste cuts the rule there.
    const cut = await sheeted(bar('B2:B6', '$A$2'));
    expect(() => cut.data.insertCopiedRows(4, 9, 1)).toThrow(
      /would land inside conditional formats that would grow over them/,
    );
    // Copies of its own cells landing inside it are taken into it, as
    // Excel takes them.
    const into = await sheeted(bar('B2:B6', '$A$2'));
    into.data.insertCopiedRows(5, 3, 2);
    expect(await xml(into.wb, PART)).toContain('<xm:sqref>B2:B8</xm:sqref>');
    // A removal takes the Excel 2010 rules on those cells with it: the
    // rest of the range is written again, a rule the cells miss is left
    // alone, and one left on no cells goes with the wrappers it empties.
    const some = await sheeted(bar('B2:B6 D9', '$A$2') + bar('F2:F3', '$A$2'));
    expect(some.data.removeConditionalFormat('B4:B5')).toBe(true);
    const shrunk = await xml(some.wb, PART);
    expect(shrunk).toContain('<xm:sqref>B2:B3 B6 D9</xm:sqref>');
    expect(shrunk).toContain('<xm:sqref>F2:F3</xm:sqref>');
    expect(some.data.removeConditionalFormat('A1:Z20')).toBe(true);
    expect(await xml(some.wb, PART)).not.toContain('extLst');
    // Edited first, it is removed from where the edit left it.
    const since = await sheeted(bar('B2:B6', '$A$2'));
    since.data.insertRows(1, 2);
    expect(since.data.removeConditionalFormat('B2:B3')).toBe(false);
    expect(since.data.removeConditionalFormat('B4:B8')).toBe(true);
    expect(await xml(since.wb, PART)).not.toContain('extLst');
    // A threshold read from the top-left cell would move, so a removal
    // taking that cell is refused, changing nothing.
    const anchored = await sheeted(bar('B2:B6', 'A2'));
    expect(() => anchored.data.removeConditionalFormat('B2')).toThrow(
      /thresholds relative to its top-left cell/,
    );
    expect(await xml(anchored.wb, PART)).toContain(
      '<xm:sqref>B2:B6</xm:sqref>',
    );
    // A rule written under markup xcelljs does not read is not in the
    // list at all, so the removal would leave it where it was written.
    const hidden = await sheeted(
      `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">` +
        `${bar('B2:B6', '$A$2')}</mc:Choice></mc:AlternateContent>`,
    );
    expect(() => hidden.data.removeConditionalFormat('B4:B5')).toThrow(
      /written where xcelljs cannot read it/,
    );
    expect(() => hidden.data.insertCopiedRows(10, 3, 2)).toThrow(
      /written where xcelljs cannot read it/,
    );
    expect(await xml(hidden.wb, PART)).toContain('<xm:sqref>B2:B6</xm:sqref>');
    // So is one writing its cells twice: only the first would be written
    // again, leaving the rule on those cells in the other branch.
    const branches = (depth: number) => {
      let inner = '<xm:sqref>B2:B6</xm:sqref>';
      for (let at = 0; at < depth; at++)
        inner =
          '<mc:AlternateContent><mc:Choice Requires="x14">' +
          `${inner}</mc:Choice></mc:AlternateContent>`;
      return (
        `<mc:AlternateContent xmlns:mc="${MC}">` +
        '<mc:Choice Requires="x14"><xm:sqref>B2:B6</xm:sqref></mc:Choice>' +
        `<mc:Fallback>${inner}</mc:Fallback></mc:AlternateContent>`
      );
    };
    // However deep the other branch is written: the cells are counted on
    // the whole of the format, not on as much of it as xcelljs reads.
    for (const depth of [0, 3]) {
      const twice = await sheeted(
        bar('B2:B6', '$A$2').replace(
          '<xm:sqref>B2:B6</xm:sqref>',
          branches(depth),
        ),
      );
      expect(() => twice.data.removeConditionalFormat('B4:B5')).toThrow(
        /written where xcelljs cannot read it/,
      );
      expect(
        (await xml(twice.wb, PART)).match(/<xm:sqref>B2:B6<\/xm:sqref>/g),
      ).toHaveLength(2);
    }
    // Cells it cannot read stand in the way of a removal too, and so
    // does markup xcelljs would write away with them.
    const unread = await sheeted(bar('nope', '$A$2'));
    expect(() => unread.data.removeConditionalFormat('B2')).toThrow(
      /cannot be read/,
    );
    const marked = await sheeted(
      bar('B2:B6', '$A$2').replace(
        '<xm:sqref>',
        '<xm:sqref><z:x xmlns:z="urn:z"/>',
      ),
    );
    expect(() => marked.data.removeConditionalFormat('B2')).toThrow(
      /holds elements xcelljs does not model, which removing it would lose/,
    );
    expect(() => marked.data.removeConditionalFormat('B2:B6')).toThrow(
      /which removing it would lose/,
    );
    expect(await xml(marked.wb, PART)).toContain('<z:x xmlns:z="urn:z"/>');
    // Removed and then copied, the copies hold what is left.
    const rest = await sheeted(bar('B2:B6', '$A$2'));
    expect(rest.data.removeConditionalFormat('B5:B6')).toBe(true);
    rest.data.insertCopiedRows(10, 3, 2);
    const copies = await xml(rest.wb, PART);
    expect(copies).toContain('<xm:sqref>B2:B4</xm:sqref>');
    expect(copies).toContain('<xm:sqref>B10:B11</xm:sqref>');
    // What is on the cells now is what the sheet is judged by: a rule the
    // edit took away no longer stands in the way of removing one.
    const stale = await sheeted(bar('B2:B3', '$A$2'));
    stale.data.deleteRows(2, 2);
    expect(stale.data.removeConditionalFormat('B2:B9')).toBe(false);
  });

  /**
   * A rule written on both sides, as Excel writes a data bar it has more
   * to say about: the 2007 `<conditionalFormatting>` and its twin in
   * `<extLst>`, linked by `<x14:id>`. The two must stay on the same cells
   * and read the same threshold through every edit.
   */
  it('keeps an Excel 2010 rule and its 2007 twin on the same cells', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const ID = '{DB1A2E0B-0001}';
    const twinned = async (sqref: string, threshold: string) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        PART,
        utf8Encode(
          utf8Decode(await pkg.read(PART))
            .replace(
              '</sheetData>',
              `</sheetData><conditionalFormatting sqref="${sqref}">` +
                '<cfRule type="iconSet" priority="1"><iconSet>' +
                `<cfvo type="formula" val="${threshold}"/><cfvo type="max"/>` +
                '</iconSet><extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">' +
                `<x14:id xmlns:x14="${X14}">${ID}</x14:id></ext></extLst>` +
                '</cfRule></conditionalFormatting>',
            )
            .replace(
              '</worksheet>',
              `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
                `<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="${XM}">` +
                `<x14:cfRule type="iconSet" id="${ID}"><x14:iconSet>` +
                `<x14:cfvo type="formula"><xm:f>${threshold}</xm:f></x14:cfvo>` +
                '</x14:iconSet></x14:cfRule>' +
                `<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>` +
                '</x14:conditionalFormattings></ext></extLst></worksheet>',
            ),
        ),
        pkg.contentTypeOf(PART)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    /** The cells and threshold each side is written on, which must agree. */
    const sides = (text: string) => ({
      cells: [
        /<conditionalFormatting sqref="([^"]*)"/.exec(text)?.[1],
        /<xm:sqref>([^<]*)<\/xm:sqref>/.exec(text)?.[1],
      ],
      reads: [
        /<cfvo type="formula" val="([^"]*)"/.exec(text)?.[1],
        /<xm:f>([^<]*)<\/xm:f>/.exec(text)?.[1],
      ],
      twins: text.match(new RegExp(ID.replace(/[{}]/g, '\\$&'), 'g'))?.length,
    });
    const agree = async (
      edit: (sheet: Awaited<ReturnType<typeof twinned>>['data']) => void,
      cells: string,
      reads: string,
    ) => {
      const { wb, data } = await twinned('B2:B6', '$A$2');
      edit(data);
      const side = sides(await xml(wb, PART));
      expect(side.cells).toEqual([cells, cells]);
      expect(side.reads).toEqual([reads, reads]);
      expect(side.twins).toBe(2);
    };
    await agree((sheet) => sheet.insertRows(3), 'B2:B7', '$A$2');
    await agree((sheet) => sheet.insertRows(1), 'B3:B7', '$A$3');
    await agree((sheet) => sheet.deleteRows(2), 'B2:B5', '#REF!');
    await agree((sheet) => sheet.insertColumns(1), 'C2:C6', '$B$2');
    // Deleted away, both sides go.
    const { wb, data } = await twinned('B2:B6', '$A$2');
    data.deleteRows(2, 5);
    const bare = await xml(wb, PART);
    expect(bare).not.toContain('conditionalFormatting');
    expect(bare).not.toContain('extLst');
    // Removing is judged by where the Excel 2010 rule is now, not where
    // the file wrote it: it goes on its cells and nowhere else, and both
    // sides go together.
    const { wb: moved, data: later } = await twinned('B2:B6', '$A$2');
    later.insertRows(1, 10);
    expect(later.removeConditionalFormat('B2:B6')).toBe(false);
    expect(later.removeConditionalFormat('B12:B13')).toBe(true);
    const part = await xml(moved, PART);
    expect(sides(part).cells).toEqual(['B14:B16', 'B14:B16']);
    expect(later.removeConditionalFormat('B14:B16')).toBe(true);
    const none = await xml(moved, PART);
    expect(none).not.toContain('conditionalFormatting');
    expect(none).not.toContain('extLst');
    // A copy of the edited sheet takes the rules where the edit left them.
    const { wb: edited, data: sheet } = await twinned('B2:B6', '$A$2');
    sheet.insertRows(1);
    const copy = edited.copySheet('Data');
    expect(copy.name).toBe('Data (2)');
    const text = await xml(
      edited,
      `/xl/worksheets/sheet${edited.sheets.length}.xml`,
    );
    expect(sides(text).cells).toEqual(['B3:B7', 'B3:B7']);
  });

  /**
   * Insert Copied Cells puts the Excel 2010 rules on the copies too, as
   * Excel does (Excel 16.115, 2026-11-18): a file with a data bar twinned
   * in `<extLst>` and two rules living there alone, copied five ways by
   * Excel and by xcelljs, named the same cells, read the same thresholds
   * and numbered the rules the same each time, and Excel read our files
   * back without repair.
   */
  it('copies the Excel 2010 conditional formats onto the copies', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const BAR = '{DB1A2E0B-0001}';
    const dxf = '<x14:dxf/>';
    const lone = (id: string, priority: number, sqref: string, read: string) =>
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      `<x14:cfRule type="cellIs" priority="${priority}" operator="greaterThan" id="${id}">` +
      `<xm:f>${read}</xm:f>${dxf}</x14:cfRule>` +
      `<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
    const sheeted = async (
      twin = BAR,
      cells = 'B2:B6',
      numbered = false,
      extra = false,
    ) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        PART,
        utf8Encode(
          utf8Decode(await pkg.read(PART))
            .replace(
              '</sheetData>',
              '</sheetData><conditionalFormatting sqref="B2:B6">' +
                '<cfRule type="dataBar" priority="1"><dataBar>' +
                '<cfvo type="formula" val="$A$2"/><cfvo type="max"/></dataBar>' +
                '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">' +
                `<x14:id xmlns:x14="${X14}">${twin}</x14:id></ext></extLst>` +
                '</cfRule></conditionalFormatting>' +
                (extra
                  ? '<conditionalFormatting sqref="E2:E6">' +
                    '<cfRule type="expression" priority="4">' +
                    '<formula>E2&gt;0</formula></cfRule>' +
                    '</conditionalFormatting>'
                  : ''),
            )
            .replace(
              '</worksheet>',
              `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
                '<x14:conditionalFormattings>' +
                `<x14:conditionalFormatting xmlns:xm="${XM}">` +
                `<x14:cfRule type="dataBar"${numbered ? ' priority="1"' : ''} id="${BAR}"><x14:dataBar>` +
                `<x14:cfvo type="formula"><xm:f>$A$2</xm:f></x14:cfvo>` +
                '</x14:dataBar></x14:cfRule>' +
                `<xm:sqref>${cells}</xm:sqref></x14:conditionalFormatting>` +
                lone('{REL}', 2, 'C3:C6', 'Other!A3') +
                (extra
                  ? lone('{LONE}', 3, 'D2:D9 A11', 'Other!$A$1').replace(
                      '</x14:cfRule>',
                      '</x14:cfRule><x14:cfRule type="cellIs" priority="5"' +
                        ' operator="lessThan" id="{MORE}">' +
                        `<xm:f>Other!$A$2</xm:f>${dxf}</x14:cfRule>`,
                    )
                  : lone('{LONE}', 3, 'D2:D9 A11', 'Other!$A$1')) +
                '</x14:conditionalFormattings></ext></extLst></worksheet>',
            ),
        ),
        pkg.contentTypeOf(PART)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    /** Each format of either side: its cells, number, name and threshold. */
    const read = (text: string) =>
      [
        ...text.matchAll(
          /<conditionalFormatting sqref="([^"]*)"(.*?)<\/conditionalFormatting>|<x14:conditionalFormatting[^>]*>(.*?)<xm:sqref>([^<]*)<\/xm:sqref>/g,
        ),
      ].map(([, sqref, rule, x14, cells]) => {
        const body = rule ?? x14!;
        return [
          sqref ?? cells!,
          /priority="(\d+)"/.exec(body)?.[1],
          /<x14:id[^>]*>([^<]*)<|\sid="([^"]*)"/
            .exec(body)
            ?.slice(1)
            .find(Boolean),
          /val="([^"]*)"|<xm:f>([^<]*)</.exec(body)?.slice(1).find(Boolean),
        ];
      });
    /**
     * Every number written on either side: one numbering over the sheet,
     * 1 and up, no gaps and no number twice. A rule written beside a 2007
     * rule writes none of its own, and one that does is a rule of its own.
     */
    const numbers = (text: string) =>
      [
        ...[...text.matchAll(/<cfRule [^>]*priority="(\d+)"/g)],
        ...[...text.matchAll(/<x14:cfRule [^>]*priority="(\d+)"/g)],
      ]
        .map((one) => Number(one[1]))
        .sort((a, b) => a - b);
    const inOrder = (text: string) =>
      expect(numbers(text)).toEqual(
        Array.from({ length: numbers(text).length }, (_, i) => i + 1),
      );
    // A copy landing clear of the rules is a format of its own on each
    // side, named anew on both and applied before everything else.
    const apart = await sheeted();
    apart.data.insertCopiedRows(8, 3, 2);
    const copies = await xml(apart.wb, PART);
    inOrder(copies);
    const made = read(copies);
    expect(made).toEqual([
      ['B2:B6', '3', BAR, '$A$2'],
      ['B8:B9', '1', expect.not.stringMatching(BAR), '$A$2'],
      ['B2:B6', undefined, BAR, '$A$2'],
      ['C3:C6', '4', '{REL}', 'Other!A3'],
      ['D2:D11 A13', '5', '{LONE}', 'Other!$A$1'],
      ['B8:B9', undefined, made[1]![2], '$A$2'],
      ['C8:C9', '2', expect.not.stringMatching('{REL}'), 'Other!A8'],
    ]);
    // The pair is still a pair: the 2007 copy names its own twin, and no
    // name is used twice.
    const names = made.map((one) => one[2]);
    expect(new Set(names).size).toBe(5);
    // A copy right beside a rule joins it, keeping its name and number.
    const beside = await sheeted();
    beside.data.insertCopiedRows(7, 6, 1);
    expect(read(await xml(beside.wb, PART))).toEqual([
      ['B2:B7', '1', BAR, '$A$2'],
      ['B2:B7', undefined, BAR, '$A$2'],
      ['C3:C7', '2', '{REL}', 'Other!A3'],
      ['D2:D10 A12', '3', '{LONE}', 'Other!$A$1'],
    ]);
    // A rule written in `<extLst>` alone is copied there alone.
    const only = await sheeted();
    only.data.insertCopiedRows(15, 11, 1);
    const lonely = read(await xml(only.wb, PART));
    expect(lonely[0]).toEqual(['B2:B6', '2', BAR, '$A$2']);
    expect(lonely[3]).toEqual(['D2:D9 A11', '4', '{LONE}', 'Other!$A$1']);
    expect(lonely[4]!.slice(0, 2)).toEqual(['A15', '1']);
    expect(lonely[4]![3]).toBe('Other!$A$1');
    // Columns are copied the same way, thresholds counting from the copy.
    const sideways = await sheeted();
    sideways.data.insertCopiedColumns(6, 3, 2);
    const across = read(await xml(sideways.wb, PART));
    expect(across.map((one) => [one[0], one[1], one[3]])).toEqual([
      ['B2:B6', '3', '$A$2'],
      ['B2:B6', undefined, '$A$2'],
      ['C3:C6', '4', 'Other!A3'],
      ['D2:D9 A11', '5', 'Other!$A$1'],
      ['F3:F6', '1', 'Other!D3'],
      ['G2:G9', '2', 'Other!$A$1'],
    ]);
    // A twin the sheet does not hold, or one on other cells, would come
    // apart from its 2007 rule: the copy is refused before anything moves.
    const gone = await sheeted('{NOPE}');
    expect(() => gone.data.insertCopiedRows(8, 3, 2)).toThrow(
      /names an Excel 2010 rule \(x14\) the sheet does not hold/,
    );
    const elsewhere = await sheeted(BAR, 'B2:B9');
    expect(() => elsewhere.data.insertCopiedRows(8, 3, 2)).toThrow(
      /are on different cells, which copying cannot follow/,
    );
    // Two 2007 elements written beside one Excel 2010 rule would be
    // copied as two over the one.
    const shared = await sheeted();
    const over = await OpcPackage.open(await shared.wb.write());
    over.setPart(
      PART,
      utf8Encode(
        utf8Decode(await over.read(PART)).replace(
          '</conditionalFormatting>',
          '</conditionalFormatting><conditionalFormatting sqref="B2:B6">' +
            '<cfRule type="dataBar" priority="9"><dataBar>' +
            '<cfvo type="min"/><cfvo type="max"/></dataBar>' +
            '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">' +
            `<x14:id xmlns:x14="${X14}">${BAR}</x14:id></ext></extLst>` +
            '</cfRule></conditionalFormatting>',
        ),
      ),
      over.contentTypeOf(PART)!,
    );
    const twice = await Workbook.read(await over.write());
    expect(() => twice.sheets[0]!.insertCopiedRows(8, 3, 2)).toThrow(
      /two of its conditional formats are written beside one Excel 2010 rule/,
    );
    // One format writes one `<xm:sqref>`: two elements beside its rules
    // over other ranges would leave it only one of them to follow, even
    // when the two are on the same cells.
    const split = await sheeted();
    const pkg = await OpcPackage.open(await split.wb.write());
    pkg.setPart(
      PART,
      utf8Encode(
        utf8Decode(await pkg.read(PART))
          .replace('sqref="B2:B6"', 'sqref="B2:B3 B4:B6"')
          .replace(
            '</conditionalFormatting>',
            '</conditionalFormatting><conditionalFormatting sqref="B2:B6">' +
              '<cfRule type="dataBar" priority="9"><dataBar>' +
              '<cfvo type="min"/><cfvo type="max"/></dataBar>' +
              '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">' +
              `<x14:id xmlns:x14="${X14}">{MORE}</x14:id></ext></extLst>` +
              '</cfRule></conditionalFormatting>',
          )
          .replace(
            `<x14:cfRule type="dataBar" id="${BAR}">`,
            '<x14:cfRule type="dataBar" id="{MORE}"><x14:dataBar>' +
              '<x14:cfvo type="min"/><x14:cfvo type="max"/>' +
              '</x14:dataBar></x14:cfRule>' +
              `<x14:cfRule type="dataBar" id="${BAR}">`,
          ),
      ),
      pkg.contentTypeOf(PART)!,
    );
    const two = await Workbook.read(await pkg.write());
    expect(() => two.sheets[0]!.insertCopiedRows(8, 3, 2)).toThrow(
      /beside one Excel 2010 conditional format \(x14\) are on other ranges/,
    );
    const unreadable = await sheeted(BAR, 'nope');
    expect(() => unreadable.data.insertCopiedRows(8, 3, 2)).toThrow(
      /cells of an Excel 2010 conditional format \(x14\) cannot be read/,
    );
    // A rule writing a number of its own is a rule of its own, whatever
    // name it carries: it is numbered with the others, not with the 2007
    // rule that names it (MS-XLSX: the name is not read then).
    const numbered = await sheeted(BAR, 'B2:B6', true);
    numbered.data.insertCopiedRows(8, 3, 2);
    const own = await xml(numbered.wb, PART);
    inOrder(own);
    const both = read(own);
    expect([both[0]![1], both[2]![1]]).toEqual(['4', '5']);
    // Rules with no twin on either side, a format holding two of them and
    // one added here are all numbered in the same order.
    const mixed = await sheeted(BAR, 'B2:B6', false, true);
    mixed.data.addConditionalFormat('F2:F6', {
      type: 'expression',
      formula: 'F2>0',
      style: { font: { bold: true } },
    });
    mixed.data.insertCopiedRows(8, 3, 2);
    const text = await xml(mixed.wb, PART);
    expect(read(text).map((one) => [one[0], one[1]])).toEqual([
      ['B2:B6', '5'],
      ['B8:B9', '1'],
      ['E2:E6', '8'],
      ['E8:E9', '3'],
      ['F2:F6', '10'],
      ['F8:F9', '4'],
      ['B2:B6', undefined],
      ['C3:C6', '6'],
      ['D2:D11 A13', '7'],
      ['B8:B9', undefined],
      ['C8:C9', '2'],
    ]);
    // The second rule of that last format is numbered too.
    expect(text).toContain('priority="9" operator="lessThan" id="{MORE}"');
    inOrder(text);
    // A copy of a 2007 rule alone renumbers the rules of `<extLst>` all
    // the same: the two sides share one numbering, as Excel's output does.
    const untouched = await sheeted(BAR, 'B2:B6', false, true);
    untouched.data.insertCopiedColumns(10, 5, 1);
    const apartFromThem = await xml(untouched.wb, PART);
    inOrder(apartFromThem);
    expect(read(apartFromThem).map((one) => [one[0], one[1]])).toEqual([
      ['B2:B6', '2'],
      ['E2:E6', '5'],
      ['J2:J6', '1'],
      ['B2:B6', undefined],
      ['C3:C6', '3'],
      ['D2:D9 A11', '4'],
    ]);
  });

  /**
   * The copy reads the sheet as it stands now, not as the file wrote it:
   * namespaces declared above a rule, ranges in any order, and a copy of
   * a copy all have to name and move the same cells.
   */
  it('copies the Excel 2010 rules however the sheet spells them', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
    const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
    const BAR = '{DB1A2E0B-0002}';
    const sheeted = async (rule: string, extension: string) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        PART,
        utf8Encode(
          utf8Decode(await pkg.read(PART))
            .replace('</sheetData>', `</sheetData>${rule}`)
            .replace(
              '</worksheet>',
              '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"' +
                ` xmlns:x14="${X14}"><x14:conditionalFormattings>` +
                `${extension}</x14:conditionalFormattings></ext>` +
                '</extLst></worksheet>',
            ),
        ),
        pkg.contentTypeOf(PART)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    const twinned = (sqref: string, declared = false) =>
      `<conditionalFormatting sqref="${sqref}"${declared ? ` xmlns:x14="${X14}"` : ''}>` +
      '<cfRule type="dataBar" priority="1"><dataBar>' +
      '<cfvo type="formula" val="$A$2"/><cfvo type="max"/></dataBar>' +
      '<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}">' +
      `<x14:id${declared ? '' : ` xmlns:x14="${X14}"`}>${BAR}</x14:id>` +
      '</ext></extLst></cfRule></conditionalFormatting>';
    const bar = (sqref: string) =>
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      `<x14:cfRule type="dataBar" id="${BAR}"><x14:dataBar>` +
      '<x14:cfvo type="formula"><xm:f>$A$2</xm:f></x14:cfvo>' +
      `</x14:dataBar></x14:cfRule><xm:sqref>${sqref}</xm:sqref>` +
      '</x14:conditionalFormatting>';
    const lone = (sqref: string) =>
      `<x14:conditionalFormatting xmlns:xm="${XM}">` +
      '<x14:cfRule type="cellIs" priority="1" operator="greaterThan"' +
      ' id="{LONE}"><xm:f>Other!A3</xm:f></x14:cfRule>' +
      `<xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`;
    const ids = (text: string) => ({
      named: [...text.matchAll(/<x14:id[^>]*>([^<]*)</g)].map((one) => one[1]),
      rules: [...text.matchAll(/<x14:cfRule [^>]*id="([^"]*)"/g)].map(
        (one) => one[1],
      ),
    });
    // The copy counts from the top-left cell of where it lands, whatever
    // order the ranges are written in.
    for (const sqref of ['A2:B4 D6', 'D6 A2:B4']) {
      const many = await sheeted('', lone(sqref));
      many.data.insertCopiedRows(20, 2, 5);
      expect(await xml(many.wb, PART)).toContain('<xm:f>Other!A21</xm:f>');
    }
    // A file declaring `x14` on the element above the rule is read the
    // same way, so the copy still names a twin of its own.
    const above = await sheeted(twinned('B2:B6', true), bar('B2:B6'));
    above.data.insertCopiedRows(9, 3, 2);
    const declared = ids(await xml(above.wb, PART));
    expect(declared.named).toEqual(declared.rules);
    expect(new Set(declared.named).size).toBe(2);
    // A copy is copied again from where it is, naming a twin of its own.
    const again = await sheeted(twinned('B2:B6'), bar('B2:B6'));
    again.data.insertCopiedRows(12, 3, 2);
    again.data.insertCopiedRows(18, 12, 2);
    const thrice = ids(await xml(again.wb, PART));
    expect(thrice.named).toEqual(thrice.rules);
    expect(new Set(thrice.named).size).toBe(3);
    // Cells written another way are the same cells, and the twin lands
    // where its 2007 element lands rather than where its own ranges would
    // have put it.
    const spelt = await sheeted(twinned('A2:B4 D6'), bar('D6 A2:B4'));
    spelt.data.insertCopiedRows(20, 2, 5);
    const written = await xml(spelt.wb, PART);
    expect(written).toContain('<xm:sqref>D6 A2:B4</xm:sqref>');
    expect(written).toContain('<conditionalFormatting sqref="A20:B22 D24">');
    expect(written).toContain('<xm:sqref>A20:B22 D24</xm:sqref>');
    // Ranges splitting the same cells another way would have the two
    // join a copy differently: `A5` is beside `A2:A4` but not beside
    // `A2:B3`, so only the 2007 element's ranges decide.
    const split = await sheeted(twinned('A2:B3 A4'), bar('A2:A4 B2:B3'));
    split.data.insertCopiedRows(5, 2, 1);
    const apart = await xml(split.wb, PART);
    expect(apart).toContain('<conditionalFormatting sqref="A2:B3 A4">');
    expect(apart).toContain('<xm:sqref>A2:A4 B2:B3</xm:sqref>');
    expect(apart).toContain('<conditionalFormatting sqref="A5:B5">');
    expect(apart).toContain('<xm:sqref>A5:B5</xm:sqref>');
    // A pair the sheet no longer has is not read for the copy at all.
    const deleted = await sheeted(
      twinned('B2:B3'),
      bar('B2:B3') + lone('H2:H6'),
    );
    deleted.data.deleteRows(2, 2);
    deleted.data.insertCopiedRows(12, 2, 2);
    const left = await xml(deleted.wb, PART);
    expect(left).not.toContain('conditionalFormatting sqref=');
    expect(left).toContain('<xm:sqref>H12:H13</xm:sqref>');
    // A pair on different cells is refused whichever side the copy is on.
    const only = await sheeted(twinned('B2:B6'), bar('D2:D6'));
    expect(() => only.data.insertCopiedRows(9, 3, 2)).toThrow(
      /are on different cells, which copying cannot follow/,
    );
    const theOther = await sheeted(twinned('B2:B6'), bar('D2:D6'));
    expect(() => theOther.data.insertCopiedColumns(9, 4, 1)).toThrow(
      /are on different cells, which copying cannot follow/,
    );
  });

  it('moves protected ranges and ignored errors', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    const sheeted = async (markup: string) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        PART,
        utf8Encode(
          utf8Decode(await pkg.read(PART)).replace(
            '</sheetData>',
            `</sheetData>${markup}`,
          ),
        ),
        pkg.contentTypeOf(PART)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    const BOTH =
      '<protectedRanges><protectedRange sqref="A2:B4 D6" name="R1"/>' +
      '<protectedRange sqref="F10" name="R2"/></protectedRanges>' +
      '<ignoredErrors><ignoredError sqref="A2:B4" numberStoredAsText="1"/>' +
      '</ignoredErrors>';
    // A protected range takes in the cells inserted inside it, as Excel
    // does; an ignored error leaves them to be checked, so it splits.
    const inner = await sheeted(BOTH);
    inner.data.insertRows(3);
    const grown = await xml(inner.wb, PART);
    expect(grown).toContain('<protectedRange sqref="A2:B5 D7" name="R1"/>');
    expect(grown).toContain('<ignoredError sqref="A2:B2 A4:B5"');
    // A child left naming no cell goes, and the element with its last one.
    const gone = await sheeted(BOTH);
    gone.data.deleteRows(2, 9);
    const left = await xml(gone.wb, PART);
    expect(left).not.toContain('ignoredErrors');
    expect(left).not.toContain('protectedRanges');
    // Copies of the cells take a protected range with them, as Excel
    // copies what a cell is, and leave an ignored error behind.
    const copies = await sheeted(BOTH);
    copies.data.insertCopiedRows(12, 2, 2);
    const copied = await xml(copies.wb, PART);
    expect(copied).toContain(
      '<protectedRange sqref="A2:B4 D6 A12:B13" name="R1"/>',
    );
    expect(copied).toContain('<ignoredError sqref="A2:B4"');
    // Cells xcelljs cannot read refuse the edit, and nothing changes.
    const odd = await sheeted(
      '<protectedRanges><protectedRange sqref="A2:B" name="R1"/>' +
        '</protectedRanges>',
    );
    expect(() => odd.data.insertRows(1)).toThrow(
      /protected ranges whose cells cannot be read/,
    );
    expect(await xml(odd.wb, PART)).toContain('sqref="A2:B"');
  });

  it('moves the page breaks of the edited axis', async () => {
    const PART = '/xl/worksheets/sheet1.xml';
    /** A workbook whose "Data" sheet is written with `markup` at its end. */
    const broken = async (markup: string) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        PART,
        utf8Encode(
          utf8Decode(await pkg.read(PART)).replace(
            '</worksheet>',
            `${markup}</worksheet>`,
          ),
        ),
        pkg.contentTypeOf(PART)!,
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]! };
    };
    const WHOLE =
      '<rowBreaks count="2" manualBreakCount="2">' +
      '<brk id="4" max="16383" man="1"/><brk id="10" max="16383" man="1"/>' +
      '</rowBreaks><colBreaks count="1" manualBreakCount="1">' +
      '<brk id="3" max="1048575" man="1"/></colBreaks>';
    // A break written `id="4"` is the one above row 5.
    const rows = await broken(WHOLE);
    rows.data.insertRows(3);
    expect(await xml(rows.wb, PART)).toContain(
      '<brk id="5" max="16383" man="1"/><brk id="11" max="16383" man="1"/>',
    );
    // A column edit moves the column breaks and leaves the row ones.
    rows.data.insertColumns('B');
    const moved = await xml(rows.wb, PART);
    expect(moved).toContain('<brk id="5" max="16383" man="1"/>');
    expect(moved).toContain(
      '<colBreaks count="1" manualBreakCount="1"><brk id="4"',
    );
    // A break of a deleted column goes, and the element goes with the last one.
    const gone = await broken(WHOLE);
    gone.data.deleteColumns('D');
    expect(await xml(gone.wb, PART)).not.toContain('colBreaks');
    // One reaching only part of the sheet refuses an edit of the axis it
    // reaches across, and follows the axis it is on as any other does.
    const part = await broken(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" min="2" max="5" man="1"/></rowBreaks>',
    );
    expect(() => part.data.insertColumns('B')).toThrow(
      /page breaks reaching part of it, which cannot follow columns yet/,
    );
    part.data.insertRows(3);
    expect(await xml(part.wb, PART)).toContain(
      '<brk id="5" min="2" max="5" man="1"/>',
    );
    // A break reaching past the last column reaches every column, so a
    // column edit runs and leaves it exactly as ExcelJS wrote it.
    const wide = await broken(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" max="16838" man="1"/></rowBreaks>',
    );
    wide.data.insertColumns('B');
    expect(await xml(wide.wb, PART)).toContain(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" max="16838" man="1"/></rowBreaks>',
    );
    wide.data.deleteColumns('B');
    expect(await xml(wide.wb, PART)).toContain('<brk id="4" max="16838"');
    // Space around the number is not part of it.
    const padded = await broken(
      '<rowBreaks count="1" manualBreakCount="1">' +
        '<brk id="4" max=" 16838 " man="1"/></rowBreaks>',
    );
    padded.data.insertColumns('B');
    expect(await xml(padded.wb, PART)).toContain('<brk id="4" max=" 16838 "');
    // A reach the schema does not spell is no reach: `1e5` looks like a
    // number past the last column to `Number` and to nothing else.
    // Nor is a no-break space the whitespace XML collapses: it stays a
    // character of the number, and no number is spelled with one.
    for (const max of [
      '1e5',
      '4294967296',
      'Infinity',
      '16383.5',
      '\u00a016838\u00a0',
      '&#xA0;16838&#xA0;',
    ]) {
      const odd = await broken(
        '<rowBreaks count="1" manualBreakCount="1">' +
          `<brk id="4" max="${max}" man="1"/></rowBreaks>`,
      );
      expect(() => odd.data.insertColumns('B')).toThrow(
        /page breaks reaching part of it, which cannot follow columns yet/,
      );
    }
    // Breaks xcelljs does not model (a fallback of markup compatibility
    // holds breaks of its own) refuse the edit, whichever axis it is.
    const foreign = await broken(
      '<rowBreaks><mc:AlternateContent xmlns:mc="urn:mc"><mc:Fallback>' +
        '<brk id="4" max="16383" man="1"/></mc:Fallback>' +
        '</mc:AlternateContent></rowBreaks>',
    );
    for (const run of [
      () => foreign.data.insertRows(1),
      () => foreign.data.insertColumns('A'),
    ])
      expect(run).toThrow(
        /page breaks holding elements xcelljs does not model/,
      );
    // A refused edit leaves them where they were.
    const kept = await broken(WHOLE);
    kept.data.cell(1048576, 1).value = 1;
    expect(() => kept.data.insertRows(1)).toThrow(/past the sheet's last row/);
    expect(await xml(kept.wb, PART)).toContain('<brk id="4" max="16383"');
  });

  it('moves the range a pivot cache reads and where a pivot table sits', async () => {
    const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const CACHE =
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml';
    const TABLE =
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml';
    const CACHE_PART = '/xl/pivotCache/pivotCacheDefinition1.xml';
    const TABLE_PART = '/xl/pivotTables/pivotTable1.xml';
    /**
     * A workbook whose pivot reads `source` of "Data" and sits at
     * `location` on "Other", related to it as Excel relates one.
     */
    const pivoted = async (
      source: string,
      location = 'A3:B6',
      on = 'Other',
      place = {
        part: TABLE_PART,
        fromSheet: '../pivotTables/pivotTable1.xml',
        toCache: '../pivotCache/pivotCacheDefinition1.xml',
      },
    ) => {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      pkg.setPart(
        CACHE_PART,
        utf8Encode(
          `<pivotCacheDefinition xmlns="${MAIN}"><cacheSource type="worksheet">` +
            `${source}</cacheSource></pivotCacheDefinition>`,
        ),
        CACHE,
      );
      pkg.setPart(
        place.part,
        utf8Encode(
          `<pivotTableDefinition xmlns="${MAIN}" name="PT1" cacheId="1">` +
            `<location ref="${location}" firstHeaderRow="1"/></pivotTableDefinition>`,
        ),
        TABLE,
      );
      await pkg.setRelationships(place.part, [
        {
          id: 'rId1',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition',
          target: place.toCache,
        },
      ]);
      await pkg.setRelationships(
        `/xl/worksheets/sheet${on === 'Other' ? 2 : 1}.xml`,
        [
          {
            id: 'rId9',
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable',
            target: place.fromSheet,
          },
          // One leading outside the package is no part to read.
          {
            id: 'rId10',
            type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable',
            target: 'http://example.com/pivot.xml',
            targetMode: 'External',
          },
        ],
      );
      const wb = await Workbook.read(await pkg.write());
      return { wb, data: wb.sheets[0]!, other: wb.sheets[1]! };
    };
    const source = '<worksheetSource ref="A1:C6" sheet="Data"/>';
    // An edit of the sheet it reads moves the range, and leaves what the
    // cache holds of those cells to be refreshed, as Excel leaves it.
    const rows = await pivoted(source);
    rows.data.insertRows(3);
    expect(await xml(rows.wb, CACHE_PART)).toContain('ref="A1:C7"');
    rows.data.deleteColumns('B');
    expect(await xml(rows.wb, CACHE_PART)).toContain('ref="A1:B7"');
    // Insert Copied Cells grows it the same way: Excel writes no cached
    // value of the copies here, as it does for a chart.
    rows.data.insertCopiedRows(2, 2, 2);
    expect(await xml(rows.wb, CACHE_PART)).toContain('ref="A1:B9"');
    // An edit past the range leaves the cache as it was written.
    rows.data.insertRows(20);
    expect(await xml(rows.wb, CACHE_PART)).toContain('ref="A1:B9"');
    // The sheet the pivot is on moves the pivot instead.
    expect(await xml(rows.wb, TABLE_PART)).toContain('ref="A3:B6"');
    rows.other.insertRows(20);
    expect(await xml(rows.wb, TABLE_PART)).toContain('ref="A3:B6"');
    rows.other.insertRows(1);
    expect(await xml(rows.wb, TABLE_PART)).toContain(
      '<location ref="A4:B7" firstHeaderRow="1"/>',
    );
    rows.other.insertColumns('A');
    expect(await xml(rows.wb, TABLE_PART)).toContain('ref="B4:C7"');
    // An edit cutting through it is refused, as Excel refuses one, and
    // nothing changes.
    const cut = await pivoted(source);
    for (const run of [
      () => cut.other.insertRows(6),
      () => cut.other.deleteRows(3),
      () => cut.other.deleteColumns('A'),
    ])
      expect(run).toThrow(/cut through a pivot table/);
    expect(await xml(cut.wb, TABLE_PART)).toContain('ref="A3:B6"');
    // Copies of the rows a pivot sits on are refused: Excel makes them a
    // pivot table of their own, which xcelljs cannot write yet.
    expect(() => cut.other.insertCopiedRows(10, 4, 3)).toThrow(
      /the copies hold a pivot table/,
    );
    // Copies of other rows of that sheet are no trouble.
    cut.other.insertCopiedRows(12, 8, 2);
    expect(await xml(cut.wb, TABLE_PART)).toContain('ref="A3:B6"');
    // A copy of the sheet a pivot is on gets a pivot table part of its
    // own reading the same cache, as Excel's copy does.
    const copied = await pivoted(source);
    const copy = copied.wb.copySheet('Other');
    let out = await OpcPackage.open(await copied.wb.write());
    const COPY_PART = '/xl/pivotTables/pivotTable2.xml';
    expect(out.partNames).toContain(COPY_PART);
    expect(utf8Decode(await out.read(COPY_PART))).toContain('ref="A3:B6"');
    expect(
      utf8Decode(await out.read('/xl/pivotTables/_rels/pivotTable2.xml.rels')),
    ).toContain('../pivotCache/pivotCacheDefinition1.xml');
    // Each follows its own sheet from there.
    copy.insertRows(1);
    out = await OpcPackage.open(await copied.wb.write());
    expect(utf8Decode(await out.read(COPY_PART))).toContain('ref="A4:B7"');
    expect(utf8Decode(await out.read(TABLE_PART))).toContain('ref="A3:B6"');
    // A copy of the copy gets one of its own as well.
    copied.wb.copySheet(copy.name);
    out = await OpcPackage.open(await copied.wb.write());
    expect(
      utf8Decode(await out.read('/xl/pivotTables/pivotTable3.xml')),
    ).toContain('ref="A4:B7"');
    // A copy reads its cache from where the copy is, so a copy of it
    // reads the same cache wherever the original part lay.
    const away2 = await pivoted(source, 'A3:B6', 'Other', {
      part: '/xl/custom/pivots/pivotTable1.xml',
      fromSheet: '../custom/pivots/pivotTable1.xml',
      toCache: '../../pivotCache/pivotCacheDefinition1.xml',
    });
    const first = away2.wb.copySheet('Other');
    away2.wb.copySheet(first.name);
    out = await OpcPackage.open(await away2.wb.write());
    for (const part of ['pivotTable1', 'pivotTable2'])
      expect(
        utf8Decode(await out.read(`/xl/pivotTables/_rels/${part}.xml.rels`)),
      ).toContain('Target="../pivotCache/pivotCacheDefinition1.xml"');
    // A pivot table relating to a part of its own (a slicer) is refused.
    const sliced = await pivoted(source);
    const pkg2 = await OpcPackage.open(await sliced.wb.write());
    await pkg2.setRelationships(TABLE_PART, [
      ...(await pkg2.relationships(TABLE_PART)),
      { id: 'rId8', type: 'urn:slicer', target: '../slicers/slicer1.xml' },
    ]);
    const reopened = await Workbook.read(await pkg2.write());
    expect(() => reopened.copySheet('Other')).toThrow(
      /a pivot table of it relates to other parts/,
    );
    // A pivot table part that cannot be read refuses the copy before it
    // is made, so no sheet is left short of a part.
    const broken = await pivoted(source);
    const pkg4 = await OpcPackage.open(await broken.wb.write());
    pkg4.setPart(
      TABLE_PART,
      utf8Encode('<pivotTableDefinition><location ref="A3:B6"'),
      TABLE,
    );
    const unread = await Workbook.read(await pkg4.write());
    expect(() => unread.copySheet('Other')).toThrow(
      /a pivot table of it cannot be read/,
    );
    expect(unread.sheets).toHaveLength(2);
    // One reading a cache outside the package keeps the target it has.
    const away = await pivoted(source);
    const pkg3 = await OpcPackage.open(await away.wb.write());
    await pkg3.setRelationships(TABLE_PART, [
      {
        id: 'rId1',
        type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition',
        target: 'http://example.com/cache.xml',
        targetMode: 'External',
      },
    ]);
    const far = await Workbook.read(await pkg3.write());
    far.copySheet('Other');
    out = await OpcPackage.open(await far.write());
    expect(
      utf8Decode(await out.read('/xl/pivotTables/_rels/pivotTable2.xml.rels')),
    ).toContain('http://example.com/cache.xml');
    // A pivot on the sheet it reads follows both at once.
    const same = await pivoted(source, 'E3:F6', 'Data');
    same.data.insertRows(1);
    expect(await xml(same.wb, CACHE_PART)).toContain('ref="A2:C7"');
    expect(await xml(same.wb, TABLE_PART)).toContain('ref="E4:F7"');
    // A source xcelljs cannot read is refused rather than left behind.
    const refused =
      /a pivot cache of the workbook names it apart from the range it reads/;
    const whole = await pivoted('<worksheetSource ref="A:C" sheet="Data"/>');
    expect(() => whole.data.insertRows(1)).toThrow(refused);
    // So is a cache consolidating ranges of several sheets, which names
    // each one in a `<rangeSet>` of its own.
    const joined = await pivoted(
      '<consolidation><rangeSets><rangeSet ref="A1:B2" sheet="Data"/>' +
        '</rangeSets></consolidation>',
    );
    expect(() => joined.data.insertRows(1)).toThrow(refused);
    const filtered = await pivoted(source, 'A3:B6');
    const pkg = await OpcPackage.open(await filtered.wb.write());
    pkg.setPart(
      TABLE_PART,
      utf8Encode(
        utf8Decode(await pkg.read(TABLE_PART)).replace(
          'firstHeaderRow="1"',
          'firstHeaderRow="1" rowPageCount="1"',
        ),
      ),
      TABLE,
    );
    const reread = await Workbook.read(await pkg.write());
    // A pivot holding page fields holds the filter lines above the range
    // it writes as well: one written at `A3:B6` with a filter row is on
    // rows 1 to 6, so an edit at row 3 cuts through it and so does one
    // taking row 1, while an insert at row 1 pushes the whole of it down.
    const report = reread.sheets[1]!;
    const through = /cut through a pivot table/;
    expect(() => report.insertRows(3)).toThrow(through);
    expect(() => report.deleteRows(1)).toThrow(through);
    report.insertRows(1, 2);
    report.insertColumns(1);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await reread.write())).read(TABLE_PART),
      ),
    ).toContain('ref="B5:C8"');
  });

  it('refuses to copy a sheet whose chart draws a pivot table of it', async () => {
    const pkg = await OpcPackage.open(new Uint8Array(readFileSync(FIXTURE)));
    const part = '/xl/charts/chart1.xml';
    const pivotSource = (name: string) =>
      `<c:pivotSource><c:name>${name}</c:name></c:pivotSource>`;
    const patch = async (name: string) => {
      const copy = await OpcPackage.open(await pkg.write());
      copy.setPart(
        part,
        utf8Encode(
          utf8Decode(await pkg.read(part)).replace(
            '<c:chart>',
            `${pivotSource(name)}<c:chart>`,
          ),
        ),
        copy.contentTypeOf(part)!,
      );
      return await Workbook.read(await copy.write());
    };
    const wb = await patch('Report!PT1');
    expect(() => wb.copySheet('Report')).toThrow(
      /draws a pivot table of it, which copying cannot bind to the copy yet/,
    );
    // One drawing a pivot of another sheet, or of another workbook, keeps
    // naming it, as its references on other sheets do.
    for (const name of ["'Other'!PT1", '[1]Report!PT1', 'PT1'])
      expect((await patch(name)).copySheet('Report').name).toBe('Report (2)');
    // Excel writes the workbook's own file name before the sheet, which
    // is no name the search of a chart's text reads when the two are
    // quoted together, so an edit of that sheet is refused by name.
    const quoted = await patch("'[Book 1.xlsx]Report'!PT1");
    expect(() => quoted.sheet('Report')!.insertRows(1)).toThrow(
      /draws a pivot table of it, which cannot follow rows yet/,
    );
    // One that cannot be read is left to the search of its text.
    const broken = await patch('Report!PT1</c:name><c:x');
    expect(() => broken.sheet('Report')!.insertRows(1)).toThrow(
      /names it apart from its references/,
    );
  });

  it('reads a chart part however its relationship writes the name', async () => {
    const pkg = await OpcPackage.open(new Uint8Array(readFileSync(FIXTURE)));
    const rels = '/xl/drawings/_rels/drawing1.xml.rels';
    pkg.setPart(
      rels,
      utf8Encode(
        utf8Decode(await pkg.read(rels)).replace(
          '../charts/chart1.xml',
          '../charts/CHART1.XML',
        ),
      ),
      pkg.contentTypeOf(rels)!,
    );
    const wb = await Workbook.read(await pkg.write());
    const report = wb.sheets[0]!;
    report.insertRows(1);
    wb.copySheet(report.name);
    const out = await OpcPackage.open(await wb.write());
    // The copy takes the chart's references as they read now, although
    // the relationship names the part in another case.
    expect(utf8Decode(await out.read('/xl/charts/chart2.xml'))).toContain(
      "<c:f>'Report (2)'!$A$3:$A$5</c:f>",
    );
  });

  it('moves rules on other sheets', () => {
    const { data, other } = workbook();
    other.addDataValidation('A1', { type: 'list', formula1: 'Data!$A$1:$A$3' });
    data.insertRows(1);
    expect(other.dataValidations[0]!.formula1).toBe('Data!$A$2:$A$4');
    const cf = workbook();
    cf.other.addConditionalFormat('A1', {
      type: 'expression',
      formula: "'Data'!$A$1>0",
      style: { font: { bold: true } },
    });
    cf.data.insertRows(1);
    expect(cf.other.conditionalFormats[0]!.formula).toBe("'Data'!$A$2>0");
    // A reference spanning sheets there cannot move.
    const span = workbook();
    span.other.addConditionalFormat('A1', {
      type: 'expression',
      formula: 'SUM(Data:Other!A1)>0',
      style: { font: { bold: true } },
    });
    expect(() => span.data.insertRows(1)).toThrow(
      /on "Other": cannot move a reference across sheets/,
    );
    expect(span.data.cell('A2').value).toEqual({ kind: 'number', value: 2 });
    // Rules that name other sheets are no obstacle.
    const fine = workbook();
    fine.other.addDataValidation('B1', { type: 'any', prompt: 'any value' });
    fine.other.addDataValidation('C1', {
      type: 'whole',
      operator: 'between',
      formula1: 1,
      formula2: 'Other!$D$1',
    });
    fine.other.addDataValidation('A1', {
      type: 'list',
      formula1: 'Other!$B$1:$B$3',
    });
    fine.other.addConditionalFormat('A1', {
      type: 'expression',
      formula: 'A1>0',
      style: { font: { bold: true } },
    });
    fine.data.insertRows(1);
    // Features removed again are no obstacle either.
    const gone = workbook();
    gone.data.cell('B9').hyperlink = 'https://example.com';
    gone.data.cell('B9').hyperlink = undefined;
    gone.data.autoFilter = 'A1:A3';
    gone.data.autoFilter = undefined;
    gone.data.cell('B9').note = 'x';
    gone.data.cell('B9').note = undefined;
    gone.data.insertRows(1);
    expect(gone.data.cell('A2').value).toEqual({ kind: 'number', value: 1 });
  });

  it('refuses elements it does not know', async () => {
    for (const [markup, error] of [
      ['<sortState ref="A1:A3"/>', /a sort state/],
      ['<cellWatches><cellWatch r="A1"/></cellWatches>', /<cellWatches>/],
      [
        '<mc:AlternateContent xmlns:mc="urn:mc"/>',
        /elements xcelljs does not model/,
      ],
    ] as const) {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
      pkg.setPart(
        '/xl/worksheets/sheet1.xml',
        utf8Encode(sheet.replace('</sheetData>', `</sheetData>${markup}`)),
      );
      const ws = (await Workbook.read(await pkg.write())).sheets[0]!;
      expect(() => ws.insertRows(1)).toThrow(error);
    }
  });

  it('checks every part of the edit before changing anything', async () => {
    // The last merge would go, but <mergeCells> holds something else too.
    const pkg = await OpcPackage.open(await workbook().wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</sheetData>',
          '</sheetData><mergeCells count="1"><mergeCell ref="B2:C2"/><z:x xmlns:z="urn:z"/></mergeCells>',
        ),
      ),
    );
    const ws = (await Workbook.read(await pkg.write())).sheets[0]!;
    expect(() => ws.deleteRows(2)).toThrow(/the last merge would go/);
    expect(ws.cell('A2').value).toEqual({ kind: 'number', value: 2 });
    expect(ws.cell('A3').value).toEqual({ kind: 'number', value: 3 });
  });

  it('finds references through sheets spanned, quoted or escaped', async () => {
    const wb = new Workbook();
    const [s1, s2, s3] = ['S1', 'S2', 'S3'].map((n) => wb.addSheet(n));
    const sum = wb.addSheet('Sum');
    sum.cell('A1').formula = 'SUM(S1:S3!A1)';
    expect(() => s2!.insertRows(1)).toThrow(/across sheets/);
    void s1;
    void s3;
    // A shared formula naming a sheet with an apostrophe.
    const book = new Workbook();
    const brien = book.addSheet("O'Brien");
    const other = book.addSheet('Other');
    for (let r = 1; r <= 3; r++) brien.cell(r, 2).value = r;
    other.cell('A1').value = { kind: 'formula', formula: "'O''Brien'!B1" };
    other.shareFormula('A1', 'A1:A2');
    brien.insertRows(2);
    expect(other.cell('A2').value).toEqual({
      kind: 'formula',
      formula: "'O''Brien'!B3",
    });
  });

  it('reads a shared formula with another workbook’s reference', () => {
    const { data } = workbook();
    data.cell('J1').value = {
      kind: 'formula',
      formula: '[1]External!B1+B1',
    };
    data.shareFormula('J1', 'J1:J2');
    data.insertRows(5);
    expect(data.cell('J2').value).toEqual({
      kind: 'formula',
      formula: '[1]External!B2+B2',
    });
    // A sheet whose shared formulas do not name the edited one keeps them.
    const { data: d2, other: o2 } = workbook();
    o2.cell('A1').value = { kind: 'formula', formula: 'C1' };
    o2.shareFormula('A1', 'A1:A2');
    d2.insertRows(1);
    expect(o2.cell('A2').value).toEqual({
      kind: 'formula',
      formula: '',
      shared: { index: 0 },
    });
  });

  it('moves threshold formulas, and refuses parts that refer to the sheet however they spell it', async () => {
    const { data, other } = workbook();
    other.addConditionalFormat('A1:A9', {
      type: 'colorScale',
      colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }],
      thresholds: [{ type: 'formula', value: 'Data!$A$1' }, { type: 'max' }],
    });
    data.insertRows(1);
    expect(other.conditionalFormats[0]).toMatchObject({
      thresholds: [{ type: 'formula', value: 'Data!$A$2' }, { type: 'max' }],
    });
    for (const [name, part, why] of [
      [
        'Data',
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource><worksheetSource ref="A1:B9" sheet="Data"/></cacheSource></pivotCacheDefinition>',
        // Its source is in another namespace: not the one xcelljs moves.
        /names it apart from the range it reads/,
      ],
      [
        'A&B',
        '<c:chartSpace xmlns:c="urn:c"><c:f>\'A&amp;B\'!$A$1:$A$3</c:f></c:chartSpace>',
        /names it apart from its references/,
      ],
    ] as const) {
      const wb = new Workbook();
      wb.addSheet(name).cell('A1').value = 1;
      const pkg = await OpcPackage.open(await wb.write());
      pkg.setPart(
        '/xl/parts/part1.xml',
        utf8Encode(part),
        name === 'Data'
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml'
          : 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
      );
      const ws = (await Workbook.read(await pkg.write())).sheets[0]!;
      expect(() => ws.insertRows(1)).toThrow(why);
    }
  });

  it('moves the autofilter however its attributes are written', async () => {
    for (const filter of [
      "<autoFilter ref='A1:A3'/>",
      '<autoFilter ref="A1&#58;A3"><sortState ref="A2:A3"><sortCondition ref="A2:A3"/></sortState></autoFilter>',
    ]) {
      const pkg = await OpcPackage.open(await workbook().wb.write());
      const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
      pkg.setPart(
        '/xl/worksheets/sheet1.xml',
        utf8Encode(sheet.replace('</sheetData>', `</sheetData>${filter}`)),
      );
      const wb = await Workbook.read(await pkg.write());
      wb.sheets[0]!.insertRows(2);
      expect(wb.sheets[0]!.autoFilter).toBe('A1:A4');
      const out = await xml(wb, '/xl/worksheets/sheet1.xml');
      if (filter.includes('sortState'))
        expect(out).toContain(
          '<sortState ref="A3:A4"><sortCondition ref="A3:A4"/></sortState>',
        );
    }
    // A sort condition whose cells are deleted goes; the rest stays.
    const pkg = await OpcPackage.open(await workbook().wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</sheetData>',
          '</sheetData><autoFilter ref="A1:B9"><sortState ref="A1:B9"><sortCondition ref="B5:B6"><filter val="1"/></sortCondition><sortCondition ref="A5:A6"/><sortCondition ref="nowhere"/></sortState></autoFilter>',
        ),
      ),
    );
    const wb = await Workbook.read(await pkg.write());
    wb.sheets[0]!.deleteRows(5, 2);
    // A sort state deleted whole goes with its conditions.
    const sorted = await OpcPackage.open(await workbook().wb.write());
    const text = utf8Decode(await sorted.read('/xl/worksheets/sheet1.xml'));
    sorted.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        text.replace(
          '</sheetData>',
          '</sheetData><autoFilter ref="A1:B9"><sortState ref="A5:B6"><sortCondition ref="A5:A6"/></sortState></autoFilter>',
        ),
      ),
    );
    const sortedBook = await Workbook.read(await sorted.write());
    sortedBook.sheets[0]!.deleteRows(5, 2);
    expect(await xml(sortedBook, '/xl/worksheets/sheet1.xml')).toContain(
      '<autoFilter ref="A1:B7"></autoFilter>',
    );
    expect(await xml(wb, '/xl/worksheets/sheet1.xml')).toContain(
      '<autoFilter ref="A1:B7"><sortState ref="A1:B7"><sortCondition ref="nowhere"/></sortState></autoFilter>',
    );
  });

  it('refuses an autofilter holding extensions, changing nothing', async () => {
    const pkg = await OpcPackage.open(await workbook().wb.write());
    const sheet = utf8Decode(await pkg.read('/xl/worksheets/sheet1.xml'));
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        sheet.replace(
          '</sheetData>',
          '</sheetData><autoFilter ref="A1:A9"><extLst><ext uri="x"><z:meta xmlns:z="urn:z" ref="A2"/></ext></extLst></autoFilter>',
        ),
      ),
    );
    const ws = (await Workbook.read(await pkg.write())).sheets[0]!;
    expect(() => ws.insertRows(2)).toThrow(/its autofilter holds extensions/);
    expect(() => ws.deleteRows(2)).toThrow(/its autofilter holds extensions/);
    expect(ws.autoFilter).toBe('A1:A9');
    expect(ws.cell('A2').value).toEqual({ kind: 'number', value: 2 });
    // An element in another namespace, directly inside.
    const foreign = await OpcPackage.open(await workbook().wb.write());
    const text = utf8Decode(await foreign.read('/xl/worksheets/sheet1.xml'));
    foreign.setPart(
      '/xl/worksheets/sheet1.xml',
      utf8Encode(
        text.replace(
          '</sheetData>',
          '</sheetData><autoFilter ref="A1:A9"><z:x xmlns:z="urn:z" ref="A2"/></autoFilter>',
        ),
      ),
    );
    const other = (await Workbook.read(await foreign.write())).sheets[0]!;
    expect(() => other.insertRows(2)).toThrow(
      /its autofilter holds extensions/,
    );
  });

  it('reads chart and pivot parts the way the parser does', async () => {
    const parts: [string, string, string, boolean][] = [
      // An attribute written with spaces around `=`.
      [
        'Data',
        'pivotCacheDefinition',
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource><worksheetSource sheet = "Data" ref="A1:A2"/></cacheSource></pivotCacheDefinition>',
        true,
      ],
      // A sheet really named `A&amp;B`, referenced as `A&#38;amp;B`.
      [
        'A&amp;B',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:f>\'A&#38;amp;B\'!$A$1:$A$2</c:f></c:chartSpace>',
        true,
      ],
      // Not that sheet: `A&B`.
      [
        'A&amp;B',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:f>\'A&amp;B\'!$A$1:$A$2</c:f></c:chartSpace>',
        false,
      ],
      // A part that is not well-formed is searched as text.
      [
        'Data',
        'pivotCacheDefinition',
        '<pivotCacheDefinition><worksheetSource sheet="Data"',
        true,
      ],
      ['Data', 'chart', '<c:chartSpace><c:f>Other!A1', false],
      [
        'Data',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:f><![CDATA[Data!$A$1]]></c:f></c:chartSpace>',
        true,
      ],
      // Pieces of one text, split by CDATA or a comment, are read together.
      [
        'Data',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:f>Da<![CDATA[ta!]]>$A$1:$A$3</c:f></c:chartSpace>',
        true,
      ],
      [
        'Data',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:f>Da<!-- x -->ta!$A$1<?pi x?></c:f></c:chartSpace>',
        true,
      ],
      // But not across tags.
      [
        'Data',
        'chart',
        '<c:chartSpace xmlns:c="urn:c"><c:v>Da</c:v><c:f>ta!$A$1</c:f></c:chartSpace>',
        false,
      ],
    ];
    for (const [name, kind, part, refused] of parts) {
      const wb = new Workbook();
      wb.addSheet(name).cell('A1').value = 1;
      const pkg = await OpcPackage.open(await wb.write());
      pkg.setPart(
        '/xl/parts/part1.xml',
        utf8Encode(part),
        kind === 'chart'
          ? 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
      );
      const ws = (await Workbook.read(await pkg.write())).sheets[0]!;
      if (refused)
        expect(() => ws.insertRows(1)).toThrow(
          kind === 'chart'
            ? /names it apart from its references/
            : /names it apart from the range it reads/,
        );
      else ws.insertRows(1);
    }
  });
});

describe('pictures following rows', () => {
  const png = new Uint8Array(24);
  png.set([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48,
    0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1,
  ]);
  const build = () => {
    const { wb, data } = workbook();
    data.addImage({ data: png, at: 'M4', name: 'One' });
    data.addImage({ data: png, at: 'M6:N9', name: 'Two' });
    data.addImage({ data: png, at: 'O4:O5', name: 'Gone' });
    data.addImage({ data: png, at: 'C5', offset: { y: 8 }, name: 'Off' });
    return { wb, data };
  };
  const places = (ws: Worksheet) =>
    ws.images.map(({ name, anchor }) =>
      anchor.type === 'twoCell'
        ? `${name} ${anchor.from.cell}:${anchor.to.cell}`
        : anchor.type === 'oneCell'
          ? `${name} ${anchor.from.cell}+${anchor.from.y}`
          : name,
    );

  // As Excel moves them (checked against Excel).
  it('moves pictures as Excel does, added here or read from the file', async () => {
    for (const [edit, expected] of [
      [
        (ws: Worksheet) => ws.insertRows(4),
        ['One M5+0', 'Two M7:O11', 'Gone O5:P7', 'Off C6+8'],
      ],
      [
        (ws: Worksheet) => ws.deleteRows(3, 3),
        ['One M3+0', 'Two M3:O7', 'Off C3+0'],
      ],
      [
        (ws: Worksheet) => ws.insertRows(10),
        ['One M4+0', 'Two M6:O10', 'Gone O4:P6', 'Off C5+8'],
      ],
    ] as const) {
      const memory = build();
      edit(memory.data);
      expect(places(memory.data)).toEqual(expected);
      const read = await Workbook.read(await build().wb.write());
      edit(read.sheets[0]!);
      expect(places(read.sheets[0]!)).toEqual(expected);
      // And both write the same drawing.
      expect(await xml(memory.wb, '/xl/drawings/drawing1.xml')).toBe(
        await xml(read, '/xl/drawings/drawing1.xml'),
      );
    }
  });

  it('refuses moving cells a shape’s text is linked to, on any sheet', async () => {
    const linked = async (sheet: 'Data' | 'Other', link: string) => {
      const { wb, data, other } = workbook();
      data.cell('A2').value = 42;
      (sheet === 'Data' ? data : other).addImage({ data: png, at: 'H2' });
      const pkg = await OpcPackage.open(await wb.write());
      const drawing = utf8Decode(await pkg.read('/xl/drawings/drawing1.xml'));
      pkg.setPart(
        '/xl/drawings/drawing1.xml',
        utf8Encode(
          drawing.replace(
            '</xdr:wsDr>',
            `<xdr:twoCellAnchor><xdr:from><xdr:col>9</xdr:col><xdr:row>20</xdr:row></xdr:from><xdr:to><xdr:col>10</xdr:col><xdr:row>22</xdr:row></xdr:to>` +
              `<xdr:sp macro="" textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="20" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
          ),
        ),
        'application/vnd.openxmlformats-officedocument.drawing+xml',
      );
      return (await Workbook.read(await pkg.write())).sheets[0]!;
    };
    // On another sheet, linked to the cells that move.
    const away = await linked('Other', 'Data!$A$2');
    expect(() => away.insertRows(1)).toThrow(
      /cannot insert rows on "Data": on "Other": a shape's text is linked to Data!\$A\$2/,
    );
    expect(away.cell('A2').value).toEqual({ kind: 'number', value: 42 });
    // Cells below the link, or another sheet's: nothing to refuse.
    (await linked('Other', 'Data!$A$2')).insertRows(5);
    (await linked('Other', 'Other!$A$2')).insertRows(1);
    // On the sheet itself, a link without a sheet name.
    const here = await linked('Data', '=$A$2');
    expect(() => here.deleteRows(1)).toThrow(/text is linked to =\$A\$2/);
    here.insertRows(3);
    expect(here.images).toHaveLength(1);
  });

  it('removes the drawing with its last picture, and refuses deleting charts', async () => {
    const { wb, data } = workbook();
    data.addImage({ data: png, at: 'B2:C3', name: 'Only' });
    data.deleteRows(2, 2);
    expect(data.images).toEqual([]);
    const pkg = await OpcPackage.open(await wb.write());
    expect(pkg.has('/xl/drawings/drawing1.xml')).toBe(false);
    expect(await xml(wb, '/xl/worksheets/sheet1.xml')).not.toContain(
      '<drawing',
    );
    // A chart (here a shape frame) whose rows all go is refused.
    const charted = build();
    const source = await OpcPackage.open(await charted.wb.write());
    const drawing = utf8Decode(await source.read('/xl/drawings/drawing1.xml'));
    source.setPart(
      '/xl/drawings/drawing1.xml',
      utf8Encode(
        drawing.replace(
          '</xdr:wsDr>',
          '<xdr:twoCellAnchor><xdr:from><xdr:col>5</xdr:col><xdr:row>9</xdr:row></xdr:from><xdr:to><xdr:col>6</xdr:col><xdr:row>11</xdr:row><xdr:rowOff>95250</xdr:rowOff></xdr:to>' +
            '<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="20" name="Rect"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>',
        ),
      ),
      'application/vnd.openxmlformats-officedocument.drawing+xml',
    );
    const read = await Workbook.read(await source.write());
    const sheet = read.sheets[0]!;
    expect(() => sheet.deleteRows(10, 3)).toThrow(
      /cannot delete rows on "Data": it would delete a chart or shape/,
    );
    expect(sheet.cell('A10').value).toEqual({ kind: 'number', value: 10 });
    // Rows that leave some of it: it shrinks, as Excel does.
    sheet.deleteRows(12, 1);
    expect(await xml(read, '/xl/drawings/drawing1.xml')).toContain(
      '<xdr:to><xdr:col>6</xdr:col><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>',
    );
  });
});

describe('inserting and deleting columns', () => {
  const png = new Uint8Array(24);
  png.set([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48,
    0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1,
  ]);
  // The workbook checked against Excel.
  const build = () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    const other = wb.addSheet('Other');
    for (let c = 1; c <= 16; c++) ws.cell(1, c).value = c;
    ws.cell('C2').formula = 'A1+B1';
    ws.cell('D2').formula = 'SUM(A1:F1)';
    ws.cell('H2').formula = 'SUM($C$1:$E$1)';
    other.cell('A1').formula = 'Data!E1';
    other.cell('A2').formula = 'SUM(Data!B:D)';
    for (const c of ['C', 'D', 'E']) ws.column(c).width = 20;
    ws.column('H').width = 5;
    ws.merge('G3:H3');
    for (let r = 5; r <= 8; r++)
      for (let c = 1; c <= 6; c++) ws.cell(r, c).value = r * 10 + c;
    ws.autoFilter = 'A5:F8';
    ws.addTable({ name: 'Tab', ref: 'J10:K12', columns: ['p', 'q'] });
    ws.cell('E4').note = 'n';
    ws.addImage({ data: png, at: 'F5:G7', name: 'Two' });
    ws.addImage({ data: png, at: 'C9', name: 'One' });
    ws.cell('F3').hyperlink = 'https://example.com';
    ws.addDataValidation('D3:F3', { type: 'list', formula1: '$B$1:$C$1' });
    ws.addConditionalFormat('E4:G4', {
      type: 'expression',
      formula: 'E1>0',
      style: { font: { bold: true } },
    });
    return wb;
  };
  // As read from a file, with filtered columns and a name added.
  const read = async () => {
    const pkg = await OpcPackage.open(await build().write());
    const patch = async (part: string, edit: (text: string) => string) =>
      pkg.setPart(
        part,
        utf8Encode(edit(utf8Decode(await pkg.read(part)))),
        part.endsWith('workbook.xml')
          ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml'
          : 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
    await patch('/xl/worksheets/sheet1.xml', (t) =>
      t.replace(
        '<autoFilter ref="A5:F8"/>',
        '<autoFilter ref="A5:F8"><filterColumn colId="3"><filters><filter val="54"/></filters></filterColumn>' +
          '<filterColumn colId="5"><filters><filter val="56"/></filters></filterColumn></autoFilter>',
      ),
    );
    await patch('/xl/workbook.xml', (t) =>
      t.replace(
        '<definedNames>',
        '<definedNames><definedName name="Rng">Data!$C$1:$E$1</definedName>',
      ),
    );
    return Workbook.read(await pkg.write());
  };
  const state = async (wb: Workbook) => {
    const ws = wb.sheets[0]!;
    const sheet = await xml(wb, '/xl/worksheets/sheet1.xml');
    const names = await xml(wb, '/xl/workbook.xml');
    return {
      values: Array.from({ length: 18 }, (_, i) => {
        const v = ws.cell(1, i + 1).value;
        return v.kind === 'number' ? v.value : null;
      }),
      formulas: Array.from({ length: 18 }, (_, i) => {
        const v = ws.cell(2, i + 1).value;
        return v.kind === 'formula' ? v.formula : null;
      }).filter((f) => f !== null),
      other: [1, 2].map(
        (r) => (wb.sheets[1]!.cell(r, 1).value as { formula: string }).formula,
      ),
      widths: Array.from({ length: 9 }, (_, i) => ws.column(i + 1).width),
      merges: ws.merges,
      filter: ws.autoFilter,
      colIds: [...sheet.matchAll(/colId="(\d+)"/g)].map((m) => m[1]),
      name: /name="Rng">([^<]*)</.exec(names)?.[1],
      tables: ws.tables.map((t) => t.ref),
      notes: ws.notes.map((n) => n.address),
      images: ws.images.map(({ name, anchor }) =>
        anchor.type === 'twoCell'
          ? `${name} ${anchor.from.cell}:${anchor.to.cell}`
          : `${name} ${(anchor as { from: { cell: string } }).from.cell}`,
      ),
      links: sheet.match(/<hyperlink [^>]*ref="[^"]*"/g),
      validations: ws.dataValidations.map((v) => [v.ranges, v.formula1]),
      formats: ws.conditionalFormats.map((f) => [
        f.ranges,
        (f as { formula?: string }).formula,
      ]),
    };
  };

  it('moves everything as Excel does', async () => {
    // Two columns inserted at C (Excel's results; widths differ: Excel gives
    // the new columns the left column's).
    const inserted = await read();
    inserted.sheets[0]!.insertColumns('C', 2);
    expect(await state(inserted)).toEqual({
      values: [
        1,
        2,
        null,
        null,
        3,
        4,
        5,
        6,
        7,
        8,
        9,
        10,
        11,
        12,
        13,
        14,
        15,
        16,
      ],
      formulas: ['A1+B1', 'SUM(A1:H1)', 'SUM($E$1:$G$1)'],
      other: ['Data!G1', 'SUM(Data!B:F)'],
      widths: [
        undefined,
        undefined,
        undefined,
        undefined,
        20,
        20,
        20,
        undefined,
        undefined,
      ],
      merges: ['I3:J3'],
      filter: 'A5:H8',
      colIds: ['5', '7'],
      name: 'Data!$E$1:$G$1',
      tables: ['L10:M12'],
      notes: ['G4'],
      images: ['Two H5:J8', 'One E9'],
      links: ['<hyperlink ref="H3"'],
      validations: [[['F3:H3'], '$B$1:$E$1']],
      formats: [[['G4:I4'], 'G1>0']],
    });
    // Column D deleted (Excel's results): the filter on it goes.
    const deleted = await read();
    deleted.sheets[0]!.deleteColumns(4);
    expect(await state(deleted)).toEqual({
      values: [
        1,
        2,
        3,
        5,
        6,
        7,
        8,
        9,
        10,
        11,
        12,
        13,
        14,
        15,
        16,
        null,
        null,
        null,
      ],
      formulas: ['A1+B1', 'SUM($C$1:$D$1)'],
      other: ['Data!D1', 'SUM(Data!B:C)'],
      widths: [
        undefined,
        undefined,
        20,
        20,
        undefined,
        undefined,
        5,
        undefined,
        undefined,
      ],
      merges: ['F3:G3'],
      filter: 'A5:E8',
      colIds: ['4'],
      name: 'Data!$C$1:$D$1',
      tables: ['I10:J12'],
      notes: ['D4'],
      images: ['Two E5:G8', 'One C9'],
      links: ['<hyperlink ref="E3"'],
      validations: [[['D3:E3'], '$B$1:$C$1']],
      formats: [[['D4:F4'], 'D1>0']],
    });
    // The same edit on the workbook built in memory moves the same way.
    const memory = build();
    memory.sheets[0]!.insertColumns(3, 2);
    const moved = await state(memory);
    const fromFile = await state(inserted);
    // Drawings and notes the patches leave alone: written the same.
    for (const part of [
      '/xl/drawings/drawing1.xml',
      '/xl/drawings/vmlDrawing1.vml',
      '/xl/comments1.xml',
    ])
      expect(await xml(memory, part)).toBe(await xml(inserted, part));
    expect({ ...moved, colIds: [], name: undefined }).toEqual({
      ...fromFile,
      colIds: [],
      name: undefined,
    });
  });

  it('removes a table whose columns all go, and refuses what cannot follow', async () => {
    const wb = await read();
    const ws = wb.sheets[0]!;
    ws.deleteColumns('J', 2);
    expect(ws.tables).toEqual([]);
    expect(() => ws.insertColumns('B')).not.toThrow();
    const cut = await read();
    cut.sheets[0]!.addTable({
      name: 'Below',
      ref: 'J14:K15',
      columns: ['s', 't'],
    });
    expect(() => cut.sheets[0]!.insertColumns('K')).toThrow(
      /cannot insert columns on "Data": it would cut into several tables at once \("Tab", "Below"\)/,
    );
    expect(cut.sheets[0]!.cell('K1').value).toEqual({
      kind: 'number',
      value: 11,
    });
    // A cell pushed past the last column, an array formula cut into.
    const { data } = workbook();
    data.cell('XFD1').value = 1;
    expect(() => data.insertColumns('A')).toThrow(
      /cannot insert columns on "Data": it would push column XFD past the sheet's last column/,
    );
    const array = workbook().data;
    array.cell('C1').value = {
      kind: 'formula',
      formula: 'B1:C2*2',
      array: { ref: 'C1:D2' },
    };
    expect(() => array.deleteColumns('D')).toThrow(
      /change part of the array formula C1:D2/,
    );
    array.insertColumns('A');
    expect(array.cell('D1').value).toMatchObject({ array: { ref: 'D1:E2' } });
    array.deleteColumns('A', 1);
    expect(array.cell('C1').value).toMatchObject({ array: { ref: 'C1:D2' } });
    array.deleteColumns('C', 2);
    expect(array.cell('C1').value).toEqual({ kind: 'empty' });
  });

  it('drops <cols> with its last range', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    data.deleteColumns('C');
    expect(data.column('C').width).toBeUndefined();
    expect(await xml(wb, '/xl/worksheets/sheet1.xml')).not.toContain('<cols');
    const read = await Workbook.read(
      await (() => {
        const w = workbook();
        w.data.column('C').width = 12;
        return w.wb.write();
      })(),
    );
    read.sheets[0]!.deleteColumns('B', 2);
    expect(await xml(read, '/xl/worksheets/sheet1.xml')).not.toContain('<cols');
  });

  /** The first sheet of a copy of `wb` whose `<cols>` markup is replaced. */
  async function withCols(
    wb: Workbook,
    cols: string,
    onRoot = '',
  ): Promise<{
    book: Workbook;
    sheet: Worksheet;
    text: () => Promise<string>;
  }> {
    const part = '/xl/worksheets/sheet1.xml';
    const pkg = await OpcPackage.open(await wb.write());
    const text = utf8Decode(await pkg.read(part))
      .replace(
        '<worksheet ',
        `<worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:z="urn:z" xmlns:y="urn:y" mc:Ignorable="z"${onRoot} `,
      )
      .replace(/<cols>.*<\/cols>/, cols);
    expect(text).toContain(cols);
    pkg.setPart(
      part,
      utf8Encode(text),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const read = await Workbook.read(await pkg.write());
    return { book: read, sheet: read.sheets[0]!, text: () => xml(read, part) };
  }

  const MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const MAIN_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const COL_C = '<col min="3" max="3" width="12" customWidth="1"/>';
  const COL_E = '<col min="5" max="5" width="20" customWidth="1"/>';

  it('keeps markup inside <cols> that is not a <col>', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    data.column('E').width = 20;
    data.cell('G1').value = 'g';
    // Excel 16.115 opened each of these and drew the <col> widths as
    // written (2026-11-25). The wrappers hold a <col> of their own, and
    // Excel left that column at the default width whether or not its
    // namespace was declared mc:Ignorable, so it reads past the whole
    // element: the markup between the <col>s is inert.
    for (const markup of [
      '<z:meta a="1"/>',
      '<z:meta><z:inner/>text<col min="4" max="4" width="40"/></z:meta>',
      '<y:meta><col min="4" max="4" width="40"/></y:meta>',
      '<col xmlns="urn:foreign" min="4" max="4" key="keep"/>',
    ]) {
      const { sheet, text } = await withCols(
        wb,
        `<cols>${COL_C}${markup}${COL_E}</cols>`,
      );
      expect(sheet.column('C').width).toBe(12);
      // A width change rewrites <cols>, and the markup stays between them.
      sheet.column('C').width = 30;
      expect(await text()).toContain(
        `<col min="3" max="3" width="30" customWidth="1"/>${markup}`,
      );
      // So do inserts and deletes, which move the ranges around it.
      sheet.insertColumns('A', 2);
      expect(sheet.column('E').width).toBe(30);
      sheet.deleteColumns('A');
      expect(sheet.column('D').width).toBe(30);
      const after = await text();
      expect(after).toContain(markup);
      expect(after).toContain('<col min="4" max="4" width="30"');
      expect(sheet.cell('H1').value).toEqual({ kind: 'string', value: 'g' });
      // A column copy rewrites <cols> the same way.
      sheet.insertCopiedColumns('A', 'D');
      expect(sheet.column('A').width).toBe(30);
      expect(sheet.column('E').width).toBe(30);
      expect(await text()).toContain(markup);
    }
  });

  it('rewrites each <cols> from what was read out of it', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    // CT_Worksheet allows more than one <cols>, and each may declare
    // namespaces of its own: the markup of the first must not be written
    // into the second, where its prefix is unbound.
    const { book, sheet, text } = await withCols(
      wb,
      `<cols xmlns:w="urn:w"><col min="2" max="2" width="9"/><w:meta/></cols><cols>${COL_C}</cols>`,
    );
    sheet.insertColumns('A');
    const after = await text();
    expect(after).toContain(
      '<cols xmlns:w="urn:w"><col min="3" max="3" width="9"/><w:meta/></cols>',
    );
    expect(after).toContain(
      '<cols><col min="4" max="4" width="12" customWidth="1"/></cols>',
    );
    // Each block is rewritten in place, so nothing is duplicated.
    expect(after.match(/<col /g)).toHaveLength(2);
    const back = (await Workbook.read(await book.write())).sheets[0]!;
    expect([back.column('C').width, back.column('D').width]).toEqual([9, 12]);
    // A block that loses its last <col> goes with it, markup and all.
    const { sheet: second, text: secondText } = await withCols(
      wb,
      `<cols><col min="2" max="2" width="9"/></cols><cols>${COL_C}</cols>`,
    );
    second.deleteColumns('C');
    expect(await secondText()).toContain(
      '<cols><col min="2" max="2" width="9"/></cols><sheetData>',
    );
  });

  it('keeps a column in the <cols> it was read from', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    // Changing one column splits its range; the pieces, the changed one
    // included, stay in their own <cols>, where their namespace is bound.
    const { sheet, text } = await withCols(
      wb,
      `<cols>${COL_C}</cols>` +
        '<cols xmlns:q="urn:q"><col min="5" max="7" width="9" q:foo="1"/></cols>',
    );
    sheet.column('F').width = 20;
    expect(await text()).toContain(
      '<cols xmlns:q="urn:q"><col min="5" max="5" width="9" q:foo="1"/>' +
        '<col min="6" max="6" width="20" q:foo="1" customWidth="1"/>' +
        '<col min="7" max="7" width="9" q:foo="1"/></cols>',
    );
    // Copying it would write it beside its new neighbour, in the other
    // <cols>, where `q` is unbound.
    expect(() => sheet.insertCopiedColumns('A', 'F')).toThrow(
      /a copied column carries an attribute of another namespace, which cannot follow it between <cols> elements/,
    );
    // Kept markup is stranded per <cols>, not across all of them: the
    // second block still has a <col>, but the first would be left without.
    const { sheet: marked } = await withCols(
      wb,
      `<cols xmlns:w="urn:w">${COL_C}<w:meta/></cols>` +
        '<cols><col min="5" max="5" width="9"/></cols>',
    );
    expect(() => marked.deleteColumns('C')).toThrow(
      /would be left holding only the markup xcelljs keeps/,
    );
    expect(() => {
      marked.column('C').width = undefined;
    }).toThrow(/would be left holding only the markup xcelljs keeps/);
    // The other block may lose its own <col> freely.
    marked.deleteColumns('E');
    expect(marked.column('C').width).toBe(12);
  });

  it('refuses a column edit that would leave only the kept markup', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    const markup = '<z:meta/>';
    const { sheet, text } = await withCols(
      wb,
      `<cols>${COL_C}${markup}</cols>`,
    );
    // Excel would not open a <cols> with no <col> in it (16.115,
    // 2026-11-25), so the last one cannot go while the markup is held.
    for (const edit of [
      () => sheet.deleteColumns('C'),
      () => {
        sheet.column('C').width = undefined;
      },
    ])
      expect(edit).toThrow(
        /column definitions \(<cols>\) would be left holding only the markup xcelljs keeps, which Excel will not open/,
      );
    // Deleting a column that leaves a <col> behind is fine.
    sheet.insertColumns('A');
    sheet.deleteColumns('A');
    expect(await text()).toContain(markup);
  });

  it('refuses to rewrite <cols> holding extensions', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    data.cell('E1').value = 'e';
    // Markup that cannot simply ride along: a child of a <col> has nowhere
    // to go when that <col> splits, Markup Compatibility may hold <col>
    // elements the model never sees (Excel drew the mc:Fallback width,
    // 16.115 2026-11-25), and a rebound <cols> is not the one we write.
    const alternate =
      '<mc:AlternateContent><mc:Choice Requires="z">' +
      '<col min="4" max="4" width="40" customWidth="1"/></mc:Choice>' +
      '<mc:Fallback><col min="4" max="4" width="5" customWidth="1"/>' +
      '</mc:Fallback></mc:AlternateContent>';
    for (const cols of [
      `<cols><col min="3" max="3" width="12" customWidth="1"><z:meta/></col></cols>`,
      `<cols>${COL_C}${alternate}</cols>`,
      // mc:AlternateContent spelled with MC as the default namespace.
      `<cols>${COL_C}<AlternateContent xmlns="${MC_NS}"><Fallback>` +
        `<col xmlns="${MAIN_NS}" min="5" max="5" width="40"/>` +
        `</Fallback></AlternateContent></cols>`,
      // mc:ProcessContent says to read what is inside, so a <col> may hide
      // there; it is named on <cols> here and on <worksheet> below.
      `<cols mc:ProcessContent="z:wrap">${COL_C}<z:wrap>` +
        `<col min="5" max="5" width="40"/></z:wrap></cols>`,
    ]) {
      const { sheet, text } = await withCols(wb, cols);
      for (const edit of [
        () => sheet.insertColumns('A'),
        () => sheet.deleteColumns('C'),
        () => sheet.insertCopiedColumns('E', 'A'),
        () => {
          sheet.column('C').width = 30;
        },
      ])
        expect(edit).toThrow(
          /column definitions \(<cols>\) hold extensions, which would be lost/,
        );
      // Rows and cells still move, and <cols> is written back as it was.
      sheet.insertRows(1);
      expect(sheet.cell('E2').value).toEqual({ kind: 'string', value: 'e' });
      expect(await text()).toContain(cols);
    }
    // An edit right of every <col> range leaves <cols> alone, so it is fine.
    const { sheet, text } = await withCols(
      wb,
      `<cols><col min="3" max="3" width="12" customWidth="1"><z:meta/></col></cols>`,
    );
    sheet.insertColumns('D');
    expect(sheet.cell('F1').value).toEqual({ kind: 'string', value: 'e' });
    expect(await text()).toContain('<z:meta/></col>');
    // mc:ProcessContent on the root reaches into every <cols> below it.
    const onRoot = await withCols(
      wb,
      `<cols>${COL_C}<z:wrap><col min="5" max="5" width="40"/></z:wrap></cols>`,
      ' mc:ProcessContent="z:wrap"',
    );
    expect(() => onRoot.sheet.insertColumns('A')).toThrow(
      /hold extensions, which would be lost/,
    );
    // A <cols> rebound into another namespace holds no column this model
    // knows, so only what would rewrite it is refused; the rest moves.
    const rebound = await withCols(
      wb,
      `<cols xmlns="urn:other">${COL_C}</cols>`,
    );
    expect(rebound.sheet.column('C').width).toBeUndefined();
    expect(() => {
      rebound.sheet.column('C').width = 30;
    }).toThrow(/hold extensions, which would be lost/);
    expect(() => rebound.sheet.insertCopiedColumns('E', 'A')).toThrow(
      /hold extensions, which would be lost/,
    );
    rebound.sheet.insertColumns('A');
    expect(await rebound.text()).toContain(
      `<cols xmlns="urn:other">${COL_C}</cols>`,
    );
  });

  it('moves a <col> spelled with a prefix of its own', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const { sheet } = await withCols(
      wb,
      `<cols><m:col xmlns:m="${main}" min="3" max="3" width="12" customWidth="1"/></cols>`,
    );
    expect(sheet.column('C').width).toBe(12);
    sheet.insertColumns('A');
    expect(sheet.column('D').width).toBe(12);
    // One that rebinds the default namespace keeps its width once written.
    const { sheet: aliased, text } = await withCols(
      wb,
      `<cols><m:col xmlns:m="${main}" xmlns="urn:foreign" min="3" max="3" width="12" customWidth="1"/></cols>`,
    );
    aliased.insertColumns('A');
    expect(await text()).toContain('<col min="4" max="4" xmlns:m=');
    expect(aliased.column('D').width).toBe(12);
  });

  it('checks its arguments', () => {
    const { data } = workbook();
    expect(() => data.insertColumns(0)).toThrow(
      /column must be a whole number/,
    );
    expect(() => data.insertColumns('1A')).toThrow(/invalid column: 1A/);
    expect(() => data.insertColumns(1, 0)).toThrow(/count must be/);
    expect(() => data.deleteColumns('XFD', 2)).toThrow(
      /columns 16384 to 16385 go past the last column/,
    );
    data.deleteColumns('XFD');
  });
});

describe('inserting and deleting columns inside tables', () => {
  const SHEET =
    'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
  // The workbook checked against Excel: a table with
  // a filtered column, a totals row and a calculated column, and formulas
  // naming its columns on its sheet, another sheet and in a defined name.
  const build = async (totals = 'SUBTOTAL(109,T[b])') => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    const other = wb.addSheet('Other');
    ws.addTable({ name: 'T', ref: 'B2:E5', columns: ['a', 'b', 'c', 'd'] });
    for (let r = 3; r <= 5; r++) {
      ws.cell(r, 2).value = r;
      ws.cell(r, 3).value = r * 10;
      ws.cell(r, 4).value = r * 100;
      ws.cell(r, 5).formula = 'T[[#This Row],[a]]*2';
    }
    ws.cell('B6').value = 'Total';
    ws.cell('C6').formula = 'SUBTOTAL(109,T[b])';
    ws.cell('G2').formula = 'SUM(T[b])';
    ws.cell('H2').formula = 'SUM(T[[a]:[c]])';
    ws.cell('I2').formula = 'COUNTA(T[#All])';
    ws.cell('J2').formula = 'SUM(C3:C5)';
    other.cell('A1').formula = 'SUM(T[b])+Data!C3';
    const pkg = await OpcPackage.open(await wb.write());
    const patch = async (
      part: string,
      type: string,
      edit: (text: string) => string,
    ) =>
      pkg.setPart(
        part,
        utf8Encode(edit(utf8Decode(await pkg.read(part)))),
        type,
      );
    await patch(
      '/xl/tables/table1.xml',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
      (t) =>
        t
          .replace(
            'ref="B2:E5" headerRowCount="1" totalsRowShown="0"',
            'ref="B2:E6" headerRowCount="1" totalsRowCount="1"',
          )
          .replace(
            '<autoFilter ref="B2:E5"/>',
            '<autoFilter ref="B2:E5"><filterColumn colId="2"><filters><filter val="400"/><filter val="500"/></filters></filterColumn></autoFilter>',
          )
          .replace('name="a"/>', 'name="a" totalsRowLabel="Total"/>')
          .replace(
            'name="c"/>',
            `name="c" totalsRowFunction="custom"><totalsRowFormula>${totals}*2</totalsRowFormula></tableColumn>`,
          )
          .replace(
            'name="d"/>',
            'name="d"><calculatedColumnFormula>T[[#This Row],[a]]*2</calculatedColumnFormula></tableColumn>',
          ),
    );
    await patch('/xl/worksheets/sheet1.xml', SHEET, (t) =>
      t.replace(
        '</row></sheetData>',
        `<c r="D6"><f>${totals}*2</f></c></row>` +
          '<row r="8"><c r="A8"><f t="shared" ref="A8:A9" si="0">SUM(T[b])+B8</f></c></row>' +
          '<row r="9"><c r="A9"><f t="shared" si="0"/></c></row></sheetData>',
      ),
    );
    await patch(
      '/xl/workbook.xml',
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
      (t) =>
        t.replace(
          '</sheets>',
          '</sheets><definedNames><definedName name="Bs">T[b]</definedName><definedName name="As">T[a]</definedName></definedNames>',
        ),
    );
    return { pkg, wb: await Workbook.read(await pkg.write()) };
  };
  const formulas = (ws: Worksheet, row: number) =>
    Array.from({ length: 10 }, (_, i) => ws.cell(row, i + 1).formula ?? null);
  const headers = (ws: Worksheet) =>
    Array.from({ length: 7 }, (_, i) => {
      const v = ws.cell(2, i + 2).value;
      return v.kind === 'string' ? v.value : null;
    });

  it('adds table columns named Column<n>, with their header cells', async () => {
    const { wb } = await build();
    const ws = wb.sheets[0]!;
    ws.insertColumns('C', 2);
    // As Excel does, but Excel names them in its own language (열1, …).
    expect(ws.tables[0]).toMatchObject({
      ref: 'B2:G6',
      columns: ['a', 'Column1', 'Column2', 'b', 'c', 'd'],
    });
    expect(headers(ws)).toEqual([
      'a',
      'Column1',
      'Column2',
      'b',
      'c',
      'd',
      null,
    ]);
    expect(formulas(ws, 3)[6]).toBe('T[[#This Row],[a]]*2');
    expect(formulas(ws, 2).slice(8)).toEqual(['SUM(T[b])', 'SUM(T[[a]:[c]])']);
    expect(wb.sheets[1]!.cell('A1').formula).toBe('SUM(T[b])+Data!E3');
    const reread = await Workbook.read(await wb.write());
    expect(reread.sheets[0]!.tables[0]).toEqual(ws.tables[0]);
    expect(headers(reread.sheets[0]!)).toEqual(headers(ws));
    const table = utf8Decode(
      await (
        await OpcPackage.open(await wb.write())
      ).read('/xl/tables/table1.xml'),
    );
    expect(table).toContain('<filterColumn colId="4">');
    expect(table).toContain(
      '<tableColumns count="6"><tableColumn id="1" name="a" totalsRowLabel="Total"/><tableColumn id="5" name="Column1"/><tableColumn id="6" name="Column2"/>',
    );
    // Right of the table: it stays as it is.
    ws.insertColumns('H');
    expect(ws.tables[0]!.ref).toBe('B2:G6');
  });

  it('removes table columns, and references to them become #REF!', async () => {
    const { wb } = await build();
    const ws = wb.sheets[0]!;
    ws.deleteColumns('C');
    expect(ws.tables[0]).toMatchObject({
      ref: 'B2:D6',
      columns: ['a', 'c', 'd'],
    });
    expect(headers(ws).slice(0, 3)).toEqual(['a', 'c', 'd']);
    // As Excel does: G2, J2 and the totals formula lose b; the range
    // around it stays.
    expect(formulas(ws, 2).slice(5, 9)).toEqual([
      'SUM(#REF!)',
      'SUM(T[[a]:[c]])',
      'COUNTA(T[#All])',
      'SUM(#REF!)',
    ]);
    expect(formulas(ws, 6)[2]).toBe('SUBTOTAL(109,#REF!)*2');
    expect(formulas(ws, 3)[3]).toBe('T[[#This Row],[a]]*2');
    expect([formulas(ws, 8)[0], formulas(ws, 9)[0]]).toEqual([
      'SUM(#REF!)+B8',
      'SUM(#REF!)+B9',
    ]);
    expect(wb.sheets[1]!.cell('A1').formula).toBe('SUM(#REF!)+Data!#REF!');
    const out = await OpcPackage.open(await wb.write());
    const names = utf8Decode(await out.read('/xl/workbook.xml'));
    expect(names).toContain('<definedName name="Bs">#REF!</definedName>');
    expect(names).toContain('<definedName name="As">T[a]</definedName>');
    const table = utf8Decode(await out.read('/xl/tables/table1.xml'));
    expect(table).toContain(
      '<autoFilter ref="B2:D5"><filterColumn colId="1"><filters><filter val="400"/><filter val="500"/></filters></filterColumn></autoFilter>' +
        '<tableColumns count="3"><tableColumn id="1" name="a" totalsRowLabel="Total"/><tableColumn id="3" name="c" totalsRowFunction="custom"><totalsRowFormula>SUBTOTAL(109,#REF!)*2</totalsRowFormula></tableColumn>',
    );
    // Deleting the column a calculated column reads.
    const calc = (await build()).wb;
    calc.sheets[0]!.deleteColumns('B');
    expect(calc.sheets[0]!.cell('D3').formula).toBe('#REF!*2');
    expect([...calc.sheets[0]!.tables[0]!.columns]).toEqual(['b', 'c', 'd']);
    // Across the table's right edge.
    const edge = (await build()).wb;
    edge.sheets[0]!.deleteColumns('D', 3);
    expect(edge.sheets[0]!.tables[0]).toMatchObject({
      ref: 'B2:C6',
      columns: ['a', 'b'],
    });
    expect(edge.sheets[0]!.cell('E2').formula).toBe('SUM(#REF!)');
  });

  it('refuses what cannot follow, changing nothing', async () => {
    // A pivot cache reads the table's columns by name.
    const { pkg } = await build();
    pkg.setPart(
      '/xl/pivotCache/pivotCacheDefinition1.xml',
      utf8Encode(
        '<pivotCacheDefinition xmlns="urn:x"><cacheSource><worksheetSource name="T"/></cacheSource></pivotCacheDefinition>',
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml',
    );
    const pivoted = (await Workbook.read(await pkg.write())).sheets[0]!;
    expect(() => pivoted.deleteColumns('C')).toThrow(
      /delete columns of table "T", and a pivot table or chart may refer to it/,
    );
    expect(pivoted.tables[0]!.ref).toBe('B2:E6');
    // A table formula naming the column holds elements xcelljs would lose.
    const { wb } = await build('SUBTOTAL(109,T[b])<z:x xmlns:z="urn:z"/>');
    expect(() => wb.sheets[0]!.deleteColumns('C')).toThrow(
      /on "Data": a formula of table "T" holds elements xcelljs does not model/,
    );
    expect(wb.sheets[0]!.cell('G2').formula).toBe('SUM(T[b])');
  });
});

// As Excel's Insert Copied Cells does (checked against Excel).
describe('inserting copied rows and columns', () => {
  const png = new Uint8Array(24);
  png.set([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13, 0x49, 0x48,
    0x44, 0x52, 0, 0, 0, 1, 0, 0, 0, 1,
  ]);
  const rows = () => {
    const { wb, data, other } = workbook();
    data.cell('B3').formula = 'A5';
    data.cell('C3').formula = '$A$5';
    data.cell('D3').formula = 'A$1+$A1';
    data.cell('E3').formula = 'SUM(A1:A10)';
    data.cell('F3').formula = 'A1048574';
    data.cell('G3').formula = 'SUM(5:5)';
    data.cell('B4').formula = 'A3*2';
    data.cell('H3').value = 'merged';
    data.merge('H3:I3');
    data.cell('G4').style = { font: { bold: true } };
    data.row(3).height = 30;
    data.row(4).hidden = true;
    data.row(4).outlineLevel = 1;
    data.cell('B8').formula = 'SUM(A3:A4)';
    other.cell('A1').formula = 'SUM(Data!A3:A4)';
    return { wb, data, other };
  };

  it('copies rows below, reading formulas from the new place', async () => {
    const { wb, data, other } = rows();
    data.insertCopiedRows(7, 3, 2);
    expect(data.cell('A7').value).toEqual({ kind: 'number', value: 3 });
    expect(data.cell('A9').value).toEqual({ kind: 'number', value: 7 });
    expect(
      ['B7', 'C7', 'D7', 'E7', 'F7', 'G7', 'B8'].map(
        (a) => data.cell(a).formula,
      ),
    ).toEqual([
      'A9',
      '$A$5',
      'A$1+$A5',
      'SUM(A5:A16)',
      '#REF!',
      'SUM(9:9)',
      'A7*2',
    ]);
    // The originals moved with the insert only where it reached them.
    expect(data.cell('E3').formula).toBe('SUM(A1:A12)');
    expect(data.cell('B10').formula).toBe('SUM(A3:A4)');
    expect(other.cell('A1').formula).toBe('SUM(Data!A3:A4)');
    expect(data.merges).toEqual(['H3:I3', 'H7:I7']);
    expect(data.row(7).height).toBe(30);
    expect(data.row(8).hidden).toBe(true);
    expect(data.row(8).outlineLevel).toBe(1);
    expect(data.cell('G8').style.font?.bold).toBe(true);
    const sheet = await xml(wb, '/xl/worksheets/sheet1.xml');
    expect(sheet).toContain('outlineLevelRow="1"');
    expect(await xml(wb, '/xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
  });

  it('copies rows above, which move the originals first', () => {
    const { data, other } = rows();
    data.insertCopiedRows(2, 3, 2);
    expect(data.cell('A2').value).toEqual({ kind: 'number', value: 3 });
    expect(
      ['B2', 'C2', 'D2', 'E2', 'F2', 'G2', 'B3'].map(
        (a) => data.cell(a).formula,
      ),
    ).toEqual([
      'A4',
      '$A$7',
      'A$1+#REF!',
      'SUM(#REF!)',
      'A1048573',
      'SUM(4:4)',
      'A2*2',
    ]);
    expect(data.cell('B5').formula).toBe('A7');
    expect(other.cell('A1').formula).toBe('SUM(Data!A5:A6)');
    expect(data.merges).toEqual(['H5:I5', 'H2:I2']);
    // Rows without anything are copied as nothing.
    data.insertCopiedRows(20, 15);
    expect(data.row(20).height).toBeUndefined();
  });

  it('copies columns with their widths, but not their hidden state', async () => {
    const { wb, data } = workbook();
    data.cell('C2').formula = 'E1';
    data.cell('D2').formula = 'C1*2';
    data.cell('C8').value = 'merged';
    data.merge('C8:C9');
    data.column('C').width = 20;
    data.column('D').hidden = true;
    data.column('D').outlineLevel = 1;
    data.column('E').hidden = true;
    data.column('E').width = 30;
    data.insertCopiedColumns('G', 'C', 3);
    expect(data.cell('G2').formula).toBe('I1');
    expect(data.cell('H2').formula).toBe('G1*2');
    expect(data.merges).toEqual(['C8:C9', 'G8:G9']);
    expect(data.column('G').width).toBe(20);
    expect(data.column('H').hidden).toBe(false);
    expect(data.column('H').outlineLevel).toBe(1);
    // A <col> with other properties keeps a width, so it is not drawn zero-wide.
    expect(data.column('H').width).toBe(FALLBACK_COLUMN_WIDTH);
    // A hidden column's copy takes the default width.
    expect(data.column('I').hidden).toBe(false);
    expect(data.column('I').width).not.toBe(30);
    expect(await xml(wb, '/xl/worksheets/sheet1.xml')).toContain(
      'outlineLevelCol="1"',
    );
    // Columns without properties are copied as nothing.
    data.insertCopiedColumns(30, 20);
    expect(data.column(30).width).toBeUndefined();
    // A width of 0 hides a column as the flag does, so its copy is shown too.
    data.column('M').width = 0;
    data.column('M').outlineLevel = 1;
    data.insertCopiedColumns('O', 'M');
    expect(data.column('O').width).toBe(FALLBACK_COLUMN_WIDTH);
    expect(data.column('O').outlineLevel).toBe(1);
  });

  it('copies array formulas and expands shared ones', async () => {
    const { wb, data } = workbook();
    data.cell('J3').value = { kind: 'formula', formula: 'A3*2' };
    data.shareFormula('J3', 'J3:J4');
    data.cell('L3').value = {
      kind: 'formula',
      formula: 'SUM(A1:A3*2)',
      array: { ref: 'L3:L4' },
    };
    data.cell('M3').value = {
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(A1:A2)',
      array: { ref: 'M3:M4' },
      dynamic: true,
    };
    data.insertCopiedRows(8, 3, 2);
    expect(data.cell('J9').value).toEqual({ kind: 'formula', formula: 'A9*2' });
    expect(data.cell('L8').value).toEqual({
      kind: 'formula',
      formula: 'SUM(A6:A8*2)',
      array: { ref: 'L8:L9' },
    });
    expect(data.cell('M8').value).toMatchObject({
      array: { ref: 'M8:M9' },
      dynamic: true,
    });
    // The copied array formula is guarded like the original.
    expect(() => (data.cell('L9').value = 1)).toThrow();
    const sheet = await xml(wb, '/xl/worksheets/sheet1.xml');
    expect(sheet.match(/<c r="M\d+"[^>]* cm="1"/g)).toHaveLength(2);
    // Part of an array formula cannot be copied.
    expect(() => data.insertCopiedRows(20, 4)).toThrow(
      /cannot insert copied rows on "Data": it would copy part of the array formula L3:L4/,
    );
  });

  it('keeps the attributes of copied cells but their metadata', async () => {
    const { wb, data } = workbook();
    data.cell('B3').value = {
      kind: 'formula',
      formula: '_xlfn._xlws.SORT(A1:A2)',
      array: { ref: 'B3' },
      dynamic: true,
    };
    data.cell('C3').value = 'kept';
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const text = utf8Decode(await pkg.read(part))
      .replace('<c r="C3"', '<c r="C3" ph="1"')
      .replace('<row r="3"', '<row r="3" x="1"');
    pkg.setPart(
      part,
      utf8Encode(text),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheets[0]!;
    sheet.insertCopiedRows(6, 3);
    const out = await xml(read, part);
    expect(out).toContain('<c r="C6" t="s" ph="1">');
    expect(out.match(/cm="1"/g)).toHaveLength(2);
  });

  it('copies hyperlinks, data validations and conditional formats as Excel does', async () => {
    const { wb, data } = workbook();
    data.cell('B3').hyperlink = {
      url: 'https://example.com/a',
      tooltip: 'tip',
    };
    data.cell('C3').hyperlink = { location: 'Data!A5' };
    data.addDataValidation('E3', { type: 'list', values: ['Yes', 'No'] });
    data.addDataValidation('F3:F4', { type: 'custom', formula1: 'A3>0' });
    data.addDataValidation('G2:G5', {
      type: 'whole',
      operator: 'between',
      formula1: 1,
      formula2: 9,
    });
    data.addConditionalFormat('H3', {
      type: 'cellIs',
      operator: 'greaterThan',
      formula1: 5,
      style: { font: { bold: true } },
    });
    data.addConditionalFormat('I3:I4', {
      type: 'expression',
      formula: '$A3>2',
      style: { font: { italic: true } },
    });
    data.addConditionalFormat('K2:K5', {
      type: 'expression',
      formula: 'A2>3',
      style: { font: { bold: true } },
    });
    data.insertCopiedRows(7, 3);
    // Excel (2026-11-12): the part on the copied row, with the same target
    // or rule, its formulas read from the copy, and the copies first.
    expect(data.cell('B7').hyperlink).toEqual({
      url: 'https://example.com/a',
      tooltip: 'tip',
    });
    expect(data.cell('C7').hyperlink).toEqual({ location: 'Data!A5' });
    expect(data.cell('F7').dataValidation?.formula1).toBe('A7>0');
    expect(data.cell('F8').dataValidation).toBeUndefined();
    expect(data.cell('G7').dataValidation?.type).toBe('whole');
    const sheet = await xml(wb, '/xl/worksheets/sheet1.xml');
    const rules = [
      ...sheet.matchAll(
        /sqref="([^"]*)"><cfRule [^>]*priority="(\d+)"[^>]*><formula>([^<]*)</g,
      ),
    ];
    expect(rules.map((m) => `${m[1]} ${m[2]} ${m[3]}`)).toEqual([
      'H3 4 5',
      'H7 1 5',
      'I3:I4 5 $A3&gt;2',
      'I7 2 $A7&gt;2',
      'K2:K5 6 A2&gt;3',
      'K7 3 A7&gt;3',
    ]);
    expect(sheet).toContain(
      '<hyperlink ref="B7" r:id="rId2" tooltip="tip"/><hyperlink ref="C7" location="Data!A5"/>',
    );
    // A later rule still applies after every other.
    data.addConditionalFormat('L1', {
      type: 'expression',
      formula: 'TRUE',
      style: { font: { bold: true } },
    });
    expect(data.conditionalFormats.at(-1)?.priority).toBe(7);
  });

  it('keeps rules the copies land in or beside, as Excel does', async () => {
    const bold = { font: { bold: true } };
    const rules = () => {
      const { wb, data } = workbook();
      data.addDataValidation('F3:F4', { type: 'custom', formula1: 'A3>0' });
      data.addDataValidation('G2:G5', {
        type: 'whole',
        operator: 'between',
        formula1: 1,
        formula2: 9,
      });
      data.addConditionalFormat('H3', {
        type: 'cellIs',
        operator: 'greaterThan',
        formula1: '5',
        style: bold,
      });
      data.addConditionalFormat('I3:I4', {
        type: 'expression',
        formula: '$A3>2',
        style: bold,
      });
      data.addConditionalFormat('K2:K5', {
        type: 'expression',
        formula: 'A2>3',
        style: bold,
      });
      data.addConditionalFormat(['O3', 'O6'], {
        type: 'expression',
        formula: '$A3=3',
        style: bold,
      });
      return { wb, data };
    };
    const formats = (ws: Worksheet) =>
      ws.conditionalFormats
        .map((f) => [f.ranges.join(' '), f.priority] as const)
        .sort((a, b) => a[1] - b[1]);
    // A copy landing inside a hyperlink of several cells: the link grows
    // over it and the copy gets a link of its own, as Excel does.
    const linked = workbook();
    const sheet = '/xl/worksheets/sheet1.xml';
    linked.data.cell('A1').hyperlink = { url: 'https://a.example/x' };
    const pkg = await OpcPackage.open(await linked.wb.write());
    pkg.setPart(
      sheet,
      utf8Encode(
        (await pkg.readText(sheet)).replace('ref="A1"', 'ref="A1:A10"'),
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const overbook = await Workbook.read(await pkg.write());
    const over = overbook.sheets[0]!;
    over.insertCopiedRows(5, 1, 2);
    const links = (await xml(overbook, sheet)).match(/<hyperlink [^>]*>/g);
    expect(links).toEqual([
      '<hyperlink ref="A1:A12" r:id="rId1"/>',
      '<hyperlink ref="A5:A6" r:id="rId2"/>',
    ]);
    for (const cell of ['A4', 'A5', 'A6', 'A12'])
      expect(over.cell(cell).hyperlink).toEqual({
        url: 'https://a.example/x',
      });
    // Two copies can land on one cell; the last shows, and removing it
    // uncovers the one before, in memory as in the file.
    const stacked = workbook();
    for (let r = 1; r <= 30; r++) stacked.data.cell(r, 1).value = r;
    stacked.data.cell('A1').hyperlink = { url: 'https://a.example/1' };
    const two = await OpcPackage.open(await stacked.wb.write());
    const link = (id: string, url: string) => ({
      id,
      type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
      target: url,
      targetMode: 'External',
    });
    await two.setRelationships(sheet, [
      ...(await two.relationships(sheet)),
      link('rIdB', 'https://a.example/2'),
      link('rIdC', 'https://a.example/3'),
      link('rIdD', 'https://a.example/4'),
    ]);
    two.setPart(
      sheet,
      utf8Encode(
        (await two.readText(sheet))
          .replace('ref="A1"', 'ref="A1:A2"')
          .replace(
            '</hyperlinks>',
            '<hyperlink ref="A5:A10" r:id="rIdB"/>' +
              '<hyperlink ref="A6:A9" r:id="rIdD"/>' +
              '<hyperlink ref="A20:A30" r:id="rIdC"/></hyperlinks>',
          ),
      ),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const stackbook = await Workbook.read(await two.write());
    const stack = stackbook.sheets[0]!;
    // Copies of row 7, which A5:A10, A6:A9 and the copy of A1:A2 all
    // reach, put three links on A25.
    stack.insertCopiedRows(7, 1, 2);
    stack.insertCopiedRows(25, 7);
    const seen = ['https://a.example/1', 'https://a.example/4'];
    for (const url of seen) {
      expect(stack.cell('A25').hyperlink).toEqual({ url });
      stack.cell('A25').hyperlink = undefined;
      const reread = (await Workbook.read(await stackbook.write())).sheets[0]!;
      expect(stack.cell('A25').hyperlink).toEqual(reread.cell('A25').hyperlink);
    }
    // The last of the three gone, the range below shows through.
    expect(stack.cell('A25').hyperlink).toEqual({ url: 'https://a.example/2' });
    stack.cell('A25').hyperlink = undefined;
    expect(stack.cell('A25').hyperlink).toEqual({ url: 'https://a.example/3' });
    // Row 3 before row 4: the copies land in the rules grown over them, or
    // right below H3 and O3, which take them in; no rule is added.
    const { wb, data } = rules();
    const read = (await Workbook.read(await wb.write())).sheets[0]!;
    for (const ws of [data, read]) {
      ws.insertCopiedRows(4, 3);
      expect(ws.dataValidations.map((v) => v.ranges)).toEqual([
        ['F3:F5'],
        ['G2:G6'],
      ]);
      expect(formats(ws)).toEqual([
        ['H3:H4', 1],
        ['I3:I5', 2],
        ['K2:K6', 3],
        ['O3:O4 O7', 4],
      ]);
    }
    // Row 3 before row 7: O7 joins O6; the others are rules of their own.
    const below = rules().data;
    // (A removed rule stays out.)
    below.addConditionalFormat('Q20', {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    below.removeConditionalFormat('Q20');
    below.insertCopiedRows(7, 3);
    expect(formats(below)).toEqual([
      ['H7', 1],
      ['I7', 2],
      ['K7', 3],
      ['H3', 4],
      ['I3:I4', 5],
      ['K2:K5', 6],
      ['O3 O6:O7', 7],
    ]);
    // A copy above the rule's top joins it, its formula counting from there.
    const above = rules().data;
    above.insertCopiedRows(3, 3);
    expect(
      above.conditionalFormats.find((f) => f.ranges.includes('O3:O4')),
    ).toMatchObject({ ranges: ['O3:O4', 'O7'], formula: '$A3=3' });
    // Along columns, the same.
    const columns = workbook().data;
    columns.addConditionalFormat('C2', {
      type: 'expression',
      formula: 'B2>0',
      style: bold,
    });
    columns.addConditionalFormat('B9:F9', {
      type: 'expression',
      formula: 'B1>0',
      style: bold,
    });
    columns.addDataValidation('B12:F12', {
      type: 'whole',
      operator: 'greaterThan',
      formula1: 0,
    });
    columns.insertCopiedColumns('D', 'C');
    expect(columns.dataValidations.map((v) => v.ranges)).toEqual([['B12:G12']]);
    expect(formats(columns)).toEqual([
      ['C2:D2', 1],
      ['B9:G9', 2],
    ]);
    // A range the insert grows that does not cover the copied cells, when
    // another range of its rule does (rows and columns alike).
    const other = workbook().data;
    other.addConditionalFormat(['K3', 'K5:K9'], {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    other.addDataValidation(['L3', 'L5:L9'], {
      type: 'custom',
      formula1: 'TRUE',
    });
    other.insertCopiedRows(6, 3);
    expect(formats(other)).toEqual([['K3 K5:K10', 1]]);
    expect(other.dataValidations.map((v) => v.ranges)).toEqual([
      ['L3', 'L5:L10'],
    ]);
    other.addConditionalFormat(['C20', 'E20:H20'], {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    other.addDataValidation(['C22', 'E22:H22'], {
      type: 'custom',
      formula1: 'TRUE',
    });
    other.insertCopiedColumns('F', 'C');
    expect(formats(other)).toContainEqual(['C20 E20:I20', 2]);
    expect(other.dataValidations.map((v) => v.ranges)).toContainEqual([
      'C22',
      'E22:I22',
    ]);
    // A rule the insert splits (its formula reads across the new row) would
    // have another formula on the copies: refused, changing nothing.
    const split = workbook().data;
    split.addDataValidation('B2:B6', { type: 'custom', formula1: 'A5>0' });
    expect(() => split.insertCopiedRows(4, 5)).toThrow(
      /land inside data validations that would grow over them/,
    );
    expect(split.dataValidations.map((v) => v.ranges)).toEqual([['B2:B6']]);
    const splitFormat = workbook().data;
    splitFormat.addConditionalFormat('B2:B6', {
      type: 'expression',
      formula: 'A5>0',
      style: bold,
    });
    expect(() => splitFormat.insertCopiedRows(4, 5)).toThrow(
      /land inside conditional formats that would grow over them/,
    );
    // Reading a fixed cell, it stays one rule and takes them in.
    const whole = workbook().data;
    whole.addDataValidation('B2:B6', { type: 'custom', formula1: '$A$1>0' });
    whole.insertCopiedRows(4, 5);
    expect(whole.dataValidations.map((v) => v.ranges)).toEqual([['B2:B7']]);
    // A rule the insert grows over copies of cells it does not cover would
    // be cut by Excel's paste.
    const cut = workbook().data;
    cut.addConditionalFormat('M5:M10', {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    expect(() => cut.insertCopiedRows(7, 3)).toThrow(
      /land inside conditional formats that would grow over them/,
    );
  });

  it('takes copies into rules of many ranges quickly', () => {
    const ranges = Array.from({ length: 1024 }, (_, i) => {
      const column = columnName(i + 2);
      return `${column}2:${column}6`;
    });
    const { data } = workbook();
    data.addConditionalFormat(ranges, {
      type: 'expression',
      formula: '$A$1>0',
      style: { font: { bold: true } },
    });
    data.addDataValidation(
      ranges.map((r) => r.replace(/2:/, '12:').replace(/6$/, '16')),
      { type: 'custom', formula1: '$A$1>0' },
    );
    const started = cpuMillis();
    data.insertCopiedRows(4, 5);
    data.insertCopiedRows(15, 15);
    // Checking each range against the rule's others took seconds of CPU.
    // The budget is CPU milliseconds (`cpuMillis`).
    expect(cpuMillis() - started).toBeLessThan(1000);
    expect(data.conditionalFormats[0]!.ranges[0]).toBe('B2:B7');
    expect(data.dataValidations[0]!.ranges[0]).toBe('B13:B18');
  });

  it('copies them along columns, part of a rule over several ranges included', () => {
    const { data } = workbook();
    data.cell('C8').hyperlink = 'https://example.com';
    data.addDataValidation(['C5', 'E5'], {
      type: 'custom',
      formula1: 'C$1>B$1',
    });
    data.addConditionalFormat(['C1:C2', 'E9'], {
      type: 'expression',
      formula: 'C1>B1',
      style: { font: { bold: true } },
    });
    data.insertCopiedColumns('G', 'C');
    expect(data.cell('G8').hyperlink).toEqual({ url: 'https://example.com' });
    expect(data.dataValidations.map((v) => [v.ranges, v.formula1])).toEqual([
      [['C5', 'E5'], 'C$1>B$1'],
      [['G5'], 'G$1>F$1'],
    ]);
    expect(
      data.conditionalFormats.map((f) => [f.ranges, f.priority, f.formula]),
    ).toEqual([
      [['C1:C2', 'E9'], 2, 'C1>B1'],
      [['G1:G2'], 1, 'G1>F1'],
    ]);
    // A rule judged over its whole range (a colour scale here) is copied
    // as Excel pastes it: a rule of its own over the copy, scaled there.
    data.addConditionalFormat('D1:D4', {
      type: 'colorScale',
      colors: [{ rgb: 'FFFF0000' }, { rgb: 'FF00FF00' }],
      thresholds: [
        { type: 'formula', value: 'D6' },
        { type: 'formula', value: '$D$8' },
      ],
    });
    data.insertCopiedColumns('K', 'D');
    const scales = data.conditionalFormats.filter(
      (f) => f.type === 'colorScale',
    );
    expect(scales.map((f) => [f.ranges, f.priority])).toEqual([
      [['D1:D4'], 4],
      [['K1:K4'], 1],
    ]);
    // Thresholds reading cells read from the copy's own place.
    expect(
      scales.map((f) =>
        (f.thresholds as { value?: string }[]).map((c) => c.value),
      ),
    ).toEqual([
      ['D6', '$D$8'],
      ['K6', '$D$8'],
    ]);
  });

  it('joins a copy to the rule it lands beside, whole-range rules included', () => {
    const { data } = workbook();
    for (let row = 1; row <= 6; row++) data.cell(row, 1).value = row;
    data.addConditionalFormat('A1:A6', {
      type: 'top10',
      rank: 2,
      style: { font: { bold: true } },
    });
    // Copies landing on the rows right below it grow the rule, as Excel
    // does, instead of making a rule of their own.
    data.insertCopiedRows(7, 1, 2);
    expect(data.conditionalFormats.map((f) => [f.ranges, f.priority])).toEqual([
      [['A1:A8'], 1],
    ]);
    // Copies landing apart from it get a rule of their own.
    data.insertCopiedRows(12, 1, 2);
    expect(data.conditionalFormats.map((f) => [f.ranges, f.priority])).toEqual([
      [['A1:A8'], 2],
      [['A12:A13'], 1],
    ]);
  });

  it('copies what the file holds, without revision ids, each link with a relationship of its own', async () => {
    const { wb, data } = workbook();
    data.cell('B3').hyperlink = 'https://example.com';
    data.cell('E3').hyperlink = { location: 'Data!A1' };
    data.addDataValidation('C3', { type: 'custom', formula1: 'A3>0' });
    data.addConditionalFormat(['D3', 'D6'], {
      type: 'expression',
      formula: '$A3=3',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const text = utf8Decode(await pkg.read(part))
      .replace(
        '<worksheet ',
        '<worksheet xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:c="urn:custom" ',
      )
      .replace('<hyperlink ', '<hyperlink xr:uid="{L}" c:uid="L" ')
      .replace('<dataValidation ', '<dataValidation xr:uid="{V}" c:uid="V" ')
      .replace(
        '<conditionalFormatting ',
        '<conditionalFormatting xr:uid="{F}" c:uid="F" ',
      )
      .replace(
        /<\/formula><\/cfRule>/,
        '</formula><formula>A$$1</formula></cfRule>',
      );
    pkg.setPart(
      part,
      utf8Encode(text),
      'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheets[0]!;
    sheet.insertCopiedRows(8, 3);
    const out = await xml(read, part);
    expect(out).toContain(
      '<hyperlink xr:uid="{L}" c:uid="L" ref="B3" r:id="rId1"/><hyperlink ref="E3" location="Data!A1"/>' +
        // A uid of another namespace is content, and stays on the copy.
        '<hyperlink c:uid="L" ref="B8" r:id="rId2"/><hyperlink ref="E8" location="Data!A1"/>',
    );
    expect(out).toContain('sqref="C3"><formula1>A3&gt;0</formula1>');
    expect(out).toMatch(
      /<dataValidation c:uid="V" type="custom"[^>]*sqref="C8"><formula1>A8&gt;0<\/formula1>/,
    );
    expect(out.match(/xr:uid="\{V\}"/g)).toHaveLength(1);
    expect(out.match(/c:uid="V"/g)).toHaveLength(2);
    expect(out).toContain(
      '<conditionalFormatting xr:uid="{F}" c:uid="F" sqref="D3 D6"><cfRule type="expression" dxfId="0" priority="2"><formula>$A3=3</formula><formula>A$1</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting c:uid="F" sqref="D8"><cfRule type="expression" dxfId="0" priority="1"><formula>$A8=3</formula><formula>A$1</formula></cfRule></conditionalFormatting>',
    );
    const rels = '/xl/worksheets/_rels/sheet1.xml.rels';
    expect(
      (await xml(read, rels)).match(/Target="https:\/\/example.com"/g),
    ).toHaveLength(2);
    // The original goes with its relationship; the copy keeps its own.
    sheet.deleteRows(3);
    expect(sheet.cell('B7').hyperlink).toEqual({ url: 'https://example.com' });
    const left = await xml(read, rels);
    expect(left).not.toContain('Id="rId1"');
    expect(left).toContain('Id="rId2"');
  });

  it('copies notes, each box placed as a new note’s, as Excel does', async () => {
    const { wb, data } = workbook();
    data.cell('B3').note = { text: 'bee', author: 'Kim' };
    data.cell('C3').note = { text: 'sea', visible: true };
    data.cell('F2').note = 'col f';
    data.insertCopiedRows(7, 3);
    const notes = () =>
      data.notes.map((n) => [n.address, n.text, n.author, n.visible]);
    const expected = [
      ['F2', 'col f', '', false],
      ['B3', 'bee', 'Kim', false],
      ['C3', 'sea', '', true],
      ['B7', 'bee', 'Kim', false],
      ['C7', 'sea', '', true],
    ];
    expect(notes()).toEqual(expected);
    const vml = await xml(wb, '/xl/drawings/vmlDrawing1.vml');
    const ids = [...vml.matchAll(/ id="(_x0000_s\d+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(5);
    expect(vml).toContain(
      '<x:Anchor>2, 15, 5, 10, 4, 15, 9, 4</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>6</x:Row><x:Column>1</x:Column>',
    );
    const again = (await Workbook.read(await wb.write())).sheets[0]!;
    expect(
      again.notes.map((n) => [n.address, n.text, n.author, n.visible]),
    ).toEqual(expected);
    // Copied again, the copies are notes like any other.
    data.insertCopiedRows(1, 7);
    expect(notes().map(([address]) => address)).toEqual([
      'B1',
      'C1',
      'F3',
      'B4',
      'C4',
      'B8',
      'C8',
    ]);
  });

  it('copies notes read from the file, their markup and box size kept', async () => {
    const { wb, data } = workbook();
    data.cell('B3').note = 'bee';
    data.cell('B5').note = 'marked';
    const pkg = await OpcPackage.open(await wb.write());
    const comments = '/xl/comments1.xml';
    const drawing = '/xl/drawings/vmlDrawing1.vml';
    pkg.setPart(
      comments,
      utf8Encode(
        utf8Decode(await pkg.read(comments)).replace(
          '<comment ref="B3" authorId="0"><text><t>bee</t></text>',
          '<comment ref="B3" authorId="0" xmlns:c="urn:c" c:id="C"><text><r><rPr><b/></rPr><t>bee</t></r></text>',
        ),
      ),
    );
    const vml = utf8Decode(await pkg.read(drawing))
      .replace('id="_x0000_s1025"', 'id="_x0000_s1025" o:spid="_x0000_s1025"')
      .replace(
        '<x:Anchor>2, 15, 1, 10, 4, 15, 5, 4</x:Anchor>',
        '<x:Anchor>5, 0, 8, 0, 9, 0, 12, 0</x:Anchor>',
      );
    pkg.setPart(drawing, utf8Encode(vml));
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheets[0]!;
    expect(() => sheet.insertCopiedColumns('E', 'B')).not.toThrow();
    const out = await xml(read, comments);
    expect(out).toContain(
      '<comment ref="E3" authorId="0" xmlns:c="urn:c" c:id="C"><text><r><rPr><b/></rPr><t>bee</t></r></text></comment>',
    );
    const shapes = await xml(read, drawing);
    expect(shapes).toContain('id="_x0000_s1027" o:spid="_x0000_s1027"');
    expect(shapes).toContain(
      '<x:Anchor>5, 15, 1, 10, 9, 15, 5, 10</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>2</x:Row><x:Column>4</x:Column>',
    );
    expect(sheet.notes.map((n) => n.address)).toEqual(['B3', 'E3', 'B5', 'E5']);
    expect(sheet.cell('E3').note?.runs).toBeDefined();
    // A shape whose position holds markup is not copied.
    pkg.setPart(
      drawing,
      utf8Encode(vml.replace('<x:Row>4</x:Row>', '<x:Row>4<!-- c --></x:Row>')),
    );
    const marked = (await Workbook.read(await pkg.write())).sheets[0]!;
    expect(() => marked.insertCopiedRows(7, 5)).toThrow(
      /the position of the note shape on B5 holds markup that copying it would lose/,
    );
    expect(marked.notes).toHaveLength(2);
    marked.insertCopiedRows(7, 3);
    expect(marked.notes).toHaveLength(3);
  });

  it('copies rows and columns of the autofilter, which the insert moves or grows', async () => {
    const filtered = async () => {
      const { wb, data } = workbook();
      data.cell('A1').value = 'h';
      data.autoFilter = 'A1:C9';
      const read = await Workbook.read(await wb.write());
      return { read, sheet: read.sheets[0]! };
    };
    // Outside, the range stays (as in Excel); inside, it takes the copies.
    const cases: [(ws: Worksheet) => void, string][] = [
      [(ws) => ws.insertCopiedRows(12, 3), 'A1:C9'],
      [(ws) => ws.insertCopiedRows(6, 3), 'A1:C10'],
      [(ws) => ws.insertCopiedRows(12, 1), 'A1:C9'],
      [(ws) => ws.insertCopiedRows(5, 12), 'A1:C10'],
      [(ws) => ws.insertCopiedRows(1, 3, 2), 'A3:C11'],
      [(ws) => ws.insertCopiedColumns('C', 'B'), 'A1:D9'],
      [(ws) => ws.insertCopiedColumns('F', 'B'), 'A1:C9'],
    ];
    for (const [edit, ref] of cases) {
      const { read, sheet } = await filtered();
      edit(sheet);
      expect(sheet.autoFilter).toBe(ref);
      // Its hidden name follows.
      const absolute = ref.replace(/([A-Z]+)(\d+)/g, '$$$1$$$2');
      expect(await xml(read, '/xl/workbook.xml')).toContain(
        `>Data!${absolute}</definedName>`,
      );
    }
  });

  it('copies part of a table as plain cells, as Excel does', async () => {
    const tabled = async () => {
      const { wb, data } = workbook();
      data.addTable({ name: 'T', ref: 'B1:D5', columns: ['a', 'b', 'c'] });
      for (let r = 2; r <= 5; r++) {
        data.cell(r, 2).value = r;
        data.cell(r, 4).formula = `B${r}*2+T[[#Totals],[a]]`;
      }
      return (await Workbook.read(await wb.write())).sheets[0]!;
    };
    const tables = (ws: Worksheet) => ws.tables.map((t) => [t.name, t.ref]);
    // A data row, the header row, a column: plain cells, the table as it was.
    const row = await tabled();
    row.insertCopiedRows(12, 3);
    expect(tables(row)).toEqual([['T', 'B1:D5']]);
    expect(row.cell('B12').value).toEqual({ kind: 'number', value: 3 });
    expect(row.cell('D12').formula).toBe('B12*2+T[[#Totals],[a]]');
    // Brackets in a string are text, not a reference.
    const literal = await tabled();
    literal.cell('D3').formula = 'IF(B3>0,"[]","")';
    literal.insertCopiedRows(12, 3);
    expect(literal.cell('D12').formula).toBe('IF(B12>0,"[]","")');
    const header = await tabled();
    header.insertCopiedRows(12, 1);
    expect(header.cell('C12').value).toEqual({ kind: 'string', value: 'b' });
    expect(tables(header)).toEqual([['T', 'B1:D5']]);
    const column = await tabled();
    column.insertCopiedColumns('H', 'C');
    expect(column.cell('H1').value).toEqual({ kind: 'string', value: 'b' });
    expect(tables(column)).toEqual([['T', 'B1:D5']]);
    // A reference read from its own rows cannot be copied out yet.
    const whole = await tabled();
    whole.cell('C4').formula = '[@a]+1';
    expect(() => whole.insertCopiedRows(12, 3, 2)).toThrow(
      /cell C4 holds a structured reference without a table name/,
    );
    expect(() => whole.insertCopiedColumns('H', 'C')).toThrow(
      /cell C4 holds a structured reference/,
    );
    // Other rows and columns of the table are not in the way.
    whole.insertCopiedRows(12, 2);
    whole.insertCopiedColumns('H', 'B');
    expect(whole.cell('H4').value).toEqual({ kind: 'number', value: 4 });
  });

  it('leaves copies inside a merged range grown over them empty, as Excel does', async () => {
    const { wb, data } = workbook();
    data.cell('G5').value = 'm';
    data.merge('G5:G7');
    data.cell('C3').value = 'c3';
    data.cell('G3').value = 'g3';
    data.cell('G3').style = { font: { bold: true } };
    data.cell('E3').value = 'e3';
    data.merge('E3:F3');
    const read = (await Workbook.read(await wb.write())).sheets[0]!;
    for (const ws of [data, read]) {
      ws.insertCopiedRows(6, 3);
      expect([...ws.merges].sort()).toEqual(['E3:F3', 'E6:F6', 'G5:G8']);
      expect(ws.cell('C6').value).toEqual({ kind: 'string', value: 'c3' });
      expect(ws.cell('G6').value).toEqual({ kind: 'empty' });
      expect(ws.cell('G6').style.font?.bold).toBeUndefined();
    }
    // Along columns, the same.
    const cols = workbook().data;
    cols.cell('E2').value = 'm';
    cols.merge('E2:G2');
    cols.cell('C2').value = 'c2';
    cols.merge('C5:C6');
    cols.insertCopiedColumns('F', 'C');
    expect([...cols.merges].sort()).toEqual(['C5:C6', 'E2:H2', 'F5:F6']);
    expect(cols.cell('F2').value).toEqual({ kind: 'empty' });
    // A merged range or an array formula copied into it cannot be.
    const array = workbook().data;
    array.merge('G5:G7');
    array.cell('G3').value = {
      kind: 'formula',
      formula: 'SUM(A1:A2)',
      array: { ref: 'G3:G3' },
    };
    expect(() => array.insertCopiedRows(6, 3)).toThrow(
      /the copies would land inside the merged range G5:G7/,
    );
  });

  it('checks merged ranges quickly, and refuses a table copy meeting one', () => {
    // A merged range over most of the sheet: only the cells there are looked at.
    const big = workbook().data;
    big.merge('A5:XFD1048575');
    let started = cpuMillis();
    big.insertCopiedRows(6, 3);
    // CPU milliseconds (`cpuMillis`). Walking the cells of a merge that
    // covers the whole sheet is what this catches.
    expect(cpuMillis() - started).toBeLessThan(1000);
    expect(big.merges).toEqual(['A5:XFD1048576']);
    // Many merged ranges grown over the copies: each checked once.
    const many = workbook().data;
    // (With values to copy too, each cell looked up once.)
    for (let r = 1; r <= 65_536; r++) {
      many.merge(`B${r}:H${r}`);
      many.cell(r, 1).value = r;
    }
    started = cpuMillis();
    many.insertCopiedColumns('F', 'A');
    // CPU milliseconds (`cpuMillis`). One merge looked up in all the
    // others would be quadratic in their number.
    expect(cpuMillis() - started).toBeLessThan(2000);
    expect(many.merges[0]).toBe('B1:I1');
    expect(many.cell('F1').value).toEqual({ kind: 'empty' });
    expect(many.cell('A1').value).toEqual({ kind: 'number', value: 1 });
    // Many columns copied past a merged range elsewhere: only cells there are.
    const wide = workbook().data;
    for (let r = 1; r <= 16_384; r++) wide.cell(r, 1).value = r;
    wide.merge('B1:C1');
    started = cpuMillis();
    wide.insertCopiedColumns(8193, 1, 8192);
    // CPU milliseconds (`cpuMillis`). 8,192 copies, each checked against
    // the sheet's merges, is the shape this keeps out.
    expect(cpuMillis() - started).toBeLessThan(1000);
    expect(wide.cell(16_384, 8193).value).toEqual({
      kind: 'number',
      value: 16_384,
    });
    // A table copied into a merged range grown over it would meet it.
    const table = workbook().data;
    table.addTable({ name: 'Sales', ref: 'A1:B3', columns: ['a', 'b'] });
    table.merge('D2:F2');
    expect(() => table.insertCopiedColumns('E', 'A', 2)).toThrow(
      /the copy of table "Sales" would meet the merged range D2:F2/,
    );
    expect(table.tables.map((t) => t.name)).toEqual(['Sales']);
    // One elsewhere is not in the way.
    table.insertCopiedColumns('J', 'A', 2);
    expect(table.tables.map((t) => t.ref)).toEqual(['A1:B3', 'J1:K3']);
  });

  it('copies a whole table as a new table, named as Excel names it', async () => {
    const { wb, data, other } = workbook();
    data.addTable({
      name: 'Sales',
      ref: 'A1:D3',
      columns: ['a', 'b', 'c', 'd'],
    });
    for (let r = 2; r <= 3; r++) {
      data.cell(r, 2).formula = 'Sales[[#This Row],[a]]*2';
      data.cell(r, 3).formula = 'SUM(Sales[a])+"Sales"';
    }
    data.cell('F1').formula = 'SUM(Sales[a])';
    other.cell('A1').formula = 'SUM(Sales[a])';
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/tables/table1.xml';
    pkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pkg.read(part))
          .replace(
            ' id="1"',
            ` xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3" xmlns:c="urn:c" xr:uid="{T}" c:uid="C" id="1"`,
          )
          .replace(
            '<tableColumn id="3" name="c"/>',
            '<tableColumn id="3" xr3:uid="{3}" name="c"><calculatedColumnFormula>SUM(Sales[a])+A2</calculatedColumnFormula></tableColumn>',
          )
          .replace(
            '<autoFilter ref="A1:D3"/>',
            '<autoFilter ref="A1:D3"/><sortState ref="A2:D3"><sortCondition ref="A2:A3"/></sortState>',
          ),
      ),
    );
    const read = await Workbook.read(await pkg.write());
    const sheet = read.sheets[0]!;
    const tables = (ws: Worksheet) =>
      ws.tables.map((t) => `${t.name} ${t.ref}`);
    sheet.insertCopiedRows(10, 1, 3);
    expect(tables(sheet)).toEqual(['Sales A1:D3', 'Sales3 A10:D12']);
    // Copied cells name the copy where they named the table; others do not.
    expect(sheet.cell('B11').formula).toBe('Sales3[[#This Row],[a]]*2');
    expect(sheet.cell('C12').formula).toBe('SUM(Sales3[a])+"Sales"');
    expect(sheet.cell('F10').formula).toBe('SUM(Sales3[a])');
    expect(sheet.cell('F1').formula).toBe('SUM(Sales[a])');
    expect(read.sheets[1]!.cell('A1').formula).toBe('SUM(Sales[a])');
    const copy = await xml(read, '/xl/tables/table2.xml');
    expect(copy).toContain(
      'xmlns:c="urn:c" c:uid="C" id="3" name="Sales3" displayName="Sales3" ref="A10:D12"',
    );
    expect(copy).not.toContain('uid="{');
    expect(copy).toContain(
      '<autoFilter ref="A10:D12"/><sortState ref="A11:D12"><sortCondition ref="A11:A12"/></sortState>',
    );
    expect(copy).toContain(
      '<tableColumn id="3" name="c"><calculatedColumnFormula>SUM(Sales3[a])+A11</calculatedColumnFormula>',
    );
    expect(await xml(read, part)).toContain('xr:uid="{T}"');
    // Copied again: the next free id; read back the same.
    sheet.insertCopiedRows(20, 1, 3);
    const again = (await Workbook.read(await read.write())).sheets[0]!;
    expect(tables(again)).toEqual([
      'Sales A1:D3',
      'Sales3 A10:D12',
      'Sales4 A20:D22',
    ]);
    // A short name takes `_` before its number; columns work the same way.
    const short = workbook().data;
    short.addTable({ name: 'T', ref: 'A1:B3', columns: ['a', 'b'] });
    short.insertCopiedColumns('F', 'A', 2);
    expect(tables(short)).toEqual(['T A1:B3', 'T_3 F1:G3']);
    // A name that is taken is refused, changing nothing.
    const taken = workbook();
    taken.data.addTable({ name: 'Sales', ref: 'A1:B3', columns: ['a', 'b'] });
    taken.other.addTable({ name: 'Sales4', ref: 'A1:B3', columns: ['a', 'b'] });
    expect(() => taken.data.insertCopiedRows(10, 1, 3)).toThrow(
      /the copy of table "Sales" would be named "Sales4", which another table or a defined name has/,
    );
    expect(tables(taken.data)).toEqual(['Sales A1:B3']);
    // Query tables and column formulas holding elements are not copied;
    // an autofilter without a range is no place.
    const patched = async (from: string, to: string, sheetText = false) => {
      const pkg = await OpcPackage.open(await wb.write());
      const name = sheetText ? '/xl/worksheets/sheet1.xml' : part;
      pkg.setPart(
        name,
        utf8Encode(utf8Decode(await pkg.read(name)).replace(from, to)),
      );
      return (await Workbook.read(await pkg.write())).sheets[0]!;
    };
    const query = await patched(' id="1"', ' tableType="queryTable" id="1"');
    expect(() => query.insertCopiedRows(10, 1, 3)).toThrow(
      /table "Sales" is a query or XML table, which copying cannot carry yet/,
    );
    const marked = await patched(
      '<tableColumn id="3" name="c"/>',
      '<tableColumn id="3" name="c"><calculatedColumnFormula>A2<z:x xmlns:z="urn:z"/></calculatedColumnFormula></tableColumn>',
    );
    expect(() => marked.insertCopiedRows(10, 1, 3)).toThrow(
      /a column formula of table "Sales" holds elements, which copying it would lose/,
    );
    // A range that does not read is left as it is.
    const odd = await patched(
      '<autoFilter ref="A1:D3"/>',
      '<autoFilter ref="A1:D3"/><sortState ref="A2:D3"><sortCondition ref="A:A"/></sortState>',
    );
    odd.insertCopiedRows(10, 1, 3);
    expect(tables(odd)).toEqual(['Sales A1:D3', 'Sales3 A10:D12']);
    const unbounded = await patched(
      '</sheetData>',
      '</sheetData><autoFilter/>',
      true,
    );
    unbounded.insertCopiedRows(10, 1, 3);
    expect(tables(unbounded)).toEqual(['Sales A1:D3', 'Sales3 A10:D12']);
    // An autofilter written with single quotes is read as well.
    const quoted = await patched(
      '</sheetData>',
      "</sheetData><autoFilter ref='A10:D18'/>",
      true,
    );
    expect(() => quoted.insertCopiedRows(12, 1, 3)).toThrow(
      /the copy of table "Sales" would meet the autofilter/,
    );
    // Tables copied together name each other's copies in column formulas.
    const pair = workbook();
    pair.data.addTable({ name: 'Sales', ref: 'A1:B3', columns: ['a', 'b'] });
    pair.data.addTable({ name: 'Costs', ref: 'D1:E3', columns: ['x', 'y'] });
    pair.data.cell('B2').formula = 'SUM(Costs[x])';
    const pairPkg = await OpcPackage.open(await pair.wb.write());
    pairPkg.setPart(
      part,
      utf8Encode(
        utf8Decode(await pairPkg.read(part)).replace(
          '<tableColumn id="2" name="b"/>',
          '<tableColumn id="2" name="b"><calculatedColumnFormula>SUM(Costs[x])+SUM(Sales[a])</calculatedColumnFormula></tableColumn>',
        ),
      ),
    );
    const pairRead = await Workbook.read(await pairPkg.write());
    pairRead.sheets[0]!.insertCopiedRows(10, 1, 3);
    expect(tables(pairRead.sheets[0]!)).toEqual([
      'Sales A1:B3',
      'Costs D1:E3',
      'Sales4 A10:B12',
      'Costs5 D10:E12',
    ]);
    expect(pairRead.sheets[0]!.cell('B11').formula).toBe('SUM(Costs5[x])');
    expect(await xml(pairRead, '/xl/tables/table3.xml')).toContain(
      '<calculatedColumnFormula>SUM(Costs5[x])+SUM(Sales4[a])</calculatedColumnFormula>',
    );
    const long = workbook().data;
    long.addTable({ name: 'L'.repeat(255), ref: 'A1:B3', columns: ['a', 'b'] });
    expect(() => long.insertCopiedRows(10, 1, 3)).toThrow(/is too long/);
  });

  it('copies pictures on the copied cells, whole, as Excel does', async () => {
    const pictures = () => {
      const { wb, data } = workbook();
      data.addImage({ data: png, at: 'B3:C3', name: 'P1' });
      data.addImage({ data: png, at: 'D2:E4', name: 'P2' });
      data.addImage({ data: png, at: 'F3', width: 20, height: 10, name: 'P3' });
      data.addImage({ data: png, at: 'H6', name: 'P5' });
      return { wb, data };
    };
    const anchors = (ws: Worksheet) =>
      ws.images.map((image) => {
        const a = image.anchor;
        return [
          image.id,
          image.name,
          a.type === 'twoCell'
            ? `${a.from.cell}:${a.to.cell}`
            : a.type === 'oneCell'
              ? a.from.cell
              : '',
        ];
      });
    // Row 3 before row 7: every picture with a cell on row 3, part of P2's
    // rows included, is copied four rows down.
    const { wb, data } = pictures();
    const read = await Workbook.read(await wb.write());
    const sheet = read.sheets[0]!;
    sheet.insertCopiedRows(7, 3);
    const expected = [
      [2, 'P1', 'B3:D4'],
      [3, 'P2', 'D2:F5'],
      [4, 'P3', 'F3'],
      [5, 'P5', 'H6'],
      [6, 'P1', 'B7:D8'],
      [7, 'P2', 'D6:F9'],
      [8, 'P3', 'F7'],
    ];
    expect(anchors(sheet)).toEqual(expected);
    const again = (await Workbook.read(await read.write())).sheets[0]!;
    expect(anchors(again)).toEqual(expected);
    // The copies share their originals' images.
    expect(await sheet.imageData(6)).toEqual(await sheet.imageData(2));
    // Pictures added here are copied the same way, columns too.
    data.insertCopiedColumns('J', 'F', 2);
    expect(anchors(data).slice(4)).toEqual([[6, 'P3', 'J3']]);
    data.removeImage(4);
    expect(await data.imageData(6)).toEqual(png);
    // Copied over themselves or off the sheet, Excel leaves them out or
    // cuts them.
    expect(() => pictures().data.insertCopiedRows(4, 3)).toThrow(
      /the copies would land on the picture "P2" anchored at D2/,
    );
    expect(() => pictures().data.insertCopiedRows(1, 3)).toThrow(
      /the copy of the picture "P2" anchored at D2 would start before the sheet's first row/,
    );
  });

  it('refuses rules and links it cannot copy as they are written', async () => {
    const { wb, data } = workbook();
    data.cell('B3').hyperlink = 'https://example.com';
    data.addDataValidation('C3', { type: 'custom', formula1: 'A3>0' });
    data.addConditionalFormat('D3', {
      type: 'expression',
      formula: 'A3>0',
      style: { font: { bold: true } },
    });
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const base = utf8Decode(await pkg.read(part));
    const open = async (text: string) => {
      pkg.setPart(
        part,
        utf8Encode(text),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
      return (await Workbook.read(await pkg.write())).sheets[0]!;
    };
    const cases: [string, RegExp][] = [
      [
        base.replace('<hyperlink ref="B3"', '<hyperlink ref="B3:"'),
        /the cells of a hyperlink \(B3:\) cannot be read/,
      ],
      [
        base.replace('r:id="rId1"', 'r:id="rId9"'),
        /the target of the hyperlink on B3 \(relationship rId9\) cannot be found/,
      ],
      [
        base.replace('<hyperlink ref="B3"', '<hyperlink'),
        /the cells of a hyperlink \(no ref\) cannot be read/,
      ],
      [
        base.replace('sqref="C3"', 'sqref="C:C"'),
        /the ranges of a data validation \(C:C\) cannot be read/,
      ],
      [
        base.replace('sqref="D3"', 'sqref="D:D"'),
        /the ranges of a conditional format \(D:D\) cannot be read/,
      ],
      [
        base.replace(
          '</formula1></dataValidation>',
          '</formula1><z:x xmlns:z="urn:z"/></dataValidation>',
        ),
        /data validation over C3 holds elements xcelljs does not model, which would be copied/,
      ],
      [
        base.replace(
          '<formula1>A3&gt;0</formula1>',
          '<formula1>A3&gt;0<z:x xmlns:z="urn:z"/></formula1>',
        ),
        /data validation over C3 holds elements/,
      ],
      [
        base.replace(
          '</cfRule></conditionalFormatting>',
          '</cfRule><z:x xmlns:z="urn:z"/></conditionalFormatting>',
        ),
        /conditional format over D3 holds elements xcelljs does not model, which would be copied/,
      ],
      [
        base.replace(
          '<formula>A3&gt;0</formula>',
          '<formula>A3&gt;0<z:x xmlns:z="urn:z"/></formula>',
        ),
        /conditional format over D3 holds elements/,
      ],
      [
        base.replace(
          '</worksheet>',
          '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="dataBar" priority="9" id="{1}"/><xm:sqref><z:x xmlns:z="urn:z"/>D3</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst></worksheet>',
        ),
        /Excel 2010 conditional format \(x14\) over D3 holds elements xcelljs does not model, which copying would lose/,
      ],
    ];
    for (const [text, error] of cases) {
      const sheet = await open(text);
      expect(() => sheet.insertCopiedRows(8, 3)).toThrow(error);
    }
    // Other children of <hyperlinks> and <dataValidations> are only kept.
    const kept = await open(
      base
        .replace('</hyperlinks>', '<z:x xmlns:z="urn:z"/></hyperlinks>')
        .replace(
          '</dataValidations>',
          '<z:y xmlns:z="urn:z"/></dataValidations>',
        ),
    );
    kept.insertCopiedRows(8, 3);
    expect(kept.cell('B8').hyperlink).toEqual({ url: 'https://example.com' });
    expect(kept.cell('C8').dataValidation?.formula1).toBe('A8>0');
  });

  it('refuses copies past the hyperlink limit', () => {
    const { data } = workbook();
    for (let r = 3; r < 3 + MAX_HYPERLINKS; r++)
      data.cell(r, 2).hyperlink = { location: 'Data!A1' };
    expect(() => data.insertCopiedRows(1, 3)).toThrow(
      /a worksheet holds at most 66530 hyperlinks/,
    );
  });

  it('refuses what copying cannot carry yet, changing nothing', async () => {
    const cases: [(ws: Worksheet) => void, RegExp][] = [
      [
        (ws) =>
          ws.addDataValidation('B5:B9', {
            type: 'whole',
            operator: 'greaterThan',
            formula1: '0',
          }),
        /land inside data validations that would grow over them/,
      ],
      [
        (ws) =>
          ws.addConditionalFormat('C5:C9', {
            type: 'expression',
            formula: 'A1>0',
            style: { font: { bold: true } },
          }),
        /land inside conditional formats that would grow over them/,
      ],
      [
        (ws) => {
          ws.addTable({ name: 'T', ref: 'C3:D4', columns: ['a', 'b'] });
          ws.autoFilter = 'A5:H9';
        },
        /the copy of table "T" would meet the autofilter/,
      ],
      [
        (ws) => ws.merge('G4:G5'),
        /it would copy part of the merged range G4:G5/,
      ],
      [
        (ws) => {
          ws.merge('G5:G7');
          ws.merge('G3:H3');
        },
        /land inside the merged range G5:G7/,
      ],
    ];
    for (const [setup, error] of cases) {
      const { data } = workbook();
      setup(data);
      const before = data.cell('A6').value;
      expect(() => data.insertCopiedRows(6, 3, 2)).toThrow(error);
      expect(data.cell('A6').value).toEqual(before);
    }
    // Features elsewhere are not in the way.
    const { data } = workbook();
    data.addDataValidation('B9:B10', {
      type: 'whole',
      operator: 'greaterThan',
      formula1: '0',
    });
    data.autoFilter = 'A8:B9';
    data.cell('E8').note = 'n';
    data.addImage({ data: png, at: 'F8' });
    data.addTable({ name: 'T', ref: 'C10:D12', columns: ['a', 'b'] });
    data.cell('G9').hyperlink = { location: 'Data!A1' };
    const bold = { font: { bold: true } };
    data.addConditionalFormat('H9', {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    data.addConditionalFormat('H11', {
      type: 'expression',
      formula: 'TRUE',
      style: bold,
    });
    data.removeConditionalFormat('H11');
    data.insertCopiedRows(6, 3, 2);
    expect(data.cell('A6').value).toEqual({ kind: 'number', value: 3 });
    expect(data.conditionalFormats.map((f) => f.ranges)).toEqual([['H11']]);
    // A table around the new rows or columns would take them in.
    const tabled = workbook().data;
    tabled.addTable({ name: 'T', ref: 'C5:D9', columns: ['a', 'b'] });
    expect(() => tabled.insertCopiedRows(7, 1)).toThrow(
      /the copies would land inside table "T"/,
    );
    tabled.insertCopiedRows(10, 1);
    const cols = workbook().data;
    cols.addTable({ name: 'T', ref: 'C10:E12', columns: ['a', 'b', 'c'] });
    expect(() => cols.insertCopiedColumns('D', 'A')).toThrow(
      /the copies would land inside table "T"/,
    );
    // Copies inside what they copy, or originals pushed off the sheet.
    expect(() => data.insertCopiedRows(4, 3, 2)).toThrow(
      'cannot insert copied rows inside the rows they copy',
    );
    expect(() => data.insertCopiedRows(1_048_570, 1_048_570, 4)).toThrow(
      /push the copied rows past the sheet's end/,
    );
    // Copies past the sheet's end.
    expect(() => data.insertCopiedRows(1_048_576, 1, 2)).toThrow(
      /the copies would go past the sheet's end/,
    );
    expect(() => data.insertCopiedColumns('XFD', 'A', 2)).toThrow(
      /the copies would go past the sheet's end/,
    );
    expect(() => data.insertCopiedColumns('B', 'C', 0)).toThrow(/count/);
    expect(() => data.insertCopiedColumns('B', 'XFD', 2)).toThrow(
      /past the last column/,
    );
    expect(() => data.insertCopiedColumns('B', '1A')).toThrow(/invalid column/);
  });

  it('refuses what copying cannot carry read from the file', async () => {
    const setups: [(ws: Worksheet) => void, RegExp][] = [
      [
        (ws) => {
          ws.addTable({ name: 'T', ref: 'C2:D3', columns: ['a', 'b'] });
          ws.cell('D3').formula = '[@a]*2';
        },
        /cell D3 holds a structured reference without a table name, which copying out of table "T" cannot carry yet/,
      ],
    ];
    for (const [setup, error] of setups) {
      const { wb, data } = workbook();
      setup(data);
      const sheet = (await Workbook.read(await wb.write())).sheets[0]!;
      expect(() => sheet.insertCopiedRows(6, 3)).toThrow(error);
      // Elsewhere, they are not in the way.
      const again = (await Workbook.read(await wb.write())).sheets[0]!;
      again.insertCopiedRows(12, 9);
    }
  });

  it('copies what the file holds besides values, and reads odd ranges as in the way', async () => {
    const { wb, data } = workbook();
    data.autoFilter = 'A20:B30';
    data.merge('H20:I20');
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const base = utf8Decode(await pkg.read(part));
    const open = async (text: string) => {
      pkg.setPart(
        part,
        utf8Encode(text),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
      const read = await Workbook.read(await pkg.write());
      return { read, sheet: read.sheets[0]! };
    };
    const rich = await open(
      base.replace(
        /<row r="3"([^>]*)>.*?<\/row>/,
        '<row r="3"$1><c r="A3" t="inlineStr"><is><t>in</t><rPh sb="0" eb="1"><t>i</t></rPh></is></c>' +
          '<c r="B3"><f ca="1">NOW()</f><extLst xmlns:z="urn:z"/></c><extLst/></row>',
      ),
    );
    rich.sheet.insertCopiedRows(6, 3);
    const out = await xml(rich.read, part);
    expect(out).toContain(
      '<c r="A6" t="inlineStr"><is><t>in</t><rPh sb="0" eb="1"><t>i</t></rPh></is></c>',
    );
    expect(out).toContain(
      '<c r="B6"><f ca="1">NOW()</f><extLst xmlns:z="urn:z"/></c><extLst/></row>',
    );
    // An autofilter without a range is left as it is.
    const { sheet: filtered } = await open(
      base.replace(/<autoFilter ref="[^"]*"/, '<autoFilter'),
    );
    filtered.insertCopiedRows(6, 3);
    expect(filtered.autoFilter).toBeUndefined();
    const { sheet: merged } = await open(
      base.replace('ref="H20:I20"', 'ref="H20:"'),
    );
    expect(() => merged.insertCopiedRows(6, 3)).toThrow(
      /part of the merged range H20:/,
    );
  });

  it('copies a value with metadata, refusing a formula whose result has it', async () => {
    const { wb, data } = workbook();
    data.column('C').width = 12;
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/worksheets/sheet1.xml';
    const base = utf8Decode(await pkg.read(part));
    const open = async (text: string) => {
      pkg.setPart(
        part,
        utf8Encode(text),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
      );
      const book = await Workbook.read(await pkg.write());
      return { book, sheet: book.sheets[0]! };
    };
    // A value's metadata is copied when its type says so, and left behind
    // when it does not (the attribute defaults to false).
    const metadata = async (copy: string) => {
      const name = '/xl/metadata.xml';
      pkg.setPart(
        name,
        utf8Encode(
          '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
            '<metadataTypes count="1">' +
            `<metadataType name="XLRICHVALUE" copy="${copy}" pasteAll="${copy}"/>` +
            '</metadataTypes>' +
            '<valueMetadata count="1"><bk><rc t="1" v="0"/></bk></valueMetadata></metadata>',
        ),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml',
      );
      await pkg.setRelationships('/xl/workbook.xml', [
        ...(await pkg.relationships('/xl/workbook.xml')).filter(
          (r) => r.id !== 'rId90',
        ),
        {
          id: 'rId90',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata',
          target: 'metadata.xml',
        },
      ]);
    };
    const copiedVm = async (copy: string, vm = '01') => {
      await metadata(copy);
      const one = await open(base.replace('<c r="A3"', `<c r="A3" vm="${vm}"`));
      one.sheet.insertCopiedRows(6, 3);
      const text = utf8Decode(
        await (await OpcPackage.open(await one.book.write())).read(part),
      );
      return text.match(new RegExp(`vm="${vm}"`, 'g'))?.length ?? 0;
    };
    // `true` spells the same as `1`, and `01` names record 1.
    expect(await copiedVm('true')).toBe(2);
    expect(await copiedVm('0')).toBe(1);
    // One that names no record at all is left behind.
    expect(await copiedVm('1', 'x')).toBe(1);
    await metadata('1');
    // A formula's metadata describes the result cached for that formula.
    const computed = await open(
      base.replace('<c r="A3"', '<c r="A3" vm="1"><f>B3</f></c><c r="Z3"'),
    );
    expect(() => computed.sheet.insertCopiedRows(6, 3)).toThrow(
      /cell A3 holds a formula's result with metadata \(vm\)/,
    );
    // So do the cells an array formula spills into, which hold its results.
    const spilled = await open(
      base.replace(
        '<c r="A3"',
        '<c r="A3"><f t="array" ref="A3:B3">B1</f></c><c r="B3" vm="1"/><c r="Z3"',
      ),
    );
    expect(() => spilled.sheet.insertCopiedRows(6, 3)).toThrow(
      /cell B3 holds a formula's result with metadata \(vm\)/,
    );
    // Columns are read the same way.
    expect(() => spilled.sheet.insertCopiedColumns('E', 'A', 2)).toThrow(
      /cell B3 holds a formula's result with metadata \(vm\)/,
    );
    // Values beside the array's range, on every side of it, are copied.
    const beside = await open(
      base
        .replace('<c r="A2"', '<c r="B2" vm="1"/><c r="A2"')
        .replace(
          '<c r="A3"',
          '<c r="A3" vm="1"/><c r="D3" vm="1"/>' +
            '<c r="B3"><f t="array" ref="B3:C3">B1</f></c><c r="Z3"',
        )
        .replace('<c r="A4"', '<c r="B4" vm="1"/><c r="A4"'),
    );
    beside.sheet.insertCopiedRows(8, 2, 3);
    expect(
      utf8Decode(
        await (await OpcPackage.open(await beside.book.write())).read(part),
      ).match(/vm="1"/g),
    ).toHaveLength(8);
    const foreign = await open(
      base
        .replace(
          '<worksheet ',
          '<worksheet xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:z="urn:z" mc:Ignorable="z" ',
        )
        .replace(/<cols>(<col [^>]*)\/>/, '<cols>$1><z:meta/></col>'),
    );
    expect(() => foreign.sheet.insertCopiedColumns('E', 'A')).toThrow(
      /cannot insert copied columns on "Data": its column definitions \(<cols>\) hold extensions/,
    );
    foreign.sheet.insertCopiedRows(6, 3);
    // The insert's own refusals speak of copied rows too.
    const full = workbook().data;
    full.cell(1_048_576, 1).value = 1;
    expect(() => full.insertCopiedRows(2, 3)).toThrow(
      /cannot insert copied rows on "Data": it would push row 1048576/,
    );
  });
});
