import { describe, expect, it } from 'vitest';

import { NS_MAIN, NS_RELATIONSHIPS } from './namespace';
import {
  copiedSheetText,
  copyName,
  copyRefusal,
  renameSheetReferences,
} from './sheet-copy';

const XR = 'http://schemas.microsoft.com/office/spreadsheetml/2014/revision';

describe('copy names', () => {
  it('numbers from 2, skipping taken names and fitting 31 characters', () => {
    const taken = (names: string[]) => (name: string) =>
      names.some((n) => n.toLowerCase() === name.toLowerCase());
    expect(copyName('Data', taken([]))).toBe('Data (2)');
    expect(copyName('Data', taken(['data (2)', 'Data (3)']))).toBe('Data (4)');
    // A copy's copy counts on, as Excel does; a name that is all number stays.
    expect(copyName('Data (2)', taken(['Data', 'Data (2)']))).toBe('Data (3)');
    expect(copyName('(2)', taken([]))).toBe('(2) (2)');
    expect(copyName('A'.repeat(31), taken([]))).toBe(`${'A'.repeat(27)} (2)`);
    expect(copyName('A'.repeat(31), (name) => !name.endsWith('(10)'))).toBe(
      `${'A'.repeat(26)} (10)`,
    );
  });
});

describe('renaming sheet references', () => {
  it('names the copy where formulas named the sheet', () => {
    const cases: [string, string][] = [
      ['Data!A1+A1', "'Data (2)'!A1+A1"],
      ["'Data'!$A$1:$B$2+data!B3", "'Data (2)'!$A$1:$B$2+'Data (2)'!B3"],
      ['SUM(Data!total)+Other!A1', "SUM('Data (2)'!total)+Other!A1"],
      ['[1]Data!A1+"Data!A1"', '[1]Data!A1+"Data!A1"'],
      ['DataX!A1+Other:Third!A1', 'DataX!A1+Other:Third!A1'],
      ['A1+B2', 'A1+B2'],
      ['Data', 'Data'],
      ["'Data'+1", "'Data'+1"],
    ];
    for (const [formula, expected] of cases)
      expect(renameSheetReferences(formula, 'Data', 'Data (2)')).toBe(expected);
    expect(renameSheetReferences("'It''s'!A1", "It's", 'Copy')).toBe('Copy!A1');
    expect(renameSheetReferences("'It''s'!A1+X", "It's", "It's (2)")).toBe(
      "'It''s (2)'!A1+X",
    );
  });

  it('refuses references spanning sheets from or to it', () => {
    expect(() =>
      renameSheetReferences('SUM(Data:Other!A1)', 'Data', 'C'),
    ).toThrow(/spans sheets from or to "Data" \(Data:Other!A1\)/);
    expect(() =>
      renameSheetReferences("SUM('Other:Data'!A1)", 'Data', 'C'),
    ).toThrow(/spans sheets/);
  });
});

const sheet = (body: string, root = '') =>
  `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"${root}>${body}</worksheet>`;

describe('what a copy cannot carry', () => {
  it('refuses parts it relates to, value metadata and extensions naming the sheet', () => {
    expect(copyRefusal(sheet('<sheetData/>'), 'Data')).toBeUndefined();
    expect(
      copyRefusal(
        sheet(
          '<sheetData/><tableParts count="1"><tablePart r:id="rId1"/></tableParts>',
        ),
        'Data',
      ),
    ).toMatch(/relates to other parts/);
    // Declared anywhere, under any prefix.
    expect(
      copyRefusal(
        sheet(
          `<sheetData/><drawing xmlns:q="${NS_RELATIONSHIPS}" q:id="rId1"/>`,
        ),
        'Data',
      ),
    ).toMatch(/relates to other parts/);
    // Text reading like one is not one; another namespace under r is not.
    expect(
      copyRefusal(
        sheet(
          '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>r:id="rId1"</t></is></c></row></sheetData>' +
            '<drawing xmlns:r="urn:r" r:id="x"/>',
        ),
        'Data',
      ),
    ).toBeUndefined();
    // A value's metadata (vm) belongs to the workbook, which the copy shares.
    expect(
      copyRefusal(
        sheet(
          '<sheetData><row r="1"><c r="A1" vm="1"><v>1</v></c></row></sheetData>',
        ),
        'Data',
      ),
    ).toBeUndefined();
    expect(
      copyRefusal(
        sheet(
          '<sheetData/><extLst><ext><xm:f xmlns:xm="urn:xm">&#68;ata!A1</xm:f></ext></extLst>',
        ),
        'Data',
      ),
    ).toMatch(/extensions \(extLst\) name the sheet/);
    expect(
      copyRefusal(
        sheet("<sheetData/><extLst><ext><f>'It''s'!A1</f></ext></extLst>"),
        "It's",
      ),
    ).toMatch(/extensions/);
    expect(
      copyRefusal(
        sheet('<sheetData/><extLst><ext><f>Other!A1</f></ext></extLst>'),
        'Data',
      ),
    ).toBeUndefined();
    expect(copyRefusal(sheet('<drawing r:id="rId1"/>'), 'Data')).toMatch(
      /relates/,
    );
    // A form control's properties come along, so its relationship may stay.
    expect(
      copyRefusal(
        sheet(
          '<sheetData/><controls><control shapeId="1" r:id="rId1"/></controls>',
        ),
        'Data',
      ),
    ).toBeUndefined();
  });
});

describe('the form controls of a copy', () => {
  it('names the copy’s own shapes', () => {
    const text = sheet(
      '<sheetData/><mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14"><controls>' +
        '<control shapeId="1025" r:id="rId3" name="Check Box 1"/>' +
        '</controls></mc:Choice></mc:AlternateContent>',
    );
    expect(
      copiedSheetText(text, (formula) => formula, new Map([[1025, 2049]])),
    ).toContain('<control shapeId="2049" r:id="rId3" name="Check Box 1"/>');
    // Without the shape there is no copy to make.
    expect(() => copiedSheetText(text, (formula) => formula)).toThrow(
      /its VML drawing has not got/,
    );
  });
});

describe('copied sheet text', () => {
  it('renames formulas and drops what a copy may not share', () => {
    const text = sheet(
      `<sheetPr codeName="Sheet1" filterMode="0"/><sheetViews><sheetView tabSelected="1" workbookViewId="0"/></sheetViews>` +
        '<sheetData><row r="1"><c r="A1"><f>Data!B1&amp;"&lt;Data!"</f><v>1</v></c>' +
        '<c r="A2"><f t="shared" ref="A2:A3" si="0">A1</f></c><c r="A3"><f t="shared" si="0"/></c></row></sheetData>' +
        '<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>Data!$A$1&gt;0</formula></cfRule>' +
        `<cfRule type="colorScale" priority="2"><colorScale><cfvo type="formula" val='Data!$B$1'/><cfvo type="num" val="50"/></colorScale></cfRule></conditionalFormatting>` +
        '<dataValidations count="1"><dataValidation sqref="A1" xr:uid="{1}"><formula1>Data!$C$1</formula1><formula2>Other!A1</formula2></dataValidation></dataValidations>',
      ` xmlns:xr="${XR}" xr:uid="{R}" xmlns:c="urn:c" c:uid="C"`,
    );
    const out = copiedSheetText(text, (f) =>
      renameSheetReferences(f, 'Data', 'Data (2)'),
    );
    expect(out).toBe(
      sheet(
        `<sheetPr filterMode="0"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>` +
          `<sheetData><row r="1"><c r="A1"><f>'Data (2)'!B1&amp;"&lt;Data!"</f><v>1</v></c>` +
          '<c r="A2"><f t="shared" ref="A2:A3" si="0">A1</f></c><c r="A3"><f t="shared" si="0"/></c></row></sheetData>' +
          `<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula>'Data (2)'!$A$1&gt;0</formula></cfRule>` +
          `<cfRule type="colorScale" priority="2"><colorScale><cfvo type="formula" val="'Data (2)'!$B$1"/><cfvo type="num" val="50"/></colorScale></cfRule></conditionalFormatting>` +
          `<dataValidations count="1"><dataValidation sqref="A1"><formula1>'Data (2)'!$C$1</formula1><formula2>Other!A1</formula2></dataValidation></dataValidations>`,
        ` xmlns:xr="${XR}" xmlns:c="urn:c" c:uid="C"`,
      ),
    );
    // Cell text reading like an attribute stays; character data is renamed.
    const cells = sheet(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>hello xr:uid="KEEP" world</t></is></c></row></sheetData>' +
        '<dataValidations count="1"><dataValidation sqref="A1"><formula1><![CDATA[Data!$A$1>0]]>+Data!B1</formula1></dataValidation></dataValidations>' +
        '<!-- <sheetView tabSelected="1"> --><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula><![CDATA[Other!A1>0]]></formula></cfRule></conditionalFormatting>',
      ` xmlns:xr="${XR}" xr:uid="{R}"`,
    );
    expect(
      copiedSheetText(cells, (f) => renameSheetReferences(f, 'Data', 'Copy')),
    ).toBe(
      sheet(
        '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>hello xr:uid="KEEP" world</t></is></c></row></sheetData>' +
          '<dataValidations count="1"><dataValidation sqref="A1"><formula1>Copy!$A$1&gt;0+Copy!B1</formula1></dataValidation></dataValidations>' +
          '<!-- <sheetView tabSelected="1"> --><conditionalFormatting sqref="A1"><cfRule type="expression" priority="1"><formula><![CDATA[Other!A1>0]]></formula></cfRule></conditionalFormatting>',
        ` xmlns:xr="${XR}"`,
      ),
    );
    // Found by parsing: formula elements in cell text (character data),
    // a revision prefix taken by another namespace inside, an attribute
    // value reading like one, a `>` inside a quoted value.
    const parsed = sheet(
      '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[<formula>Data!A1</formula>]]></t></is></c></row></sheetData>' +
        `<sheetViews><sheetView xmlns:xr="urn:custom" xr:uid="KEEP" workbookViewId="0"/></sheetViews>` +
        `<conditionalFormatting sqref="A1" note='a xr:uid="KEEP" b' xr:uid="{F}"><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="IF(Data!$A$1>0,1,0)"/><cfvo type="max"/></colorScale></cfRule></conditionalFormatting>`,
      ` xmlns:xr="${XR}"`,
    );
    expect(
      copiedSheetText(parsed, (f) => renameSheetReferences(f, 'Data', 'Copy')),
    ).toBe(
      sheet(
        '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[<formula>Data!A1</formula>]]></t></is></c></row></sheetData>' +
          `<sheetViews><sheetView xmlns:xr="urn:custom" xr:uid="KEEP" workbookViewId="0"/></sheetViews>` +
          `<conditionalFormatting sqref="A1" note='a xr:uid="KEEP" b'><cfRule type="colorScale" priority="1"><colorScale><cfvo type="formula" val="IF(Copy!$A$1&gt;0,1,0)"/><cfvo type="max"/></colorScale></cfRule></conditionalFormatting>`,
        ` xmlns:xr="${XR}"`,
      ),
    );
    // <tableParts> goes (the copy gets its own), unless it holds more.
    const keep = (f: string) => f;
    expect(
      copiedSheetText(
        sheet(
          `<sheetData/><tableParts count="1"><tablePart xmlns:q="${NS_RELATIONSHIPS}" q:id="rId1"/></tableParts>`,
        ),
        keep,
      ),
    ).toBe(sheet('<sheetData/>'));
    for (const parts of [
      '<tableParts count="1" xmlns:p="urn:p" p:x="1"><tablePart r:id="rId1"/></tableParts>',
      '<tableParts count="1"><tablePart r:id="rId1"/><extLst/></tableParts>',
      '<tableParts count="1"><tablePart r:id="rId1" xmlns:p="urn:p" p:owner="KEEP"/></tableParts>',
      '<tableParts count="1"><tablePart r:id="rId1"><p:x xmlns:p="urn:p"/></tablePart></tableParts>',
      '<tableParts count="1"><tablePart r:id="rId1" r:other="x"/></tableParts>',
    ])
      expect(() =>
        copiedSheetText(sheet(`<sheetData/>${parts}`), keep),
      ).toThrow(/<tableParts> holds attributes or elements/);
    // So does <legacyDrawing> (the copy's notes get their own).
    expect(
      copiedSheetText(sheet('<sheetData/><legacyDrawing r:id="rId2"/>'), keep),
    ).toBe(sheet('<sheetData/>'));
    for (const legacy of [
      '<legacyDrawing r:id="rId2" xmlns:p="urn:p" p:x="1"/>',
      '<legacyDrawing r:id="rId2"><p:x xmlns:p="urn:p"/></legacyDrawing>',
    ])
      expect(() =>
        copiedSheetText(sheet(`<sheetData/>${legacy}`), keep),
      ).toThrow(/<legacyDrawing> holds attributes or elements/);
    // And <drawing> (the copy's pictures get their own).
    expect(
      copiedSheetText(sheet('<sheetData/><drawing r:id="rId3"/>'), keep),
    ).toBe(sheet('<sheetData/>'));
    expect(() =>
      copiedSheetText(
        sheet('<sheetData/><drawing r:id="rId3" xmlns:p="urn:p" p:x="1"/>'),
        keep,
      ),
    ).toThrow(/<drawing> holds attributes or elements/);
    // Nothing to rename: the text as it was, less what may not be shared.
    expect(
      copiedSheetText(sheet('<sheetData/>'), (f) =>
        renameSheetReferences(f, 'Data', 'Copy'),
      ),
    ).toBe(sheet('<sheetData/>'));
  });
});
