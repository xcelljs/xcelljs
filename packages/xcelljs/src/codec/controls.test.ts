import { describe, expect, it } from 'vitest';

import { splice } from '../xml';
import {
  controlAnchorEdits,
  controlAnchorsRefusal,
  controlEdits,
  controlPropertiesRefusal,
  controlPropertiesWith,
  controlsCopied,
  holdsControls,
  nextControlNumber,
  withControlCopies,
} from './controls';
import { NS_MAIN } from './namespace';

const PR = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const rename = (formula: string) => formula.replace(/\bData!/g, "'Data (2)'!");
const MAIN = new Map([['', NS_MAIN]]);
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';

describe('form control properties', () => {
  it('names the copy where the properties named the sheet', () => {
    const text =
      `<formControlPr xmlns="${PR}" objectType="Drop" fmlaLink="Data!$C$4"` +
      ' fmlaRange="Data!$A$1:$A$5" fmlaTxbx="$B$1" dropStyle="comboedit"/>';
    const copied = controlPropertiesWith(text, rename);
    expect(copied).toContain(`fmlaLink="'Data (2)'!$C$4"`);
    expect(copied).toContain(`fmlaRange="'Data (2)'!$A$1:$A$5"`);
    // A cell of its own sheet and anything else stay as written.
    expect(copied).toContain('fmlaTxbx="$B$1"');
    expect(copied).toContain('dropStyle="comboedit"');
    // Nothing to rename: the text as it was, declaration and all.
    const plain = `<?xml version="1.0"?><formControlPr xmlns="${PR}" objectType="Button"/>`;
    expect(controlPropertiesWith(plain, rename)).toBe(plain);
  });

  it('says what it cannot copy', () => {
    expect(
      controlPropertiesRefusal(`<formControlPr xmlns="${PR}"/>`),
    ).toBeUndefined();
    expect(controlPropertiesRefusal('<formControlPr')).toMatch(
      /part of it cannot be read/,
    );
    expect(controlPropertiesRefusal('<ax:ocx xmlns:ax="urn:ax"/>')).toMatch(
      /kind xcelljs does not model/,
    );
  });
});

describe('the controls a sheet lists', () => {
  const section = (body: string) =>
    `<controls xmlns="${NS_MAIN}">${body}</controls>`;

  it('gives each control the number its copy’s shape took', () => {
    // As Excel writes them: a control inside mc:AlternateContent.
    const text = `<worksheet>${section(
      '<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice Requires="x14">' +
        '<control shapeId="1025" r:id="rId3" name="Check Box 1"/>' +
        '</mc:Choice><mc:Fallback>' +
        '<control shapeId="1026" r:id="rId4" name="Drop Down 2"/>' +
        '</mc:Fallback></mc:AlternateContent>',
    )}</worksheet>`;
    const start = text.indexOf('<controls');
    const end = text.indexOf('</worksheet>');
    const edits = controlEdits(
      text.slice(start, end),
      start,
      MAIN,
      new Map([
        [1025, 2049],
        [1026, 2050],
      ]),
    );
    const copied = splice(text, edits);
    expect(copied).toContain(
      '<control shapeId="2049" r:id="rId3" name="Check Box 1"/>',
    );
    expect(copied).toContain('<control shapeId="2050" r:id="rId4"');
    // The section as a direct child of the sheet works the same way.
    const plain = section('<control shapeId="1025" r:id="rId3"/>');
    expect(
      splice(plain, controlEdits(plain, 0, MAIN, new Map([[1025, 4097]]))),
    ).toContain('<control shapeId="4097"');
  });

  it('refuses a control whose shape the copy has not got', () => {
    for (const control of [
      '<control shapeId="1025" r:id="rId3"/>',
      '<control r:id="rId3"/>',
      '<control shapeId="x" r:id="rId3"/>',
    ])
      expect(() =>
        controlEdits(section(control), 0, MAIN, new Map([[7, 8]])),
      ).toThrow(/its VML drawing has not got/);
    // An element of another namespace is no control of the sheet's.
    expect(
      controlEdits(
        `<controls xmlns="urn:other"><control shapeId="1025"/></controls>`,
        0,
        MAIN,
        new Map(),
      ),
    ).toEqual([]);
  });
});

describe('form controls following a row or column edit', () => {
  const XDR =
    'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
  const anchor = (
    fromCol: number,
    fromRow: number,
    toCol: number,
    toRow: number,
  ) =>
    `<anchor moveWithCells="1"><from><xdr:col>${fromCol}</xdr:col><xdr:colOff>7</xdr:colOff>` +
    `<xdr:row>${fromRow}</xdr:row><xdr:rowOff>8</xdr:rowOff></from>` +
    `<to><xdr:col>${toCol}</xdr:col><xdr:colOff>9</xdr:colOff>` +
    `<xdr:row>${toRow}</xdr:row><xdr:rowOff>1</xdr:rowOff></to></anchor>`;
  const section = (body: string) =>
    `<controls xmlns:xdr="${XDR}"><control shapeId="1025" name="Check Box 1">` +
    `<controlPr defaultSize="0">${body}</controlPr></control></controls>`;
  const insert = { axis: 'row', at: 1, count: 2 } as const;

  it('knows the section holding them, wrapped or not', () => {
    expect(holdsControls(section(anchor(2, 2, 3, 3)), MAIN)).toBe(true);
    expect(
      holdsControls(
        `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">${section(
          anchor(2, 2, 3, 3),
        )}</mc:Choice><mc:Fallback/></mc:AlternateContent>`,
        MAIN,
      ),
    ).toBe(true);
    expect(holdsControls('<oleObjects/>', MAIN)).toBe(false);
    // A wrapper holding anything else holds more than xcelljs moves.
    expect(
      holdsControls(
        `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14">` +
          `${section(anchor(2, 2, 3, 3))}<oleObjects/></mc:Choice></mc:AlternateContent>`,
        MAIN,
      ),
    ).toBe(false);
    // And one wrapping no controls at all is none.
    expect(
      holdsControls(
        `<mc:AlternateContent xmlns:mc="${MC}"><mc:Choice Requires="x14"/></mc:AlternateContent>`,
        MAIN,
      ),
    ).toBe(false);
    // One that cannot be read holds nothing xcelljs moves.
    expect(holdsControls('<controls', MAIN)).toBe(false);
  });

  it('moves each control with the cells it is drawn over', () => {
    const text = section(anchor(2, 2, 3, 3));
    expect(controlAnchorsRefusal(text, MAIN, insert)).toBeUndefined();
    const moved = splice(text, controlAnchorEdits(text, 0, MAIN, insert));
    expect(moved).toContain(
      '<from><xdr:col>2</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>4</xdr:row>',
    );
    expect(moved).toContain(
      '<to><xdr:col>3</xdr:col><xdr:colOff>9</xdr:colOff><xdr:row>5</xdr:row>',
    );
    // Nothing of it moved: no edit to make.
    expect(
      controlAnchorEdits(text, 0, MAIN, { axis: 'row', at: 9, count: 1 }),
    ).toEqual([]);
  });

  it('knows the controls the copied rows and columns are drawn over', () => {
    const text = section(anchor(2, 2, 3, 3));
    const on = (axis: 'row' | 'col', first: number, last: number) =>
      controlsCopied(text, MAIN, axis, first, last).map((one) => one.shapeId);
    // Rows 3 and 4, columns C and D, counted from 1.
    expect(on('row', 4, 9)).toEqual([1025]);
    expect(on('row', 5, 9)).toEqual([]);
    expect(on('col', 1, 3)).toEqual([1025]);
    expect(on('col', 5, 9)).toEqual([]);
    // One with no anchor to read is drawn over nothing xcelljs knows.
    expect(controlsCopied(section('<anchor/>'), MAIN, 'row', 1, 9)).toEqual([]);
    // What a copy of it would be named and related to.
    expect(controlsCopied(text, MAIN, 'row', 4, 9)).toEqual([
      {
        shapeId: 1025,
        name: 'Check Box 1',
        relationshipId: undefined,
        anchor: [2, 0, 2, 0, 3, 0, 3, 0],
      },
    ]);
    expect(nextControlNumber(text, MAIN)).toBe(2);
  });

  it('writes a copy of a control after the others', () => {
    const REL =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
    const text =
      `<controls xmlns:xdr="${XDR}" xmlns:r="${REL}">` +
      '<control shapeId="1025" r:id="rId7" name="Check Box 1">' +
      `<controlPr defaultSize="0">${anchor(2, 2, 3, 3)}</controlPr>` +
      '</control></controls>';
    expect(controlsCopied(text, MAIN, 'row', 3, 4)).toEqual([
      {
        shapeId: 1025,
        name: 'Check Box 1',
        relationshipId: 'rId7',
        anchor: [2, 0, 2, 0, 3, 0, 3, 0],
      },
    ]);
    const copies = new Map([
      [1025, { shapeId: 1026, relationshipId: 'rId1', name: 'Check Box 2' }],
    ]);
    const copied = withControlCopies(text, MAIN, 'row', 7, copies);
    expect(copied).toContain(
      '<control shapeId="1026" r:id="rId1" name="Check Box 2">',
    );
    // Seven rows on, the same cells wide, the offsets as written.
    expect(copied.slice(copied.lastIndexOf('<control '))).toContain(
      '<xdr:row>9</xdr:row><xdr:rowOff>8</xdr:rowOff>',
    );
    expect(copied.slice(copied.lastIndexOf('<control '))).toContain(
      '<xdr:row>10</xdr:row><xdr:rowOff>1</xdr:rowOff>',
    );
    // A column copy moves the columns instead.
    expect(
      withControlCopies(text, MAIN, 'col', 3, copies).slice(text.length - 20),
    ).toContain('<xdr:col>5</xdr:col>');
    // Nothing named, nothing written; a section with no controls either.
    expect(withControlCopies(text, MAIN, 'row', 7, new Map())).toBe(text);
    expect(withControlCopies('<x/>', MAIN, 'row', 7, copies)).toBe('<x/>');
    // A control with no name or properties part is copied all the same,
    // and anything else written in `<controls>` is left alone.
    const bare =
      `<controls xmlns:xdr="${XDR}"><z:x xmlns:z="urn:z"/>` +
      '<control shapeId="1025">' +
      `<controlPr defaultSize="0">${anchor(2, 2, 3, 3)}</controlPr>` +
      '</control></controls>';
    expect(controlsCopied(bare, MAIN, 'row', 3, 4)).toEqual([
      {
        shapeId: 1025,
        name: '',
        relationshipId: undefined,
        anchor: [2, 0, 2, 0, 3, 0, 3, 0],
      },
    ]);
    expect(nextControlNumber(bare, MAIN)).toBe(1);
    const plain = withControlCopies(bare, MAIN, 'row', 7, copies);
    expect(plain).toContain('<control shapeId="1026">');
    expect(plain).not.toContain('name=');
    expect(plain).toContain('<z:x xmlns:z="urn:z"/>');
  });

  it('says what it cannot move', () => {
    // An anchor xcelljs cannot read, and one it has not got at all.
    for (const body of [
      anchor(2, 2, 3, 3).replace(
        '<xdr:row>2</xdr:row>',
        '<xdr:row>x</xdr:row>',
      ),
      '<anchor><from><xdr:col>2</xdr:col></from></anchor>',
      '<anchor><nope/></anchor>',
      '',
    ])
      expect(controlAnchorsRefusal(section(body), MAIN, insert)).toMatch(
        /"Check Box 1" of it has no anchor xcelljs can read/,
      );
    // One with no name of its own is named by nothing.
    expect(
      controlAnchorsRefusal(
        section('<anchor/>').replace(' name="Check Box 1"', ''),
        MAIN,
        insert,
      ),
    ).toMatch(/the form control "" of it has no anchor/);
    // One the edit would push off the sheet.
    expect(
      controlAnchorsRefusal(
        section(anchor(2, 1048574, 3, 1048575)),
        MAIN,
        insert,
      ),
    ).toMatch(/push the form control "Check Box 1" of it off the sheet/);
  });
});
