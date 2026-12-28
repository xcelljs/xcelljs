import { describe, expect, it } from 'vitest';

import { PLAIN_BOX, VmlDrawing, copiedBox, noteAnchor, vmlBlocks } from './vml';

const INSERT = { axis: 'row', at: 2, count: 1 } as const;

const V = 'urn:schemas-microsoft-com:vml';
const O = 'urn:schemas-microsoft-com:office:office';
const X = 'urn:schemas-microsoft-com:office:excel';
const ROOT = `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${X}">`;
const LAYOUT = (data: string) =>
  `<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="${data}"/></o:shapelayout>`;
const TYPE = '<v:shapetype id="_x0000_t202"/>';
const NOTE = (
  id: number,
  row: number,
  col: number,
  extra = '',
  style = 'visibility:hidden',
) =>
  `<v:shape id="_x0000_s${id}" style="${style}"><x:ClientData ObjectType="Note">${extra}<x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`;

const noBlocks = () => {
  throw new Error('no block expected');
};

describe('shape-id blocks', () => {
  it('reads idmap lists and shape ids, leniently', () => {
    expect(
      vmlBlocks(
        `<o:idmap data="1, 3,x"/><o:idmap data=''/><v:shape id="_x0000_s5121"><br></xml>`,
      ).sort(),
    ).toEqual([1, 3, 5]);
  });
});

describe('note anchors', () => {
  it('places the box beside the cell, turned back at the sheet’s edges', () => {
    expect(noteAnchor(1, 1)).toEqual([1, 15, 0, 2, 3, 15, 3, 16]);
    expect(noteAnchor(5, 2)).toEqual([2, 15, 3, 10, 4, 15, 7, 4]);
    expect(noteAnchor(1_048_576, 16_384)).toEqual([
      16_380, 15, 1_048_571, 10, 16_382, 15, 1_048_575, 4,
    ]);
  });
});

describe('VML drawings', () => {
  it('reads note shapes by namespace, whatever the prefixes', () => {
    const drawing = VmlDrawing.parse(
      `<xml><a:shapelayout xmlns:a="${O}"><a:idmap data="2"/></a:shapelayout>` +
        `<b:shape xmlns:b="${V}" xmlns:c="${O}" c:spid="_x0000_s2049"><d:ClientData xmlns:d="${X}" ObjectType="Note"><d:Visible/><d:Row> 1 </d:Row><d:Column>0</d:Column></d:ClientData></b:shape>` +
        `<b:shape xmlns:b="${V}"><d:ClientData xmlns:d="${X}" ObjectType="Checkbox"/></b:shape>` +
        `<b:shape xmlns:b="${V}"><d:ClientData xmlns:d="${X}" ObjectType="Note"><d:Row/><d:Column>0</d:Column></d:ClientData></b:shape>` +
        `<b:shape xmlns:b="${V}"><b:fill/></b:shape><z:shape xmlns:z="urn:other"/></xml>`,
    );
    expect(drawing.editable).toBe(true);
    expect(drawing.visible(2, 1)).toBe(true);
    expect(drawing.visible(1, 1)).toBeUndefined();
    expect(drawing.isEmpty).toBe(false);
    expect(drawing.isModified).toBe(false);
    expect(drawing.serialize()).toContain('<z:shape');
  });

  it('keeps parts it cannot edit read-only', () => {
    expect(VmlDrawing.parse('<xml><br></xml>').editable).toBe(false);
    expect(VmlDrawing.parse('<xml/>').editable).toBe(false);
    const latin = VmlDrawing.parse(
      `<?xml version="1.0" encoding="windows-1252"?>${ROOT}${NOTE(1025, 0, 0)}</xml>`,
    );
    expect(latin.editable).toBe(false);
    expect(
      VmlDrawing.parse(`<?xml version="1.0" encoding="UTF-8"?>${ROOT}</xml>`)
        .editable,
    ).toBe(true);
  });

  it('adds shapes with free ids in the claimed blocks', () => {
    const text = `${ROOT}${LAYOUT('1')}${TYPE}${NOTE(1025, 0, 0)}${NOTE(1026, 1, 0)}</xml>`;
    const drawing = VmlDrawing.parse(text);
    drawing.set(3, 3, false, drawing.box(3, 3) ?? PLAIN_BOX, noBlocks);
    drawing.set(4, 4, true, drawing.box(4, 4) ?? PLAIN_BOX, noBlocks);
    expect(drawing.visible(4, 4)).toBe(true);
    drawing.set(4, 4, true, drawing.box(4, 4) ?? PLAIN_BOX, noBlocks); // unchanged
    drawing.set(4, 4, false, drawing.box(4, 4) ?? PLAIN_BOX, noBlocks);
    expect(drawing.visible(4, 4)).toBe(false);
    const xml = drawing.serialize();
    expect(xml.startsWith(text.slice(0, -'</xml>'.length))).toBe(true);
    expect(xml).toContain('<v:shape id="_x0000_s1027"');
    expect(xml).toContain('<v:shape id="_x0000_s1028"');
    expect(xml).toContain('<x:Row>2</x:Row><x:Column>2</x:Column>');
    expect(xml).toContain('z-index:3;visibility:hidden');
    expect(xml.slice(ROOT.length)).not.toContain('xmlns:v="');
    // The note type is there already.
    expect(xml.match(/id="_x0000_t202"/g)).toHaveLength(1);
  });

  it('claims another block when its blocks are full', () => {
    const ids = Array.from({ length: 1023 }, (_, i) =>
      NOTE(1025 + i, i, 0),
    ).join('');
    const drawing = VmlDrawing.parse(`${ROOT}${LAYOUT('1')}${ids}</xml>`);
    const blocks = [4];
    drawing.set(2000, 1, false, PLAIN_BOX, () => blocks.shift()!);
    const xml = drawing.serialize();
    expect(xml).toContain('data="1,4"');
    expect(xml).toContain('id="_x0000_s4097"');
  });

  it('adds layout, shape type and declarations to a drawing without them', () => {
    const drawing = VmlDrawing.parse(
      `<xml xmlns:v="urn:other"><v:shape id="_x0000_s1"/></xml>`,
    );
    drawing.set(1, 1, true, PLAIN_BOX, () => 7);
    const xml = drawing.serialize();
    expect(xml).toContain(
      `<xml xmlns:v="urn:other"><o:shapelayout xmlns:o="${O}" xmlns:v="${V}" v:ext="edit"><o:idmap v:ext="edit" data="7"/></o:shapelayout>`,
    );
    expect(xml).toContain(`<v:shapetype xmlns:v="${V}"`);
    expect(xml).toContain(
      `<v:shape xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${X}" id="_x0000_s7169"`,
    );
    expect(xml).toContain('<x:Visible/><x:Row>0</x:Row>');
  });

  it('shows and hides shapes read from the file in place', () => {
    const text =
      `${ROOT}${LAYOUT('1')}${NOTE(1025, 0, 0)}` +
      NOTE(
        1026,
        1,
        1,
        '<x:Anchor>1</x:Anchor><x:Visible/>',
        'width:9pt;visibility:visible',
      ) +
      NOTE(1027, 2, 2, '', 'width:9pt') +
      `<v:shape id="_x0000_s1028"><x:ClientData ObjectType="Note"><x:Row>3</x:Row><x:Column>3</x:Column></x:ClientData></v:shape></xml>`;
    const drawing = VmlDrawing.parse(text);
    drawing.set(1, 1, false, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks); // unchanged
    expect(drawing.isModified).toBe(false);
    expect(drawing.serialize()).toBe(text);
    drawing.set(1, 1, true, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    drawing.set(2, 2, false, drawing.box(2, 2) ?? PLAIN_BOX, noBlocks);
    drawing.set(3, 3, true, drawing.box(3, 3) ?? PLAIN_BOX, noBlocks);
    drawing.set(4, 4, true, drawing.box(4, 4) ?? PLAIN_BOX, noBlocks);
    expect(drawing.visible(1, 1)).toBe(true);
    let xml = drawing.serialize();
    expect(xml).toContain(
      '<v:shape id="_x0000_s1025" style="visibility:visible"><x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/></x:ClientData>',
    );
    expect(xml).toContain(
      'style="width:9pt;visibility:hidden"><x:ClientData ObjectType="Note"><x:Anchor>1</x:Anchor><x:Row>1</x:Row>',
    );
    expect(xml).toContain(
      'style="width:9pt;visibility:visible"><x:ClientData ObjectType="Note"><x:Row>2',
    );
    expect(xml).toContain(
      '<v:shape id="_x0000_s1028" style="visibility:visible">',
    );
    // Back to how it was: no edit left.
    drawing.set(1, 1, false, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    drawing.set(2, 2, true, drawing.box(2, 2) ?? PLAIN_BOX, noBlocks);
    drawing.set(3, 3, false, drawing.box(3, 3) ?? PLAIN_BOX, noBlocks);
    drawing.set(4, 4, false, drawing.box(4, 4) ?? PLAIN_BOX, noBlocks);
    xml = drawing.serialize();
    expect(xml).toBe(text);
  });

  it('removes shapes, read or added, and knows when it is empty', () => {
    const text = `${ROOT}${LAYOUT('1')}${TYPE}${NOTE(1025, 0, 0)}</xml>`;
    const drawing = VmlDrawing.parse(text);
    drawing.set(1, 1, true, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    drawing.set(2, 2, false, drawing.box(2, 2) ?? PLAIN_BOX, noBlocks);
    drawing.remove(2, 2);
    drawing.remove(9, 9); // none
    expect(drawing.isEmpty).toBe(false);
    drawing.remove(1, 1);
    expect(drawing.isEmpty).toBe(true);
    expect(drawing.visible(1, 1)).toBeUndefined();
    expect(drawing.serialize()).toBe(`${ROOT}${LAYOUT('1')}${TYPE}</xml>`);
  });

  it('handles default namespaces, odd layouts and unsorted blocks', () => {
    const text =
      `<xml xmlns="${V}" xmlns:o="${O}" xmlns:w="urn:w"><o:shapelayout><o:other/><o:idmap/><o:idmap data="3,1,x"/></o:shapelayout>` +
      `<shapetype id="other"/><shape w:spid="_x0000_s3073"><ClientData xmlns="${X}" ObjectType="Note"><Row>0</Row><Column>0</Column></ClientData></shape></xml>`;
    const drawing = VmlDrawing.parse(text);
    drawing.set(1, 1, true, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    drawing.set(2, 2, false, drawing.box(2, 2) ?? PLAIN_BOX, noBlocks);
    const xml = drawing.serialize();
    expect(xml).toContain(
      '<Row>0</Row><Column>0</Column><Visible/></ClientData>',
    );
    // Block 1 comes first, though block 3 is listed first.
    expect(xml).toContain('id="_x0000_s1025"');
    expect(xml).toContain('data="3,1"');
    // Without an idmap, removing a shape adds none.
    const bare = VmlDrawing.parse(`${ROOT}${NOTE(5, 0, 0)}</xml>`);
    bare.remove(1, 1);
    expect(bare.serialize()).toBe(`${ROOT}</xml>`);
  });

  it('does not reuse the ids of shapes inside groups', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}<v:group id="_x0000_s1025"><v:shape o:spid="_x0000_s1026"/></v:group></xml>`,
    );
    drawing.set(1, 1, false, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    expect(drawing.serialize()).toContain('<v:shape id="_x0000_s1027"');
  });

  it('finds ids written with character references', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}<v:shape id="_x0000_s&#49;025"/><v:shape o:spid="_x0000_s&#x31;026"/></xml>`,
    );
    drawing.set(1, 1, false, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    expect(drawing.serialize()).toContain('<v:shape id="_x0000_s1027"');
    // Read leniently, an out-of-range reference stays as written.
    expect(
      vmlBlocks('<v:shape id="_x0000_s&#50;049"/><v:shape id="&#x110000;"/>'),
    ).toEqual([2]);
  });

  it('reads cells written with character references', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${NOTE(1025, 0, 1, '<x:Visible/>').replace('<x:Row>0</x:Row>', '<x:Row>&#48;</x:Row>').replace('<x:Column>1</x:Column>', '<x:Column>&#x31;</x:Column>')}</xml>`,
    );
    expect(drawing.visible(1, 2)).toBe(true);
    // The shape is found: no second box for the cell.
    drawing.set(1, 2, true, drawing.box(1, 2) ?? PLAIN_BOX, noBlocks);
    expect(drawing.isModified).toBe(false);
  });

  it('creates a drawing as Excel writes one', () => {
    const drawing = VmlDrawing.create(3);
    expect(drawing.isEmpty).toBe(true);
    drawing.set(1, 1, false, drawing.box(1, 1) ?? PLAIN_BOX, noBlocks);
    const xml = drawing.serialize();
    expect(xml).toContain('<o:idmap v:ext="edit" data="3"/>');
    expect(xml).toContain('<v:shape id="_x0000_s3073"');
    expect(xml).toContain('<x:Anchor>1, 15, 0, 2, 3, 15, 3, 16</x:Anchor>');
  });
});

describe('following row edits', () => {
  it('moves note shapes, their rows and boxes', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        NOTE(1025, 2, 1, '<x:Anchor>2, 15, 1, 10, 4, 15, 5, 4</x:Anchor>') +
        NOTE(1026, 4, 1) +
        NOTE(1027, 6, 1, '<x:Anchor>bad</x:Anchor>') +
        NOTE(
          1028,
          8,
          1,
          '<x:Anchor>2, 15, 7, 10, 4, 15, 1048575, 4</x:Anchor>',
        ) +
        '</xml>',
    );
    expect(drawing.checkShift(INSERT)).toBeUndefined();
    // Moved in an order where one lands where another still is.
    drawing.move({ row: 3, col: 2 }, { row: 5, col: 2 });
    drawing.move({ row: 5, col: 2 }, { row: 7, col: 2 });
    drawing.move({ row: 7, col: 2 }, { row: 9, col: 3 });
    drawing.move({ row: 9, col: 2 }, { row: 11, col: 2 });
    // A cell with no shape: nothing to move.
    drawing.move({ row: 20, col: 2 }, { row: 22, col: 2 });
    drawing.settle();
    expect(drawing.visible(5, 2)).toBe(false);
    expect(drawing.visible(3, 2)).toBeUndefined();
    const xml = drawing.serialize();
    expect(xml).toContain(
      '<x:Anchor>2, 15, 3, 10, 4, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>1</x:Column>',
    );
    expect(xml).toContain('<x:Row>6</x:Row><x:Column>1</x:Column>');
    // An anchor it cannot read stays; the cell moves.
    expect(xml).toContain(
      '<x:Anchor>bad</x:Anchor><x:Row>8</x:Row><x:Column>2</x:Column>',
    );
    // A box at the sheet's end stays on it.
    expect(xml).toContain(
      '<x:Anchor>2, 15, 7, 10, 4, 15, 1048575, 4</x:Anchor><x:Row>10</x:Row>',
    );
    // Moved, then removed: gone.
    drawing.move({ row: 5, col: 2 }, undefined);
    expect(drawing.serialize()).not.toContain('_x0000_s1025');
  });

  it('moves the box of a shape added here as it moves a read one', () => {
    const drawing = VmlDrawing.create(1);
    drawing.set(1, 2, false, drawing.box(1, 2) ?? PLAIN_BOX, noBlocks);
    drawing.move({ row: 1, col: 2 }, { row: 2, col: 2 });
    drawing.settle();
    // Excel's box for B1 (from row 0, 2px down), one row down: as when
    // the note is written, read back and then moved.
    expect(drawing.serialize()).toContain(
      '<x:Anchor>2, 15, 1, 2, 4, 15, 4, 16</x:Anchor>',
    );
    drawing.move({ row: 2, col: 2 }, { row: 3, col: 3 });
    drawing.settle();
    expect(drawing.serialize()).toContain(
      '<x:Anchor>3, 15, 2, 2, 5, 15, 5, 16</x:Anchor>',
    );
    // Its style keeps where it was first placed, as a read shape's does.
    expect(drawing.serialize()).toContain(
      'margin-left:107.25pt;margin-top:1.5pt;',
    );
  });

  it('tells which shapes hold markup in their position', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:Row>2<z:meta xmlns:z="urn:z"/></x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1026"><x:ClientData ObjectType="Note"><x:Row>4</x:Row><x:Column>1</x:Column><x:Anchor>1, 15, 3, 10, 3, 15, 7, 4<!-- c --></x:Anchor></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1027"><x:ClientData ObjectType="Note"><x:Row><![CDATA[6]]></x:Row><x:Column>1</x:Column><x:Anchor/></x:ClientData></v:shape>' +
        '</xml>',
    );
    expect(drawing.marked(3, 2)).toBe(true);
    expect(drawing.marked(5, 2)).toBe(true);
    // Character data is text; an empty anchor holds nothing.
    expect(drawing.marked(7, 2)).toBe(false);
    expect(drawing.marked(9, 9)).toBe(false);
  });

  it('moves shapes added here, and refuses what it cannot move', () => {
    const drawing = VmlDrawing.create(1);
    drawing.set(3, 2, true, drawing.box(3, 2) ?? PLAIN_BOX, noBlocks);
    drawing.set(5, 2, false, drawing.box(5, 2) ?? PLAIN_BOX, noBlocks);
    drawing.move({ row: 3, col: 2 }, { row: 5, col: 2 });
    drawing.move({ row: 5, col: 2 }, { row: 6, col: 2 });
    drawing.settle();
    expect(drawing.visible(5, 2)).toBe(true);
    expect(drawing.visible(6, 2)).toBe(false);
    expect(drawing.serialize()).toContain(
      '<x:Row>4</x:Row><x:Column>1</x:Column>',
    );
    expect(VmlDrawing.parse('<xml/>').checkShift(INSERT)).toMatch(
      /cannot be read/,
    );
    // A form control without an anchor xcelljs can read cannot move.
    expect(
      VmlDrawing.parse(
        `${ROOT}<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"/></v:shape></xml>`,
      ).checkShift(INSERT),
    ).toMatch(/no anchor xcelljs can read/);
  });
});

describe('copying note shapes', () => {
  const read = () =>
    VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        '<v:shape id="_x0000_s1025" o:spid="_x0000_s1025" style="position:absolute;z-index:1;visibility:visible"><x:ClientData ObjectType="Note"><x:Anchor>5, 0, 8, 0, 9, 0, 12, 0</x:Anchor><x:Visible/><x:Row>2</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1026" style="visibility:hidden"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 3, 10, 3, 15, 7, 4</x:Anchor><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '</xml>',
    );

  it('places the copy’s box as a new note’s, the original’s size', () => {
    // Excel's box for a new note, kept as it is.
    expect(copiedBox(noteAnchor(3, 2), 7, 2)).toEqual(noteAnchor(7, 2));
    expect(copiedBox(noteAnchor(3, 2), 1, 2)).toEqual(noteAnchor(1, 2));
    expect(copiedBox([5, 0, 8, 0, 9, 0, 12, 0], 7, 2)).toEqual([
      2, 15, 5, 10, 6, 15, 9, 10,
    ]);
    // Offsets past a column or row carry over.
    expect(copiedBox([1, 0, 1, 0, 1, 60, 1, 15], 3, 1)).toEqual([
      1, 15, 1, 10, 2, 11, 2, 5,
    ]);
    // Kept on the sheet.
    expect(copiedBox([0, 0, 0, 0, 9, 0, 9, 0], 1_048_576, 16_384)).toEqual([
      16_374, 15, 1_048_566, 10, 16_383, 15, 1_048_575, 10,
    ]);
  });

  it('copies read shapes with ids of their own, on top', () => {
    const drawing = read();
    expect(drawing.checkCopy(3, 2)).toBeUndefined();
    expect(drawing.checkCopy(9, 9)).toBeUndefined();
    drawing.copy({ row: 3, col: 2 }, { row: 7, col: 2 }, noBlocks);
    drawing.copy({ row: 5, col: 2 }, { row: 8, col: 2 }, noBlocks);
    drawing.copy({ row: 9, col: 9 }, { row: 10, col: 9 }, noBlocks);
    const xml = drawing.serialize();
    expect(xml).toContain(
      '<v:shape id="_x0000_s1027" o:spid="_x0000_s1027" style="position:absolute;z-index:3;visibility:visible"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, 5, 10, 6, 15, 9, 10</x:Anchor><x:Visible/><x:Row>6</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1028" style="visibility:hidden;z-index:4"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, 6, 10, 4, 15, 10, 4</x:Anchor><x:Row>7</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>',
    );
    const again = drawing.reread();
    expect(again.isModified).toBe(true);
    expect(again.visible(7, 2)).toBe(true);
    expect(again.visible(8, 2)).toBe(false);
    expect(again.serialize()).toBe(xml);
    expect(read().reread().isModified).toBe(false);
  });

  it('puts copies and new shapes in front of every shape', () => {
    const shape = (id: number, row: number, z: string) =>
      `<v:shape id="_x0000_s${id}" style="position:absolute;z-index:${z}"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 1, 10, 3, 15, 5, 4</x:Anchor><x:Row>${row}</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>`;
    const text =
      `${ROOT}${LAYOUT('1')}${TYPE}` +
      shape(1025, 2, '100') +
      shape(1026, 4, '&#50;00') +
      '</xml>';
    const drawing = VmlDrawing.parse(text);
    drawing.copy({ row: 3, col: 2 }, { row: 7, col: 2 }, noBlocks);
    drawing.copy({ row: 5, col: 2 }, { row: 8, col: 2 }, noBlocks);
    const xml = drawing.serialize();
    expect(xml).toContain(
      'id="_x0000_s1027" style="position:absolute;z-index:201"',
    );
    expect(xml).toContain(
      'id="_x0000_s1028" style="position:absolute;z-index:202"',
    );
    // A note added later goes in front of the copies.
    const again = drawing.reread();
    again.set(9, 2, false, PLAIN_BOX, noBlocks);
    expect(again.serialize()).toMatch(/_x0000_s1029"[^>]*z-index:203;/);
    // A copy of a shape at auto, or without a z-index or style, is put in
    // front too.
    const plain = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        shape(1025, 2, 'auto ').replace(
          ';z-index:auto "',
          ';z-index:auto ;visibility:hidden"',
        ) +
        shape(1026, 4, '200') +
        shape(1027, 6, '1').replace(
          ' style="position:absolute;z-index:1"',
          '',
        ) +
        shape(1028, 8, '1').replace(';z-index:1', ';') +
        shape(1029, 10, '1').replace(';z-index:1', '') +
        '</xml>',
    );
    for (const row of [3, 7, 9, 11])
      plain.copy({ row, col: 2 }, { row: row + 10, col: 2 }, noBlocks);
    const copies = plain.serialize();
    expect(copies).toContain(
      'id="_x0000_s1030" style="position:absolute;z-index:201;visibility:hidden"',
    );
    expect(copies).toContain('id="_x0000_s1031" style="z-index:202"');
    expect(copies).toContain(
      'id="_x0000_s1032" style="position:absolute;z-index:203"',
    );
    expect(copies).toContain(
      'id="_x0000_s1033" style="position:absolute;z-index:204"',
    );
    // Without a z-index, shapes count.
    const added = VmlDrawing.parse(text.replace(/z-index:[^"]*/g, ''));
    added.set(9, 2, false, PLAIN_BOX, noBlocks);
    expect(added.serialize()).toMatch(/_x0000_s1027"[^>]*z-index:3;/);
  });

  it('refuses shapes whose position holds markup or whose box cannot be read', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 1, 10, 3, 15, 5, 4</x:Anchor><x:Row>2<!-- c --></x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1026"><x:ClientData ObjectType="Note"><x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '<v:shape id="_x0000_s1027" o:spid="x"><x:ClientData ObjectType="Note"><x:Anchor>a</x:Anchor><x:Row>6</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>' +
        '</xml>',
    );
    expect(drawing.checkCopy(3, 2)).toMatch(
      /note shape on B3 holds markup that copying it would lose/,
    );
    expect(drawing.checkCopy(5, 2)).toMatch(
      /box of the note shape on B5 has no anchor/,
    );
    expect(drawing.checkCopy(7, 2)).toMatch(/B7 has no anchor/);
  });
});

describe('copying the sheet', () => {
  it('numbers the copy’s shapes afresh, boxes and all', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}` +
        `<v:shape id="_x0000_s1025" o:spid="_x0000_s1025" style="z-index:1"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 5, 15, 9, 4</x:Anchor><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape>` +
        `${NOTE(1026, 2, 1)}</xml>`,
    );
    drawing.set(6, 6, true, drawing.box(6, 6) ?? PLAIN_BOX, noBlocks);
    expect(drawing.checkSheetCopy()).toBeUndefined();
    let next = 6;
    const { text: copied } = drawing.copiedText(() => next++);
    expect(copied).toContain('<o:idmap v:ext="edit" data="6"/>');
    expect(copied).toContain(
      '<v:shape id="_x0000_s6145" o:spid="_x0000_s6145" style="z-index:1"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 5, 15, 9, 4</x:Anchor>',
    );
    expect(copied).toContain('<v:shape id="_x0000_s6146"');
    expect(copied).toContain('<v:shape id="_x0000_s6147"');
    expect(copied).not.toContain('_x0000_s10');
    expect(VmlDrawing.parse(copied).visible(6, 6)).toBe(true);
    // The drawing itself is untouched.
    expect(drawing.serialize()).toContain('_x0000_s1025');
  });

  it('claims as many blocks as the shapes need, and lays them out', () => {
    let shapes = '';
    for (let i = 0; i < 1024; i++) shapes += NOTE(1025 + i, i, 0);
    let next = 3;
    const { text: copied } = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1,2')}${TYPE}${shapes}</xml>`,
    ).copiedText(() => next++);
    expect(copied).toContain('data="3,4"');
    expect(copied).toContain('id="_x0000_s4095"');
    expect(copied).toContain('id="_x0000_s4097"');
    expect(copied).not.toContain('id="_x0000_s4096"');
    // Without a layout, one is put first.
    expect(
      VmlDrawing.parse(`${ROOT}${NOTE(1025, 0, 0)}</xml>`).copiedText(() => 7)
        .text,
    ).toContain(
      `${ROOT}<o:shapelayout xmlns:o="${O}" xmlns:v="${V}" v:ext="edit"><o:idmap v:ext="edit" data="7"/></o:shapelayout><v:shape id="_x0000_s7169"`,
    );
  });

  it('numbers form control shapes afresh and names the copy in them', () => {
    const control = (id: number, link: string) =>
      `<v:rect id="_x0000_s${id}" o:spid="_x0000_s${id}" type="#_x0000_t201">` +
      `<x:ClientData ObjectType="Drop"><x:FmlaLink>${link}</x:FmlaLink>` +
      '<x:FmlaRange>Data!$A$1:$A$5</x:FmlaRange><x:FmlaTxbx/>' +
      // Another namespace's element, whatever it is called, is none of its.
      '<q:FmlaLink xmlns:q="urn:q">Data!$D$1</q:FmlaLink></x:ClientData></v:rect>';
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}${NOTE(1025, 0, 0)}` +
        `${control(1026, 'Data!$C$3')}${control(1027, '$C$4')}</xml>`,
    );
    expect(drawing.checkSheetCopy()).toBeUndefined();
    expect(drawing.controlIds()).toEqual([1026, 1027]);
    const { text, shapeIds } = drawing.copiedText(
      () => 2,
      (formula) => formula.replace('Data!', "'Data (2)'!"),
    );
    expect([...shapeIds]).toEqual([
      [1026, 2050],
      [1027, 2051],
    ]);
    expect(text).toContain(
      '<v:rect id="_x0000_s2050" o:spid="_x0000_s2050" type="#_x0000_t201">',
    );
    expect(text).toContain(`<x:FmlaLink>'Data (2)'!$C$3</x:FmlaLink>`);
    expect(text).toContain(`<x:FmlaRange>'Data (2)'!$A$1:$A$5</x:FmlaRange>`);
    // A link to a cell of its own sheet, and an empty one, stay as written.
    expect(text).toContain('<x:FmlaLink>$C$4</x:FmlaLink>');
    expect(text).toContain('<x:FmlaTxbx/>');
    // A drawing with controls alone still holds something, and without a
    // rename its links stay as written.
    const alone = VmlDrawing.parse(
      `${ROOT}${control(1026, 'Data!$C$3')}</xml>`,
    );
    expect(alone.isEmpty).toBe(false);
    expect(alone.copiedText(() => 3).text).toContain(
      '<x:FmlaLink>Data!$C$3</x:FmlaLink>',
    );
  });

  it('leaves alone what it does not model, and reads text as text', () => {
    const control = (attributes: string, body = '') =>
      `${ROOT}<v:rect id="_x0000_s1025" ${attributes}>${body}` +
      '<x:ClientData ObjectType="Drop"><x:FmlaLink>$C$3</x:FmlaLink></x:ClientData></v:rect></xml>';
    // A shape id in an attribute xcelljs does not model is not rewritten:
    // the shape is one it cannot copy.
    expect(
      VmlDrawing.parse(control('c:marker="_x0000_s1025"')).checkSheetCopy(),
    ).toMatch(/shapes xcelljs does not model/);
    // Text that reads like a shape id is text.
    const labelled = VmlDrawing.parse(
      control('', '<v:textbox><div>ID: _x0000_s1025</div></v:textbox>'),
    );
    expect(labelled.checkSheetCopy()).toBeUndefined();
    const { text, shapeIds } = labelled.copiedText(() => 2);
    expect([...shapeIds]).toEqual([[1025, 2049]]);
    expect(text).toContain('<v:rect id="_x0000_s2049"');
    expect(text).toContain('<div>ID: _x0000_s1025</div>');
  });

  it('refuses a control it cannot carry or rewrite', () => {
    const shape = (body: string, attributes = 'id="_x0000_s1025"') =>
      `${ROOT}<v:rect ${attributes}><x:ClientData ObjectType="Drop">${body}</x:ClientData></v:rect></xml>`;
    // A link holding markup would lose it.
    expect(() =>
      VmlDrawing.parse(
        shape('<x:FmlaLink>Data!$C$3<x:Keep/></x:FmlaLink>'),
      ).copiedText(
        () => 2,
        (formula) => formula.replace('Data!', "'Data (2)'!"),
      ),
    ).toThrow(/holds markup/);
    // A kind xcelljs does not model, a shape without an id of its own and
    // a group holding further ids are shapes it cannot copy.
    for (const drawing of [
      shape('').replace('ObjectType="Drop"', 'ObjectType="Dialog"'),
      shape('', ''),
      shape('<v:shape id="_x0000_s1026"/>'),
      shape('', 'id="_x0000_s1025"').replace(/v:rect/g, 'v:group'),
    ])
      expect(VmlDrawing.parse(drawing).checkSheetCopy()).toMatch(
        /shapes xcelljs does not model/,
      );
  });

  it('refuses a drawing it cannot read or with other shapes', () => {
    expect(VmlDrawing.parse('<xml/>').checkSheetCopy()).toMatch(
      /cannot be read/,
    );
    // A picture in a box is a relationship of the drawing's own.
    for (const fill of [
      '<v:fill o:relid="rId1" type="frame"/>',
      '<v:fill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>',
      '<v:fill xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships" r:id="rId1"/>',
      '<v:imagedata o:relid = "rId1"/>',
    ])
      expect(
        VmlDrawing.parse(
          `${ROOT}${NOTE(1025, 0, 0).replace('<x:ClientData', `${fill}<x:ClientData`)}</xml>`,
        ).checkSheetCopy(),
      ).toMatch(/pictures in note boxes/);
    // Found by namespace, however deep; a declaration alone, or a `relid`
    // in another namespace, is no relationship.
    const box = (inner: string) =>
      VmlDrawing.parse(
        `${ROOT}${NOTE(1025, 0, 0).replace('<x:ClientData', `${inner}<x:ClientData`)}</xml>`,
      ).checkSheetCopy();
    expect(
      box(
        '<v:textbox><div><p:pic xmlns:p="urn:p" xmlns:q="http://schemas.openxmlformats.org/officeDocument/2006/relationships" q:embed="rId1"/></div></v:textbox>',
      ),
    ).toMatch(/pictures in note boxes/);
    expect(box(`<v:fill xmlns:w="${O}" w:relid="rId1"/>`)).toMatch(
      /pictures in note boxes/,
    );
    expect(
      box(
        '<v:fill xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" color2="#ffffe1"/>',
      ),
    ).toBeUndefined();
    expect(box('<v:fill xmlns:c="urn:c" c:relid="KEEP"/>')).toBeUndefined();
    expect(
      VmlDrawing.parse(
        `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${X}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${NOTE(1025, 0, 0)}</xml>`,
      ).checkSheetCopy(),
    ).toBeUndefined();
    expect(
      VmlDrawing.parse(
        `${ROOT}${NOTE(1025, 0, 0)}<v:shape id="_x0000_s1026"/></xml>`,
      ).checkSheetCopy(),
    ).toMatch(/shapes xcelljs does not model/);
    expect(
      VmlDrawing.parse(
        `${ROOT}${NOTE(1025, 0, 0)}${NOTE(1026, 0, 0)}</xml>`,
      ).checkSheetCopy(),
    ).toMatch(/several note shapes for one cell/);
  });
});

describe('form controls following a row or column edit', () => {
  const CONTROL = (anchor: string, link = '<x:FmlaLink>$C$3</x:FmlaLink>') =>
    `<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Checkbox">` +
    `${link}<x:Anchor>\n    ${anchor}\n   </x:Anchor></x:ClientData></v:shape>`;
  const drawing = (markup: string) =>
    VmlDrawing.parse(`${ROOT}${LAYOUT('1')}${markup}</xml>`);

  it('moves the anchor with the cells and the formulas with their cells', () => {
    const part = drawing(CONTROL('2, 14, 2, 10, 3, 51, 3, 13'));
    expect(part.checkShift(INSERT)).toBeUndefined();
    part.shiftControls(INSERT, (f) => (f === '$C$3' ? '$C$4' : f), true);
    const out = part.serialize();
    expect(out).toContain('<x:Anchor>2, 14, 3, 10, 3, 51, 4, 13</x:Anchor>');
    expect(out).toContain('<x:FmlaLink>$C$4</x:FmlaLink>');
    // On another sheet only its formulas name cells that move.
    const away = drawing(CONTROL('2, 14, 2, 10, 3, 51, 3, 13'));
    away.shiftControls(INSERT, (f) => (f === '$C$3' ? '$C$4' : f), false);
    const text = away.serialize();
    expect(text).toContain('<x:Anchor>\n    2, 14, 2, 10, 3, 51, 3, 13');
    expect(text).toContain('<x:FmlaLink>$C$4</x:FmlaLink>');
  });

  it('keeps the cells it spans, and stays where a deleted cell was', () => {
    const moved = (edit: {
      axis: 'row' | 'col';
      at: number;
      count: number;
    }) => {
      const part = drawing(CONTROL('2, 0, 4, 0, 3, 0, 6, 0'));
      part.shiftControls(edit, (formula) => formula, true);
      return /<x:Anchor>([^<]*)<\/x:Anchor>/
        .exec(part.serialize())?.[1]
        ?.trim();
    };
    // Rows 5 to 7 (counted from 0: 4 to 6): an insert inside it does not
    // grow it, and a delete taking its first row leaves it where that was.
    expect(moved({ axis: 'row', at: 6, count: 1 })).toBe(
      '2, 0, 4, 0, 3, 0, 6, 0',
    );
    expect(moved({ axis: 'row', at: 5, count: -1 })).toBe(
      '2, 0, 4, 0, 3, 0, 6, 0',
    );
    expect(moved({ axis: 'row', at: 1, count: -1 })).toBe(
      '2, 0, 3, 0, 3, 0, 5, 0',
    );
    expect(moved({ axis: 'col', at: 1, count: 1 })).toBe(
      '3, 0, 4, 0, 4, 0, 6, 0',
    );
    // Nothing moved: the text as it was written, spacing and all.
    const part = drawing(CONTROL('2, 0, 4, 0, 3, 0, 6, 0'));
    part.shiftControls({ axis: 'row', at: 9, count: 1 }, (f) => f, true);
    expect(part.serialize()).toContain(
      '<x:Anchor>\n    2, 0, 4, 0, 3, 0, 6, 0',
    );
  });

  it('says what it cannot move', () => {
    // An anchor it cannot read, one holding markup, and one an insert
    // would push off the sheet.
    expect(drawing(CONTROL('2, 0, 4, 0, 3, 0')).checkShift(INSERT)).toMatch(
      /no anchor xcelljs can read/,
    );
    expect(
      drawing(CONTROL('2, 0, 4, 0, 3, 0, <b/>6, 0')).checkShift(INSERT),
    ).toMatch(/holds markup that moving it would lose/);
    expect(
      drawing(CONTROL('2, 0, 1048574, 0, 3, 0, 1048575, 0')).checkShift({
        axis: 'row',
        at: 1,
        count: 3,
      }),
    ).toMatch(/push the form control 1025 .* off the sheet/);
  });
});

describe('note boxes', () => {
  const BOXED = (extra: string, shape = '', textbox = '<v:textbox/>') =>
    `${ROOT}${LAYOUT('1')}${TYPE}<v:shape id="_x0000_s1025" style="visibility:hidden"${shape}>${textbox}` +
    `<x:ClientData ObjectType="Note">${extra}<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`;

  it('reads what the shape says, with the two WithCells flags reversed', () => {
    const drawing = VmlDrawing.parse(
      BOXED(
        '<x:MoveWithCells/><x:Locked>False</x:Locked><x:LockText/>',
        ' o:insetmode="custom"',
        '<v:textbox inset="1.3mm,.5mm,1.3mm,.5mm"/>',
      ),
    );
    expect(drawing.box(1, 1)).toEqual({
      // Written, so the box does *not* move with its cells.
      movesWithCells: false,
      sizesWithCells: true,
      inset: '1.3mm,.5mm,1.3mm,.5mm',
      insetMode: 'custom',
      locked: false,
      lockText: true,
    });
    expect(drawing.box(9, 9)).toBeUndefined();
    // A flag written `False` still says the box moves with its cells.
    expect(
      VmlDrawing.parse(BOXED('<x:MoveWithCells>False</x:MoveWithCells>')).box(
        1,
        1,
      )?.movesWithCells,
    ).toBe(true);
  });

  it('writes the inset mode and the visibility in one tag', () => {
    const drawing = VmlDrawing.parse(BOXED('', ' o:insetmode="auto"'));
    drawing.set(
      1,
      1,
      true,
      { ...drawing.box(1, 1)!, insetMode: 'custom' },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).toContain(
      '<v:shape id="_x0000_s1025" style="visibility:visible" o:insetmode="custom">',
    );
    expect(xml).toContain('<x:Column>0</x:Column><x:Visible/>');
  });

  it('inserts the flags Excel writes, in Excel’s order', () => {
    const drawing = VmlDrawing.parse(BOXED(''));
    drawing.set(
      1,
      1,
      false,
      {
        movesWithCells: false,
        sizesWithCells: false,
        inset: '2mm',
        insetMode: undefined,
        locked: true,
        lockText: false,
      },
      noBlocks,
    );
    expect(drawing.serialize()).toContain(
      '<v:textbox inset="2mm"/><x:ClientData ObjectType="Note">' +
        '<x:MoveWithCells/><x:SizeWithCells/><x:Locked/>' +
        '<x:LockText>False</x:LockText><x:Row>0</x:Row>',
    );
  });

  it('takes a flag away and rewrites one that stays', () => {
    const drawing = VmlDrawing.parse(
      BOXED('<x:MoveWithCells/><x:SizeWithCells/><x:Locked>False</x:Locked>'),
    );
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, movesWithCells: true, locked: true },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).toContain(
      '<x:ClientData ObjectType="Note"><x:SizeWithCells/><x:Locked>True</x:Locked>',
    );
    expect(xml).not.toContain('MoveWithCells');
  });

  it('puts a new flag before the first child that outranks it', () => {
    // `<x:Whatever>` is none of Excel's: it counts as the `<x:Row>` after
    // it, so the new `<x:Locked>` lands in front of both.
    const drawing = VmlDrawing.parse(
      BOXED('<x:Anchor>1</x:Anchor><x:Whatever/>'),
    );
    drawing.set(1, 1, false, { ...drawing.box(1, 1)!, locked: true }, noBlocks);
    expect(drawing.serialize()).toContain(
      '<x:Anchor>1</x:Anchor><x:Locked/><x:Whatever/><x:Row>',
    );
  });

  it('leaves a box put back as the file wrote it alone', () => {
    const text = BOXED('<x:Locked>False</x:Locked>', ' o:insetmode="auto"');
    const drawing = VmlDrawing.parse(text);
    drawing.set(1, 1, false, drawing.box(1, 1)!, noBlocks);
    expect(drawing.isModified).toBe(false);
    expect(drawing.serialize()).toBe(text);
  });

  it('refuses a box the shape cannot be given', () => {
    const plain = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}<v:shape id="_x0000_s1025">` +
        `<x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`,
    );
    expect(() =>
      plain.set(1, 1, false, { ...plain.box(1, 1)!, inset: '2mm' }, noBlocks),
    ).toThrow(/A1 has no <v:textbox>/);
    const unbound = VmlDrawing.parse(
      `<xml xmlns="${V}" xmlns:x="${X}"><shape id="_x0000_s1025">` +
        `<x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></shape></xml>`,
    );
    expect(() =>
      unbound.set(
        1,
        1,
        false,
        { ...unbound.box(1, 1)!, insetMode: 'custom' },
        noBlocks,
      ),
    ).toThrow(/A1 binds no prefix for Office/);
  });

  it('writes a new shape with the box it is given', () => {
    const drawing = VmlDrawing.parse(`${ROOT}${LAYOUT('1')}${TYPE}</xml>`);
    drawing.set(
      1,
      1,
      false,
      {
        movesWithCells: true,
        sizesWithCells: true,
        inset: '2mm,2mm,2mm,2mm',
        insetMode: undefined,
        locked: true,
        lockText: false,
      },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).toContain('fillcolor="#ffffe1">');
    expect(xml).toContain(
      '<v:textbox style="mso-direction-alt:auto" inset="2mm,2mm,2mm,2mm">',
    );
    expect(xml).toContain(
      '<x:ClientData ObjectType="Note"><x:Anchor>1, 15, 0, 2, 3, 15, 3, 16</x:Anchor>' +
        '<x:Locked/><x:AutoFill>False</x:AutoFill><x:LockText>False</x:LockText>' +
        '<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData>',
    );
  });

  it('keeps a box the note takes to another cell', () => {
    const drawing = VmlDrawing.parse(BOXED('<x:MoveWithCells/>'));
    const box = { ...drawing.box(1, 1)!, locked: true };
    drawing.set(1, 1, false, box, noBlocks);
    drawing.move({ row: 1, col: 1 }, { row: 3, col: 1 });
    drawing.settle();
    expect(drawing.box(3, 1)).toEqual(box);
    expect(drawing.serialize()).toContain('<x:Locked/><x:Row>2</x:Row>');
  });
});

describe('more note boxes', () => {
  const SHAPED = (extra: string) =>
    `${ROOT}${LAYOUT('1')}${TYPE}<v:shape id="_x0000_s1025" style="visibility:hidden"><v:textbox/>` +
    `<x:ClientData ObjectType="Note">${extra}<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`;

  it('forgets a box changed and then put back', () => {
    const text = SHAPED('<x:MoveWithCells/>');
    const drawing = VmlDrawing.parse(text);
    const was = drawing.box(1, 1)!;
    drawing.set(1, 1, false, { ...was, locked: true }, noBlocks);
    drawing.set(1, 1, false, was, noBlocks);
    expect(drawing.serialize()).toBe(text);
  });

  it('writes nothing for a box whose note is taken away', () => {
    const drawing = VmlDrawing.parse(SHAPED(''));
    drawing.set(1, 1, false, { ...drawing.box(1, 1)!, locked: true }, noBlocks);
    drawing.remove(1, 1);
    expect(drawing.serialize()).not.toContain('Locked');
  });

  it('takes the SizeWithCells flag away and writes a flag False', () => {
    const drawing = VmlDrawing.parse(
      SHAPED('<x:SizeWithCells/><x:Locked>True</x:Locked>'),
    );
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, sizesWithCells: true, locked: false },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).not.toContain('SizeWithCells');
    expect(xml).toContain('<x:Locked>False</x:Locked>');
  });

  it('refuses an inset mode where only a default namespace binds Office', () => {
    const drawing = VmlDrawing.parse(
      `<xml xmlns:v="${V}" xmlns:x="${X}"><v:shape xmlns="${O}" id="_x0000_s1025">` +
        `<x:ClientData ObjectType="Note"><x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>`,
    );
    expect(() =>
      drawing.set(
        1,
        1,
        false,
        { ...drawing.box(1, 1)!, insetMode: 'auto' },
        noBlocks,
      ),
    ).toThrow(/binds no prefix for Office/);
  });
});

describe('a flag written as one tag', () => {
  it('is rewritten whole, since it has no text to change', () => {
    const drawing = VmlDrawing.parse(
      `${ROOT}${LAYOUT('1')}${TYPE}<v:shape id="_x0000_s1025" style="visibility:hidden">` +
        '<x:ClientData ObjectType="Note"><x:Locked/><x:LockText/>' +
        '<x:Row>0</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>',
    );
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, locked: false, lockText: false },
      noBlocks,
    );
    expect(drawing.serialize()).toContain(
      '<x:Locked>False</x:Locked><x:LockText>False</x:LockText><x:Row>',
    );
  });
});

describe('a box written into a shape as the shape is written', () => {
  const SHAPED = (shape: string, data = '') =>
    `${ROOT}${LAYOUT('1')}${TYPE}<v:shape id="_x0000_s1025" style="visibility:hidden"${shape}>` +
    `<x:ClientData ObjectType="Note">${data}<x:Row>0</x:Row><x:Column>0</x:Column>` +
    '</x:ClientData></v:shape></xml>';

  it('changes the insetmode the shape already spells, whatever its prefix', () => {
    const drawing = VmlDrawing.parse(
      SHAPED(` xmlns:office="${O}" office:insetmode="auto"`),
    );
    expect(drawing.box(1, 1)?.insetMode).toBe('auto');
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, insetMode: 'custom' },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).toContain('office:insetmode="custom"');
    // One attribute, not a second in the same namespace, which no
    // parser would take.
    expect(xml.match(/insetmode=/g)).toHaveLength(1);
    expect(VmlDrawing.parse(xml).box(1, 1)?.insetMode).toBe('custom');
  });

  it('writes a new insetmode with the prefix the shape has for Office', () => {
    const drawing = VmlDrawing.parse(SHAPED(''));
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, insetMode: 'custom' },
      noBlocks,
    );
    expect(drawing.serialize()).toContain('o:insetmode="custom"');
  });

  it('keeps what a one-tag flag declares for itself', () => {
    const drawing = VmlDrawing.parse(
      SHAPED('', `<flag:Locked xmlns:flag="${X}"/>`),
    );
    expect(drawing.box(1, 1)?.locked).toBe(true);
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, locked: false },
      noBlocks,
    );
    const xml = drawing.serialize();
    expect(xml).toContain(`<flag:Locked xmlns:flag="${X}">False</flag:Locked>`);
    expect(VmlDrawing.parse(xml).box(1, 1)?.locked).toBe(false);
  });

  /** The flag `said` leaves behind, once its box is told `locked: false`. */
  const unlocked = (said: string): string => {
    const drawing = VmlDrawing.parse(SHAPED('', said));
    drawing.set(
      1,
      1,
      false,
      { ...drawing.box(1, 1)!, locked: false },
      noBlocks,
    );
    return drawing.serialize();
  };

  it('keeps the comments a flag holds where they stand', () => {
    // The value goes where the value was, so a file keeps reading the
    // way it was written: Excel 16.115.2 reads the note back as
    // unlocked either way (measured 2026-12-05).
    expect(
      unlocked('<x:Locked><!--keep-before-->True<!--keep-after--></x:Locked>'),
    ).toContain(
      '<x:Locked><!--keep-before-->False<!--keep-after--></x:Locked>',
    );
  });

  it('speaks first for a flag that says nothing yet', () => {
    expect(unlocked('<x:Locked><!--only-this--></x:Locked>')).toContain(
      '<x:Locked>False<!--only-this--></x:Locked>',
    );
  });

  it('leaves a flag saying the one thing, not two', () => {
    // Two runs of text around a comment are one value in XML, so the
    // one that is left over goes when the value is rewritten.
    expect(unlocked('<x:Locked>True<!--between-->rue</x:Locked>')).toContain(
      '<x:Locked>False<!--between--></x:Locked>',
    );
  });
});
