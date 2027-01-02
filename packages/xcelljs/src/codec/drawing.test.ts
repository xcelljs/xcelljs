import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { assertNamespacesBound } from '../testing/namespaces';
import {
  type ChartSource,
  DRAWING_RELATIONSHIP,
  type DrawingContext,
  type DrawingSource,
  IMAGE_RELATIONSHIP,
  SheetDrawing,
  moveAnchor,
} from './drawing';
import {
  NS_MAIN,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
  Spelling,
} from './namespace';
import { RelationshipIds } from './relationship-ids';

const XDR =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = NS_RELATIONSHIPS;
const ASVG = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
const NS = Spelling.DEFAULT;
const ELEMENT = '<drawing r:id="rId1"/>';
const PNG = { data: new Uint8Array([1, 2, 3]), type: 'png' as const };

const point = (
  tag: string,
  col: number | string,
  row: number | string,
  off = 0,
) =>
  `<xdr:${tag}><xdr:col>${col}</xdr:col><xdr:colOff>${off}</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>${off}</xdr:rowOff></xdr:${tag}>`;
const pic = (id: number | string, embed = 'rId1', name = `Picture ${id}`) =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="${name}" descr="alt &amp; text"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
  `<xdr:blipFill><a:blip xmlns:r="${R}" r:embed="${embed}"/></xdr:blipFill><xdr:spPr/></xdr:pic>`;
const twoCell = (body: string, editAs = ' editAs="oneCell"') =>
  `<xdr:twoCellAnchor${editAs}>${point('from', 5, 19)}${point('to', 6, 21, 9525)}${body}<xdr:clientData/></xdr:twoCellAnchor>`;
const ROOT = (body: string, attributes = `xmlns:xdr="${XDR}" xmlns:a="${A}"`) =>
  `<?xml version="1.0"?><xdr:wsDr ${attributes}>${body}</xdr:wsDr>`;

function source(
  text: string,
  targets: Record<string, string> = { rId1: '/xl/media/image1.png' },
): DrawingSource {
  // A target outside the package (`file:…`) is an external relationship,
  // which resolves to no part.
  const outside = (target: string) => !target.startsWith('/');
  return {
    relationshipId: 'rId1',
    partName: '/xl/drawings/drawing1.xml',
    text,
    relationships: Object.entries(targets).map(([id, target]) => ({
      id,
      type: IMAGE_RELATIONSHIP,
      ...(outside(target)
        ? { target, targetMode: 'External' }
        : { target: `..${target.slice(3)}` }),
    })),
    targets: new Map(
      Object.entries(targets).filter(([, target]) => !outside(target)),
    ),
  };
}

function context(): DrawingContext {
  let n = 0;
  return {
    newPart: (kind, extension) => {
      n++;
      const partName =
        kind === 'drawing'
          ? `/xl/drawings/drawing${n}.xml`
          : `/xl/media/image${n}.${extension}`;
      return { partName, target: `..${partName.slice(3)}` };
    },
  };
}

const sheetIds = () => new RelationshipIds(['rId1']);

/** An `<a:xfrm>`, with a child space (`chOff`/`chExt`) when one is given. */
const xfrm = (
  off: readonly [number, number],
  ext: readonly [number, number],
  child?: readonly [number, number, number, number],
  attributes = '',
) =>
  `<a:xfrm${attributes}><a:off x="${off[0]}" y="${off[1]}"/><a:ext cx="${ext[0]}" cy="${ext[1]}"/>` +
  (child
    ? `<a:chOff x="${child[0]}" y="${child[1]}"/><a:chExt cx="${child[2]}" cy="${child[3]}"/>`
    : '') +
  `</a:xfrm>`;

/** A picture placed in its group's child space. */
const placedPic = (id: number, body: string, embed = 'rId1') =>
  `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id}" name="Picture ${id}" descr="alt &amp; text"/><xdr:cNvPicPr/></xdr:nvPicPr>` +
  `<xdr:blipFill><a:blip xmlns:r="${R}" r:embed="${embed}"/></xdr:blipFill>` +
  `<xdr:spPr>${body}</xdr:spPr></xdr:pic>`;

const grpSp = (id: number, transform: string, body: string) =>
  `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="G${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr>` +
  `<xdr:grpSpPr>${transform}</xdr:grpSpPr>${body}</xdr:grpSp>`;

/** The anchor the groups below hang on, as `twoCell` writes it. */
const GROUP_BOX = {
  kind: 'twoCell',
  from: { col: 6, row: 20, colOff: 0, rowOff: 0 },
  to: { col: 7, row: 22, colOff: 9525, rowOff: 9525 },
  editAs: 'oneCell',
};

describe('reading drawings', () => {
  it('lists the pictures in a group, in the group’s own box', () => {
    // Excel draws a group in the box its anchor marks out — a group whose
    // `ext` said 200 x 100 pt was drawn 212 x 200, the size of its anchor's
    // cells (16.115, 2026-11-25) — and maps its children into that box
    // through `chOff`/`chExt`. So a child's place is a fraction of the box.
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            twoCell(
              grpSp(
                2,
                xfrm([0, 0], [500, 500], [0, 0, 1000, 1000]),
                placedPic(3, xfrm([250, 250], [250, 250])) +
                  // A group inside the group: the places compose.
                  grpSp(
                    4,
                    xfrm([500, 0], [500, 500], [0, 0, 100, 100]),
                    placedPic(5, xfrm([50, 0], [50, 100])),
                  ),
              ),
            ),
          ),
        ),
      ],
      sheetIds(),
    );
    expect(drawing.list()).toEqual([
      {
        id: 3,
        name: 'Picture 3',
        description: 'alt & text',
        anchor: {
          kind: 'group',
          group: GROUP_BOX,
          box: { x: 0.25, y: 0.25, cx: 0.25, cy: 0.25 },
        },
        partName: '/xl/media/image1.png',
        link: undefined,
      },
      {
        id: 5,
        name: 'Picture 5',
        description: 'alt & text',
        anchor: {
          kind: 'group',
          group: GROUP_BOX,
          box: { x: 0.75, y: 0, cx: 0.25, cy: 0.5 },
        },
        partName: '/xl/media/image1.png',
        link: undefined,
      },
    ]);
    // Its bytes are the part's, as any other picture's are, and finding
    // them is a lookup rather than a walk through the group.
    expect(drawing.image(5)).toBe('/xl/media/image1.png');
    // Taking one out would mean rewriting the group around the rest.
    expect(() => drawing.remove(5)).toThrow(/inside a group/);
    expect(drawing.remove(99)).toBe(false);
    expect(drawing.isModified).toBe(false);
  });

  it('lists a group\u2019s pictures with no box where it does not place them', () => {
    const groups = [
      // No transform at all, and one without a child space.
      grpSp(2, '', placedPic(3, xfrm([0, 0], [1, 1]))),
      grpSp(4, xfrm([0, 0], [10, 10]), placedPic(5, xfrm([0, 0], [1, 1]))),
      // A child space of no width, which nothing can be a fraction of.
      grpSp(
        6,
        xfrm([0, 0], [10, 10], [0, 0, 0, 10]),
        placedPic(7, xfrm([0, 0], [1, 1])),
      ),
      // A turn and a mirror move the children; xcelljs does not follow.
      grpSp(
        8,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10], ' rot="5400000"'),
        placedPic(9, xfrm([0, 0], [1, 1])),
      ),
      grpSp(
        10,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10], ' flipH="1"'),
        placedPic(11, xfrm([0, 0], [1, 1])),
      ),
      grpSp(
        12,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10], ' flipV="true"'),
        placedPic(13, xfrm([0, 0], [1, 1])),
      ),

      // A child that says nothing about its own place.
      grpSp(14, xfrm([0, 0], [10, 10], [0, 0, 10, 10]), placedPic(15, '')),
      // A child with a place of no size at all.
      grpSp(
        19,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
        placedPic(20, `<a:xfrm><a:off x="0" y="0"/></a:xfrm>`),
      ),
      // A child whose place has a side that is no number.
      grpSp(
        25,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
        placedPic(26, `<a:xfrm><a:off x="0" y="0"/><a:ext/></a:xfrm>`),
      ),
      // A child that is placed but holds no image.
      grpSp(
        21,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="22" name="P"/></xdr:nvPicPr>` +
          `<xdr:spPr>${xfrm([0, 0], [1, 1])}</xdr:spPr></xdr:pic>`,
      ),
      // A group that does not even name itself.
      `<xdr:grpSp><xdr:grpSpPr>${xfrm([0, 0], [10, 10])}</xdr:grpSpPr>${placedPic(18, xfrm([0, 0], [1, 1]))}</xdr:grpSp>`,
      // An anchor holds one shape: a picture of its own leaves no group.
      pic(27) +
        grpSp(
          28,
          xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
          placedPic(29, xfrm([0, 0], [1, 1])),
        ),
      // A child space whose numbers do not read.
      grpSp(
        16,
        xfrm([0, 0], [10, 10], [0, 0, 10, Number.NaN]),
        placedPic(17, xfrm([0, 0], [1, 1])),
      ),
    ];
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            groups.map((g) => twoCell(g)).join('') +
              // An anchor whose own place does not read carries no fractions.
              `<xdr:twoCellAnchor>${point('from', 5, 19)}${grpSp(
                23,
                xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
                placedPic(24, xfrm([0, 0], [1, 1])),
              )}<xdr:clientData/></xdr:twoCellAnchor>`,
          ),
        ),
      ],
      sheetIds(),
    );
    const listed = drawing.list();
    expect(listed.map((p) => p.id)).toEqual([
      3, 5, 7, 9, 11, 13, 15, 20, 26, 18, 27, 17,
    ]);
    // Every one of them is on the sheet and says which group it hangs
    // in; only where it sits inside that group is left unsaid.
    for (const picture of listed)
      if (picture.anchor.kind === 'group')
        expect(picture.anchor.box).toBeUndefined();
    // What is still left out: a child holding no image (22), a group
    // under an anchor whose own place does not read (24), and a group
    // beside a picture of the anchor's own (29) — an anchor holds one
    // shape.
    expect(listed.map((p) => p.id)).not.toContain(22);
    expect(listed.map((p) => p.id)).not.toContain(24);
    expect(listed.map((p) => p.id)).not.toContain(29);
  });

  it('reads on past a padded flag, where Excel will not open at all', () => {
    // Excel 16.115 would not open a workbook whose group carried
    // `flipH=" true "` or `flipV=" 1 "`, where the same file writing
    // `flipH="true"` or `flipV="1"` opened and mirrored the picture
    // (2026-11-25). So there is no Excel behaviour to match here: xcelljs
    // reads on rather than losing a file over one attribute, and takes the
    // padded value for no flag, as a sheet's own reader does with one.
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            twoCell(
              grpSp(
                2,
                xfrm([0, 0], [10, 10], [0, 0, 10, 10], ' flipH=" true "'),
                placedPic(3, xfrm([5, 0], [5, 10])),
              ),
            ) +
              twoCell(
                grpSp(
                  4,
                  xfrm([0, 0], [10, 10], [0, 0, 10, 10], ' flipV=" 1 "'),
                  placedPic(5, xfrm([5, 0], [5, 10])),
                ),
              ),
          ),
        ),
      ],
      sheetIds(),
    );
    expect(drawing.list().map((p) => [p.id, p.anchor])).toEqual([
      [
        3,
        {
          kind: 'group',
          group: GROUP_BOX,
          box: { x: 0.5, y: 0, cx: 0.5, cy: 1 },
        },
      ],
      [
        5,
        {
          kind: 'group',
          group: GROUP_BOX,
          box: { x: 0.5, y: 0, cx: 0.5, cy: 1 },
        },
      ],
    ]);
  });

  it('counts a group’s children against repeated shape ids', () => {
    // A copy whose ids were not renumbered names no picture of its own.
    const body =
      twoCell(
        grpSp(
          2,
          xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
          placedPic(3, xfrm([0, 0], [5, 5])) +
            placedPic(3, xfrm([5, 5], [5, 5])),
        ),
      ) + twoCell(pic(3));
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [source(ROOT(body))],
      sheetIds(),
    );
    expect(drawing.list().map((p) => [p.id, p.anchor.kind])).toEqual([
      [3, 'group'],
    ]);
  });

  it('lists pictures and keeps everything else', () => {
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            twoCell(pic(2)) +
              `<xdr:oneCellAnchor>${point('from', '&#49;', 0, 952.5)}<xdr:ext cx="9525" cy="19050"/>${pic(3, 'rId9')}<xdr:clientData/></xdr:oneCellAnchor>` +
              `<xdr:absoluteAnchor><xdr:pos x="0" y="95250"/><xdr:ext cx="1" cy="2"/>${pic(4)}<xdr:clientData/></xdr:absoluteAnchor>` +
              // Not a picture: a chart. The group below holds one all
              // the same, though it places it by nothing.
              twoCell(
                `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="5" name="Chart"/></xdr:nvGraphicFramePr></xdr:graphicFrame>`,
                '',
              ) +
              twoCell(
                `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="6" name="G"/></xdr:nvGrpSpPr>${pic(40)}</xdr:grpSp>`,
              ) +
              twoCell(
                `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="7" name="L"/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${R}" r:link="rId2"/></xdr:blipFill></xdr:pic>`,
              ) +
              `<mc:AlternateContent xmlns:mc="urn:mc"/>`,
          ),
          { rId1: '/xl/media/image1.png', rId2: 'file:///pictures/away.png' },
        ),
      ],
      sheetIds(),
    );
    expect(drawing.list()).toEqual([
      {
        id: 2,
        name: 'Picture 2',
        description: 'alt & text',
        anchor: {
          kind: 'twoCell',
          from: { col: 6, row: 20, colOff: 0, rowOff: 0 },
          to: { col: 7, row: 22, colOff: 9525, rowOff: 9525 },
          editAs: 'oneCell',
        },
        partName: '/xl/media/image1.png',
        link: undefined,
      },
      {
        id: 3,
        name: 'Picture 3',
        description: 'alt & text',
        anchor: {
          kind: 'oneCell',
          from: { col: 2, row: 1, colOff: 952.5, rowOff: 952.5 },
          cx: 9525,
          cy: 19050,
        },
        // Its relationship leads nowhere.
        partName: undefined,
        link: undefined,
      },
      {
        id: 4,
        name: 'Picture 4',
        description: 'alt & text',
        anchor: { kind: 'absolute', x: 0, y: 95250, cx: 1, cy: 2 },
        partName: '/xl/media/image1.png',
        link: undefined,
      },
      {
        // In a group that places nothing: on the sheet all the same,
        // hanging where its group hangs, with no box inside it.
        id: 40,
        name: 'Picture 40',
        description: 'alt & text',
        anchor: {
          kind: 'group',
          group: {
            kind: 'twoCell',
            from: { col: 6, row: 20, colOff: 0, rowOff: 0 },
            to: { col: 7, row: 22, colOff: 9525, rowOff: 9525 },
            editAs: 'oneCell',
          },
          box: undefined,
        },
        partName: '/xl/media/image1.png',
        link: undefined,
      },
      {
        id: 7,
        name: 'L',
        description: undefined,
        anchor: {
          kind: 'twoCell',
          from: { col: 6, row: 20, colOff: 0, rowOff: 0 },
          to: { col: 7, row: 22, colOff: 9525, rowOff: 9525 },
          editAs: 'oneCell',
        },
        // Linked to a picture outside the file: no part, no bytes.
        partName: undefined,
        link: 'file:///pictures/away.png',
      },
    ]);
    expect(drawing.image(7)).toBeUndefined();
    expect(drawing.image(2)).toBe('/xl/media/image1.png');
    expect(drawing.image(99)).toBeUndefined();
    expect(drawing.isModified).toBe(false);
    // Shape ids are counted at every depth: the next one follows 40.
    const id = drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { col: 1, row: 1, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      undefined,
      undefined,
      context(),
    );
    expect(id).toBe(41);
    // A picture whose image is missing leaves no orphan.
    drawing.remove(3);
    expect(drawing.partChanges().orphans).toEqual([]);
  });

  it('finds elements by namespace, whatever the prefixes', () => {
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          `<s:wsDr xmlns:s="${XDR}"><oneCellAnchor xmlns="${XDR}"><from><col>0</col><row>0</row></from><ext cx="1" cy="1"/>` +
            `<pic><nvPicPr><cNvPr id="2" name="P"/></nvPicPr><blipFill><d:blip xmlns:d="${A}" xmlns:q="${R}" q:embed="rId1"/></blipFill></pic></oneCellAnchor></s:wsDr>`,
        ),
      ],
      sheetIds(),
    );
    expect(
      drawing.list().map((p) => [p.id, p.anchor.kind, p.description]),
    ).toEqual([[2, 'oneCell', undefined]]);
  });

  it('keeps anchors it cannot read as pictures', () => {
    const anchors = [
      // No shape id, a shape id that is no number, no image.
      twoCell(
        `<xdr:pic><xdr:nvPicPr/><xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId1"/></xdr:blipFill></xdr:pic>`,
      ),
      twoCell(pic('x')),
      twoCell(
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="N"/></xdr:nvPicPr><xdr:blipFill/></xdr:pic>`,
      ),
      // Broken positions and sizes.
      `<xdr:twoCellAnchor>${point('from', 1, 1)}${pic(4)}</xdr:twoCellAnchor>`,
      `<xdr:twoCellAnchor>${point('from', -1, 1)}${point('to', 1, 1)}${pic(5)}</xdr:twoCellAnchor>`,
      `<xdr:twoCellAnchor>${point('from', 1, 1)}<xdr:to><xdr:col>1</xdr:col><xdr:row/></xdr:to>${pic(6)}</xdr:twoCellAnchor>`,
      `<xdr:twoCellAnchor>${point('from', 1, 1).replace('<xdr:colOff>0', '<xdr:colOff>x')}${point('to', 1, 1)}${pic(7)}</xdr:twoCellAnchor>`,
      `<xdr:oneCellAnchor>${point('from', 1, 1)}<xdr:ext cx="a" cy="1"/>${pic(8)}</xdr:oneCellAnchor>`,
      `<xdr:oneCellAnchor>${point('from', 1, 1)}${pic(9)}</xdr:oneCellAnchor>`,
      `<xdr:absoluteAnchor><xdr:pos x="1"/><xdr:ext cx="1" cy="1"/>${pic(10)}</xdr:absoluteAnchor>`,
      `<xdr:absoluteAnchor><xdr:ext cx="1" cy="1"/>${pic(11)}</xdr:absoluteAnchor>`,
      // An embed in another namespace is none.
      twoCell(
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="13" name="Z"/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:z="urn:z" z:embed="rId1"/></xdr:blipFill></xdr:pic>`,
      ),
      // Offsets may be left out.
      `<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:row>0</xdr:row><z:x xmlns:z="urn:z"/></xdr:from><xdr:from/><xdr:ext cx="1" cy="1"/>${pic(12)}</xdr:oneCellAnchor>`,
    ];
    const text = ROOT(anchors.join(''));
    const drawing = new SheetDrawing(ELEMENT, NS, [source(text)], sheetIds());
    expect(drawing.list().map((p) => p.id)).toEqual([12]);
    expect(drawing.partNames()).toEqual(['/xl/drawings/drawing1.xml']);
    // A Strict relationship and a missing name are read too.
    const strict = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            twoCell(
              `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2"/></xdr:nvPicPr><xdr:blipFill><a:blip xmlns:r="${NS_RELATIONSHIPS_STRICT}" r:embed="rId1"/></xdr:blipFill></xdr:pic>`,
            ),
          ),
        ),
      ],
      sheetIds(),
    );
    expect(strict.list().map((p) => [p.id, p.name])).toEqual([[2, '']]);
  });
});

describe('adding pictures', () => {
  const at = { col: 2, row: 3, colOff: 9525, rowOff: 0 };

  it('creates the drawing, its relationship and <drawing>', () => {
    const drawing = new SheetDrawing(undefined, NS, [], sheetIds());
    expect(drawing.list()).toEqual([]);
    expect(drawing.drawingElement()).toBeUndefined();
    const ctx = context();
    const first = drawing.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 95250, cy: 47625.4 },
      'Logo',
      'A <logo>',
      ctx,
    );
    const second = drawing.add(
      { data: new Uint8Array([9]), type: 'jpeg' },
      {
        kind: 'twoCell',
        from: at,
        to: { col: 4, row: 6, colOff: 0, rowOff: 0 },
      },
      undefined,
      undefined,
      ctx,
    );
    expect([first, second]).toEqual([2, 3]);
    expect(drawing.image(first)).toBe(PNG.data);
    expect(drawing.list()[1]).toEqual({
      id: 3,
      name: 'Picture 3',
      description: undefined,
      anchor: {
        kind: 'twoCell',
        from: at,
        to: { col: 4, row: 6, colOff: 0, rowOff: 0 },
        editAs: undefined,
      },
      partName: '/xl/media/image3.jpeg',
    });
    expect(drawing.relationshipChanges()).toEqual({
      added: [
        {
          id: 'rId2',
          type: DRAWING_RELATIONSHIP,
          target: '../drawings/drawing1.xml',
        },
      ],
      removed: new Set(),
    });
    expect(drawing.drawingElement()).toBe('<drawing r:id="rId2"/>');
    expect(drawing.partNames()).toEqual([
      '/xl/drawings/drawing1.xml',
      '/xl/media/image2.png',
      '/xl/media/image3.jpeg',
    ]);
    const changes = drawing.partChanges();
    expect(changes.images.map(([name, , type]) => [name, type])).toEqual([
      ['/xl/media/image2.png', 'image/png'],
      ['/xl/media/image3.jpeg', 'image/jpeg'],
    ]);
    expect(changes.drawing!.relationships).toEqual([
      { id: 'rId1', type: IMAGE_RELATIONSHIP, target: '../media/image2.png' },
      { id: 'rId2', type: IMAGE_RELATIONSHIP, target: '../media/image3.jpeg' },
    ]);
    const xml = changes.drawing!.text;
    assertNamespacesBound(xml);
    expect(xml).toContain(
      '<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
        '<xdr:ext cx="95250" cy="47625"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo" descr="A &lt;logo&gt;"/>' +
        '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
        '<xdr:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
        '<xdr:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>',
    );
    expect(xml).toContain(
      '<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>9525</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
        '<xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:pic>',
    );
    expect(drawing.isModified).toBe(true);
  });

  it('adds to a drawing with charts, declaring what its root does not bind', () => {
    const text = ROOT(
      twoCell('<xdr:graphicFrame/>', ''),
      `xmlns:xdr="${XDR}" xmlns:r="urn:taken" xmlns:a="${A}"`,
    );
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [source(text, { rId1: '/xl/charts/chart1.xml' })],
      sheetIds(),
    );
    drawing.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      undefined,
      undefined,
      context(),
    );
    const { drawing: part } = drawing.partChanges();
    assertNamespacesBound(part!.text);
    expect(part!.text).toContain(
      // The root's r is another namespace: the anchor binds it again.
      `${twoCell('<xdr:graphicFrame/>', '')}<xdr:oneCellAnchor xmlns:r="${R}">`,
    );
    expect(part!.text).toContain('<xdr:cNvPr id="2" name="Picture 2"/>');
    expect(part!.text).toContain('<a:blip r:embed="rId2"/>');
    // No new sheet relationship or <drawing>.
    expect(drawing.relationshipChanges().added).toEqual([]);
    expect(drawing.drawingElement()).toBeUndefined();
    // Default namespaces and other prefixes are used as bound.
    // So is one that is empty, and one written as a single tag, which is what
    // Google Sheets gives every sheet.
    for (const end of ['></wsDr>', '/>', ' />\n']) {
      const open = new SheetDrawing(
        ELEMENT,
        NS,
        [source(`<wsDr xmlns="${XDR}" xmlns:d="${A}" xmlns:q="${R}"${end}`)],
        sheetIds(),
      );
      open.add(
        PNG,
        { kind: 'oneCell', from: at, cx: 1, cy: 1 },
        undefined,
        undefined,
        context(),
      );
      const { text: made } = open.partChanges().drawing!;
      assertNamespacesBound(made);
      expect(made).toContain('<oneCellAnchor><from><col>1</col>');
      expect(made).toContain('<d:blip q:embed="rId2"/>');
    }
    const other = new SheetDrawing(
      ELEMENT,
      NS,
      [source(`<other xmlns="${XDR}"/>`)],
      sheetIds(),
    );
    expect(() =>
      other.add(
        PNG,
        { kind: 'oneCell', from: at, cx: 1, cy: 1 },
        undefined,
        undefined,
        context(),
      ),
    ).toThrow(/drawing is missing or cannot be read/);
  });

  it('declares DrawingML under a free name, or uses it as the default', () => {
    const taken = new SheetDrawing(
      ELEMENT,
      NS,
      [source(ROOT(twoCell(pic(2)), `xmlns:xdr="${XDR}" xmlns:a="${R}"`))],
      sheetIds(),
    );
    taken.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      undefined,
      undefined,
      context(),
    );
    const xml = taken.partChanges().drawing!.text;
    assertNamespacesBound(xml);
    // The root's a is the relationships namespace: DrawingML gets a2.
    expect(xml).toContain(`<xdr:oneCellAnchor xmlns:a2="${A}">`);
    expect(xml).toContain('<a2:blip a:embed="rId2"/>');
    const plain = new SheetDrawing(
      ELEMENT,
      NS,
      [source(ROOT('', `xmlns:xdr="${XDR}" xmlns="${A}" xmlns:r="${R}"`))],
      sheetIds(),
    );
    plain.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      undefined,
      undefined,
      context(),
    );
    expect(plain.partChanges().drawing!.text).toContain(
      '<xdr:blipFill><blip r:embed="rId2"/><stretch><fillRect/></stretch>',
    );
  });

  it('writes <drawing> with the bindings in effect', () => {
    const ns = new Spelling('x', false, undefined, new Map([['x', NS_MAIN]]));
    const drawing = new SheetDrawing(undefined, ns, [], new RelationshipIds());
    drawing.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      undefined,
      undefined,
      context(),
    );
    expect(drawing.drawingElement()).toBe(
      `<x:drawing xmlns:r="${R}" r:id="rId1"/>`,
    );
  });
});

describe('removing pictures', () => {
  it('drops relationships nothing else uses, and reports orphaned images', () => {
    const text = ROOT(
      twoCell(pic(2)) +
        twoCell(pic(3)) +
        twoCell(pic(4, 'rId2')) +
        twoCell(`<xdr:graphicFrame xmlns:r="${R}" r:id="rId3"/>`, ''),
    );
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(text, {
          rId1: '/xl/media/image1.png',
          rId2: '/xl/media/image2.png',
          rId3: '/xl/charts/chart1.xml',
        }),
      ],
      sheetIds(),
    );
    expect(drawing.remove(99)).toBe(false);
    expect(drawing.remove(2)).toBe(true);
    // rId1 is still used by picture 3.
    let changes = drawing.partChanges();
    expect(changes.drawing!.relationships.map((r) => r.id)).toEqual([
      'rId1',
      'rId2',
      'rId3',
    ]);
    expect(changes.drawing!.text).toBe(
      ROOT(
        twoCell(pic(3)) +
          twoCell(pic(4, 'rId2')) +
          twoCell(`<xdr:graphicFrame xmlns:r="${R}" r:id="rId3"/>`, ''),
      ),
    );
    drawing.remove(3);
    drawing.remove(4);
    expect(drawing.remove(5)).toBe(false); // the chart is no picture
    changes = drawing.partChanges();
    expect(changes.drawing!.relationships.map((r) => r.id)).toEqual(['rId3']);
    expect(changes.orphans).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.png',
    ]);
    // The chart keeps the drawing.
    expect(changes.removed).toEqual([]);
    expect(drawing.drawingElement()).toBeUndefined();
  });

  it('removes the drawing with its last picture', () => {
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [source(ROOT(twoCell(pic(2))))],
      sheetIds(),
    );
    drawing.remove(2);
    expect(drawing.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId1']),
    });
    expect(drawing.partChanges()).toEqual({
      drawing: undefined,
      images: [],
      spare: [],
      removed: ['/xl/drawings/drawing1.xml'],
      orphans: ['/xl/media/image1.png'],
    });
    expect(drawing.drawingElement()).toBe('');
    expect(drawing.partNames()).toEqual([]);
    // A new picture makes a new drawing.
    drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { col: 1, row: 1, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      undefined,
      undefined,
      context(),
    );
    // That part name is in use again, so it is not removed.
    expect(drawing.partChanges().removed).toEqual([]);
    expect(drawing.drawingElement()).toBe('<drawing r:id="rId2"/>');
  });

  it('forgets a picture added and removed again', () => {
    const drawing = new SheetDrawing(undefined, NS, [], sheetIds());
    const ctx = context();
    const id = drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { col: 1, row: 1, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      undefined,
      undefined,
      ctx,
    );
    drawing.remove(id);
    expect(drawing.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId2']),
    });
    expect(drawing.partChanges()).toEqual({
      drawing: undefined,
      images: [],
      // Still offered, in case a copy of the sheet is showing it; the
      // writer drops the part when nothing names it.
      spare: [['/xl/media/image2.png', PNG.data, 'image/png']],
      removed: ['/xl/drawings/drawing1.xml'],
      orphans: ['/xl/media/image2.png'],
    });
    // Its image name taken again is no orphan.
    const again = new SheetDrawing(undefined, NS, [], sheetIds());
    again.add(
      PNG,
      {
        kind: 'oneCell',
        from: { col: 1, row: 1, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      undefined,
      undefined,
      ctx,
    );
  });
});

describe('pictures the file spells oddly', () => {
  it('keeps a picture with a repeated shape id but does not list it', () => {
    const text = ROOT(twoCell(pic(2)) + twoCell(pic(2, 'rId1', 'Twin')));
    const drawing = new SheetDrawing(ELEMENT, NS, [source(text)], sheetIds());
    expect(drawing.list().map((p) => p.name)).toEqual(['Picture 2']);
    drawing.remove(2);
    expect(drawing.remove(2)).toBe(false);
    // The twin stays, and with it the relationship and the drawing.
    const changes = drawing.partChanges();
    expect(changes.drawing!.text).toBe(ROOT(twoCell(pic(2, 'rId1', 'Twin'))));
    expect(changes.drawing!.relationships.map((r) => r.id)).toEqual(['rId1']);
    expect(changes.orphans).toEqual([]);
  });

  it('reports every image a removed picture led to, an SVG twin included', () => {
    const svg =
      `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="S"/></xdr:nvPicPr><xdr:blipFill>` +
      `<a:blip xmlns:r="${R}" r:embed="rId1"><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}">` +
      `<asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rId2"/></a:ext></a:extLst></a:blip>` +
      `</xdr:blipFill></xdr:pic>`;
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(ROOT(twoCell(svg)), {
          rId1: '/xl/media/image1.png',
          rId2: '/xl/media/image2.svg',
        }),
      ],
      sheetIds(),
    );
    drawing.remove(2);
    expect(drawing.partChanges().orphans).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.svg',
    ]);
  });

  it('names the SVG blip apart from a root that binds asvg to something else', () => {
    const drawing = new SheetDrawing(
      ELEMENT,
      NS,
      // A drawing whose relationship prefix happens to be `asvg`: declaring
      // the SVG namespace under that name on the blip would take over its
      // `asvg:embed` too, and the picture would lose its SVG.
      [source(ROOT('', `xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:asvg="${R}"`))],
      sheetIds(),
    );
    drawing.add(
      { ...PNG, svg: new Uint8Array([60, 115]) },
      {
        kind: 'oneCell',
        from: { col: 2, row: 3, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      undefined,
      undefined,
      context(),
    );
    const written = drawing.partChanges().drawing!;
    assertNamespacesBound(written.text);
    expect(written.text).toContain(
      `<asvg2:svgBlip xmlns:asvg2="${ASVG}" asvg:embed="rId3"/>`,
    );
    // Read back, the picture still leads to both of its images.
    const again = new SheetDrawing(
      ELEMENT,
      NS,
      [
        {
          relationshipId: 'rId1',
          partName: '/xl/drawings/drawing1.xml',
          text: written.text,
          relationships: written.relationships,
          targets: new Map(
            written.relationships.map((r) => [
              r.id,
              `/xl${r.target.slice('..'.length)}`,
            ]),
          ),
        },
      ],
      sheetIds(),
    );
    again.remove(2);
    expect(again.partChanges().orphans).toEqual([
      '/xl/media/image1.png',
      '/xl/media/image2.svg',
    ]);
  });
});

describe('shape ids', () => {
  it('refuses adding a picture past the last shape id, changing nothing', () => {
    const drawing = (id: number) =>
      new SheetDrawing(
        ELEMENT,
        NS,
        [source(ROOT(twoCell(pic(id))))],
        sheetIds(),
      );
    const at = { row: 1, rowOff: 0, col: 1, colOff: 0 };
    const full = drawing(4_294_967_295);
    expect(() =>
      full.add(
        PNG,
        { kind: 'oneCell', from: at, cx: 1, cy: 1 },
        undefined,
        undefined,
        context(),
      ),
    ).toThrow(
      /cannot add a picture: its drawing has shape ids up to 4294967295/,
    );
    expect(full.list()).toHaveLength(1);
    expect(full.isModified).toBe(false);
    // The last one is still free.
    const last = drawing(4_294_967_294);
    expect(
      last.add(
        PNG,
        { kind: 'oneCell', from: at, cx: 1, cy: 1 },
        undefined,
        undefined,
        context(),
      ),
    ).toBe(4_294_967_295);
  });
});

describe('read-only drawings', () => {
  it.each([
    [
      'Strict OOXML',
      undefined,
      [],
      new Spelling('', true, undefined),
      /Strict/,
    ],
    ['a missing drawing', ELEMENT, [], NS, /missing or cannot be read/],
    [
      'a drawing that is not well-formed',
      ELEMENT,
      [source('<xdr:wsDr')],
      NS,
      /cannot be read/,
    ],
    [
      'a drawing in another namespace',
      ELEMENT,
      [source(`<wsDr xmlns="urn:other"></wsDr>`)],
      NS,
      /cannot be read/,
    ],
  ])('refuses changes with %s', (_, element, sources, ns, error) => {
    const drawing = new SheetDrawing(
      element,
      ns,
      sources as DrawingSource[],
      sheetIds(),
    );
    expect(() =>
      drawing.add(
        PNG,
        {
          kind: 'oneCell',
          from: { col: 1, row: 1, colOff: 0, rowOff: 0 },
          cx: 1,
          cy: 1,
        },
        undefined,
        undefined,
        context(),
      ),
    ).toThrow(error);
  });

  it('refuses removing from one, but reads it', () => {
    const drawing = new SheetDrawing(
      `<drawing xmlns:r="${NS_RELATIONSHIPS_STRICT}" r:id="rId1"/>`,
      new Spelling('', true, undefined),
      [source(ROOT(twoCell(pic(2))))],
      sheetIds(),
    );
    expect(drawing.list()).toHaveLength(1);
    expect(() => drawing.remove(2)).toThrow(/Strict/);
  });
});

describe('following row and column edits', () => {
  const at = (row: number, rowOff = 0, col = 1, colOff = 0) => ({
    row,
    rowOff,
    col,
    colOff,
  });
  const rows = (at: number, count: number) =>
    ({ axis: 'row', at, count }) as const;

  it('moves start points with their cells, to the next cell when deleted', () => {
    const one = { from: at(5, 10), to: undefined };
    expect(moveAnchor(one, rows(5, 2), undefined)).toEqual({
      from: at(7, 10),
      to: undefined,
    });
    expect(moveAnchor(one, rows(6, 2), undefined)).toEqual(one);
    expect(moveAnchor(one, rows(4, -2), undefined)).toEqual({
      from: at(4),
      to: undefined,
    });
    expect(moveAnchor(one, rows(1, -2), undefined)).toEqual({
      from: at(3, 10),
      to: undefined,
    });
    // Columns the same way.
    expect(
      moveAnchor(
        { from: at(1, 0, 3, 7), to: undefined },
        { axis: 'col', at: 2, count: 1 },
        undefined,
      ),
    ).toEqual({ from: at(1, 0, 4, 7), to: undefined });
  });

  it('ends at the start of a cell after the cells it covers', () => {
    // Rows 2..4, ending at the top of row 5.
    const two = { from: at(2), to: at(5) };
    // Inserted right after it: it does not grow.
    expect(moveAnchor(two, rows(5, 1), undefined)).toEqual(two);
    // Inserted inside: it grows.
    expect(moveAnchor(two, rows(4, 2), undefined)).toEqual({
      from: at(2),
      to: at(7),
    });
    // Its last row deleted: it shrinks to end where the cells after it start.
    expect(moveAnchor(two, rows(4, -3), undefined)).toEqual({
      from: at(2),
      to: at(4),
    });
    // Ending inside a row, it moves with that row.
    const into = { from: at(2), to: at(5, 9525) };
    expect(moveAnchor(into, rows(5, 1), undefined)).toEqual({
      from: at(2),
      to: at(6, 9525),
    });
    expect(moveAnchor(into, rows(5, -1), undefined)).toEqual({
      from: at(2),
      to: at(5),
    });
  });

  it('moves the points of an anchor with no size as one', () => {
    // Both at the top of row 2 (checked against Excel).
    const flat = { from: at(2, 0, 2), to: at(2, 0, 4) };
    expect(moveAnchor(flat, rows(2, 1), undefined)).toEqual({
      from: at(3, 0, 2),
      to: at(3, 0, 4),
    });
    expect(moveAnchor(flat, rows(3, 1), undefined)).toEqual(flat);
    // Its row deleted, it moves to the row after (Excel keeps it).
    expect(moveAnchor(flat, rows(2, -1), undefined)).toEqual(flat);
    expect(moveAnchor(flat, rows(1, -1), undefined)).toEqual({
      from: at(1, 0, 2),
      to: at(1, 0, 4),
    });
    expect(
      moveAnchor({ from: at(1), to: at(1) }, rows(1, 1), undefined),
    ).toEqual({ from: at(2), to: at(2) });
    // Inside a row too.
    expect(
      moveAnchor({ from: at(4, 7), to: at(4, 7) }, rows(4, 2), 'oneCell'),
    ).toEqual({ from: at(6, 7), to: at(6, 7) });
    expect(moveAnchor(flat, rows(9, 1), 'absolute')).toEqual(flat);
    expect(moveAnchor(flat, rows(1, 1), 'absolute')).toEqual({
      refused: expect.stringMatching(/does not size with its cells/),
    });
    expect(
      moveAnchor(
        { from: at(1_048_576), to: at(1_048_576) },
        rows(1, 1),
        undefined,
      ),
    ).toEqual({ refused: expect.stringMatching(/off the sheet/) });
    // Ending before it starts: refused.
    expect(
      moveAnchor({ from: at(4), to: at(3, 9) }, rows(1, 1), undefined),
    ).toEqual({ refused: expect.stringMatching(/A4 ends before it starts/) });
    expect(
      moveAnchor({ from: at(4, 9), to: at(4, 2) }, rows(1, 1), undefined),
    ).toEqual({ refused: expect.stringMatching(/ends before it starts/) });
  });

  it('removes a two-cell anchor whose cells are all deleted', () => {
    expect(
      moveAnchor({ from: at(2, 5), to: at(5) }, rows(2, -3), undefined),
    ).toEqual({ removed: true });
    expect(
      moveAnchor({ from: at(2), to: at(4, 5) }, rows(2, -3), undefined),
    ).toEqual({ removed: true });
    // A row of it left: it stays.
    expect(
      moveAnchor({ from: at(2), to: at(4, 5) }, rows(2, -2), undefined),
    ).toEqual({ from: at(2), to: at(2, 5) });
    // A one-cell anchor is never removed.
    expect(
      moveAnchor({ from: at(2), to: undefined }, rows(1, -5), undefined),
    ).toEqual({ from: at(1), to: undefined });
  });

  it('moves anchors that keep their size only whole, and absolute ones not at all', () => {
    const two = { from: at(3), to: at(6, 10) };
    expect(moveAnchor(two, rows(2, 2), 'oneCell')).toEqual({
      from: at(5),
      to: at(8, 10),
    });
    expect(moveAnchor(two, rows(4, 1), 'oneCell')).toEqual({
      refused: expect.stringMatching(
        /anchored at A3 does not size with its cells/,
      ),
    });
    expect(moveAnchor(two, rows(3, -4), 'oneCell')).toEqual({
      refused: expect.stringMatching(/delete the drawing anchored at A3/),
    });
    expect(moveAnchor(two, rows(9, 1), 'absolute')).toEqual(two);
    expect(moveAnchor(two, rows(2, 1), 'absolute')).toEqual({
      refused: expect.stringMatching(/does not size with its cells/),
    });
    expect(moveAnchor(two, rows(3, -4), 'absolute')).toEqual({
      refused: expect.stringMatching(/would delete/),
    });
  });

  it('refuses pushing an anchor off the sheet', () => {
    const last = 1_048_576;
    expect(
      moveAnchor({ from: at(last), to: undefined }, rows(2, 1), undefined),
    ).toEqual({
      refused: expect.stringMatching(
        /push the drawing anchored at A1048576 off/,
      ),
    });
    expect(
      moveAnchor({ from: at(2), to: at(last) }, rows(2, 1), undefined),
    ).toEqual({ refused: expect.stringMatching(/off the sheet/) });
    expect(
      moveAnchor({ from: at(2), to: at(last - 5, 1) }, rows(2, 10), undefined),
    ).toEqual({ refused: expect.stringMatching(/off the sheet/) });
    expect(
      moveAnchor({ from: at(2), to: at(last - 5) }, rows(2, 10), undefined),
    ).toEqual({ refused: expect.stringMatching(/off the sheet/) });
  });

  const read = (body: string, targets?: Record<string, string>) =>
    new SheetDrawing(ELEMENT, NS, [source(ROOT(body), targets)], sheetIds());
  const anchor = (from: string, to: string, body: string, editAs = '') =>
    `<xdr:twoCellAnchor${editAs}>${from}${to}${body}<xdr:clientData/></xdr:twoCellAnchor>`;
  const chart = (id: number) =>
    `<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="${id}" name="Chart"/></xdr:nvGraphicFramePr></xdr:graphicFrame>`;
  const text = (drawing: SheetDrawing) => drawing.partChanges().drawing!.text;

  it('moves every anchor read, rewriting only the numbers that change', () => {
    const drawing = read(
      anchor(point('from', 1, 1), point('to', 2, 4), pic(2)) +
        anchor(point('from', 3, 6), point('to', 4, 8, 9525), chart(3)) +
        `<xdr:oneCellAnchor>${point('from', 5, 2, 100)}<xdr:ext cx="1" cy="2"/>${pic(4)}<xdr:clientData/></xdr:oneCellAnchor>` +
        `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="2"/>${pic(5)}<xdr:clientData/></xdr:absoluteAnchor>` +
        // Below the edit: left alone.
        anchor(point('from', 1, 0), point('to', 2, 1), chart(6)),
    );
    const edit = rows(3, 2);
    expect(drawing.checkShift(edit)).toBeUndefined();
    drawing.shift(edit);
    expect(drawing.isModified).toBe(true);
    const xml = text(drawing);
    expect(xml).toContain(
      anchor(point('from', 1, 1), point('to', 2, 6), pic(2)),
    );
    expect(xml).toContain(
      anchor(point('from', 3, 8), point('to', 4, 10, 9525), chart(3)),
    );
    // Only the row moved; its offset stays.
    expect(xml).toContain(point('from', 5, 4, 100));
    expect(xml).toContain('<xdr:pos x="0" y="0"/>');
    expect(xml).toContain(
      anchor(point('from', 1, 0), point('to', 2, 1), chart(6)),
    );
    expect(drawing.list().map((p) => p.anchor)).toEqual([
      {
        kind: 'twoCell',
        from: at(2, 0, 2),
        to: at(7, 0, 3),
        editAs: undefined,
      },
      { kind: 'oneCell', from: at(5, 100, 6, 100), cx: 1, cy: 2 },
      { kind: 'absolute', x: 0, y: 0, cx: 1, cy: 2 },
    ]);
    // Moved again, from where it is now.
    drawing.shift(rows(1, 1));
    expect(text(drawing)).toContain(point('from', 5, 5, 100));
    // An edit that moves nothing changes nothing.
    const still = read(anchor(point('from', 1, 1), point('to', 2, 4), pic(2)));
    still.shift(rows(20, 1));
    expect(still.isModified).toBe(false);
  });

  it('moves a group’s pictures with the anchor it hangs on', () => {
    const body = (tag: string, extra: string, id: number) =>
      `<xdr:${tag}Anchor>${point('from', 1, 1)}${extra}` +
      grpSp(
        id,
        xfrm([0, 0], [10, 10], [0, 0, 10, 10]),
        placedPic(id + 1, xfrm([5, 0], [5, 10])),
      ) +
      `<xdr:clientData/></xdr:${tag}Anchor>`;
    const drawing = read(
      body('twoCell', point('to', 2, 4), 2) +
        body('oneCell', '<xdr:ext cx="10" cy="10"/>', 4),
    );
    drawing.shift(rows(1, 2));
    // Only the anchor moves: where a picture sits in the group is a fraction.
    const inside = { box: { x: 0.5, y: 0, cx: 0.5, cy: 1 } };
    expect(drawing.list().map((p) => p.anchor)).toEqual([
      {
        kind: 'group',
        group: {
          kind: 'twoCell',
          from: at(4, 0, 2),
          to: at(7, 0, 3),
          editAs: undefined,
        },
        ...inside,
      },
      {
        kind: 'group',
        group: { kind: 'oneCell', from: at(4, 0, 2), cx: 10, cy: 10 },
        ...inside,
      },
    ]);
  });

  it('zeroes an offset when its cell is deleted, and removes pictures whose cells all go', () => {
    const drawing = read(
      anchor(point('from', 1, 2, 500), point('to', 2, 9), pic(2)) +
        anchor(point('from', 1, 3), point('to', 2, 4), pic(3, 'rId2')),
      { rId1: '/xl/media/image1.png', rId2: '/xl/media/image2.png' },
    );
    const edit = rows(3, -2);
    expect(drawing.checkShift(edit)).toBeUndefined();
    drawing.shift(edit);
    const changes = drawing.partChanges();
    expect(changes.drawing!.text).toContain(
      '<xdr:from><xdr:col>1</xdr:col><xdr:colOff>500</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>',
    );
    expect(changes.drawing!.text).not.toContain('id="3"');
    expect(changes.orphans).toEqual(['/xl/media/image2.png']);
    // The last picture going takes the drawing.
    drawing.shift(rows(1, -10));
    expect(drawing.drawingElement()).toBe('');
    expect(drawing.partChanges().removed).toEqual([
      '/xl/drawings/drawing1.xml',
    ]);
  });

  it('moves pictures added here, writing them anew', () => {
    const drawing = new SheetDrawing(undefined, NS, [], sheetIds());
    const ctx = context();
    drawing.add(
      PNG,
      { kind: 'twoCell', from: at(2, 0, 2), to: at(5, 0, 3) },
      'Two',
      undefined,
      ctx,
    );
    drawing.add(
      PNG,
      { kind: 'oneCell', from: at(4, 0, 2), cx: 10, cy: 20 },
      'One',
      undefined,
      ctx,
    );
    drawing.shift(rows(5, 1));
    drawing.shift(rows(3, 2));
    expect(drawing.list().map((p) => p.anchor)).toEqual([
      {
        kind: 'twoCell',
        from: at(2, 0, 2),
        to: at(7, 0, 3),
        editAs: undefined,
      },
      { kind: 'oneCell', from: at(6, 0, 2), cx: 10, cy: 20 },
    ]);
    const xml = text(drawing);
    assertNamespacesBound(xml);
    expect(xml).toContain(
      `<xdr:twoCellAnchor>${point('from', 1, 1)}${point('to', 2, 6)}`,
    );
    expect(xml).toContain(`<xdr:oneCellAnchor>${point('from', 1, 5)}`);
    // Deleted whole, an added picture goes too.
    drawing.shift(rows(2, -5));
    expect(drawing.list().map((p) => p.name)).toEqual(['One']);
  });

  it('moves pictures as Excel 365 writes them, keeping their size', () => {
    // Excel inserts pictures to move but not size with their cells.
    const markup = ROOT(
      `<xdr:twoCellAnchor editAs="oneCell">${point('from', 2, 3, 12700)}${point('to', 4, 6, 25400)}` +
        `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture 2"><a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">` +
        `<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{0B1C}"/></a:ext></a:extLst></xdr:cNvPr>` +
        `<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>` +
        `<xdr:blipFill><a:blip xmlns:r="${R}" r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>` +
        `<xdr:spPr><a:xfrm><a:off x="1" y="2"/><a:ext cx="3" cy="4"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>` +
        '<xdr:clientData/></xdr:twoCellAnchor>',
      `xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="a16"`,
    );
    const drawing = new SheetDrawing(ELEMENT, NS, [source(markup)], sheetIds());
    // Rows inserted inside it would size it: refused.
    expect(drawing.checkShift(rows(5, 1))).toMatch(
      /anchored at C4 does not size with its cells/,
    );
    // Above it, it moves whole, and only its row numbers change.
    expect(drawing.checkShift(rows(2, 2))).toBeUndefined();
    drawing.shift(rows(2, 2));
    expect(text(drawing)).toBe(
      markup
        .replace('<xdr:row>3</xdr:row>', '<xdr:row>5</xdr:row>')
        .replace('<xdr:row>6</xdr:row>', '<xdr:row>8</xdr:row>'),
    );
  });

  it('moves a form control shape with the cells it is drawn over', () => {
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
    const control = (id: number, body: string) =>
      `<mc:AlternateContent xmlns:mc="urn:mc"><mc:Choice xmlns:a14="${A14}" Requires="a14">` +
      `${body}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Check Box 1">` +
      '<a:extLst><a:ext uri="{63B3BB69}">' +
      `<a14:compatExt spid="_x0000_s${id}"/></a:ext></a:extLst>` +
      '</xdr:cNvPr></xdr:nvSpPr></xdr:sp></mc:Choice>' +
      '<mc:Fallback/></mc:AlternateContent>';
    const two = `<xdr:twoCellAnchor editAs="oneCell">${point('from', 2, 2)}${point('to', 3, 3)}`;
    const drawing = read(
      control(1025, `${two}</xdr:twoCellAnchor>`) +
        control(
          1026,
          `<xdr:oneCellAnchor>${point('from', 2, 8)}<xdr:ext cx="1" cy="1"/></xdr:oneCellAnchor>`,
        ),
    );
    const edit = rows(1, 2);
    expect(drawing.checkShift(edit)).toBeUndefined();
    drawing.shift(edit);
    const out = text(drawing);
    // The two-cell one keeps the cells it spans; the one-cell one moves.
    expect(out).toContain(`${point('from', 2, 4)}${point('to', 3, 5)}`);
    expect(out).toContain(point('from', 2, 10));
    // Nothing of it moved: the text as it was.
    const still = read(control(1025, `${two}</xdr:twoCellAnchor>`));
    still.shift(rows(9, 1));
    expect(text(still)).toContain(`${point('from', 2, 2)}${point('to', 3, 3)}`);
    // An anchor xcelljs cannot read, and one pushed off the sheet.
    expect(
      read(
        control(
          1025,
          `<xdr:twoCellAnchor>${point('from', 2, 'x')}${point('to', 3, 3)}</xdr:twoCellAnchor>`,
        ),
      ).checkShift(edit),
    ).toMatch(/form control shape with no anchor xcelljs can read/);
    expect(
      read(
        control(
          1025,
          `<xdr:twoCellAnchor>${point('from', 2, 1048574)}${point('to', 3, 1048575)}</xdr:twoCellAnchor>`,
        ),
      ).checkShift(edit),
    ).toMatch(/push a form control shape of its drawing off the sheet/);
    // An anchor with neither corner is none to read.
    expect(
      read(control(1025, '<xdr:twoCellAnchor/>')).checkShift(edit),
    ).toMatch(/no anchor xcelljs can read/);
  });

  it('refuses what cannot follow, changing nothing', () => {
    const edit = rows(1, 1);
    const refused = (body: string) => read(body).checkShift(edit);
    const plain = anchor(point('from', 1, 1), point('to', 2, 4), pic(2));
    expect(
      refused(
        `<mc:AlternateContent xmlns:mc="urn:mc">${plain}</mc:AlternateContent>`,
      ),
    ).toMatch(/alternate content or form controls/);
    expect(
      refused(
        anchor(
          point('from', 1, 1),
          point('to', 2, 4),
          '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="B"><a:extLst><a:ext><a14:compatExt xmlns:a14="urn:a14" spid="_x0000_s1"/></a:ext></a:extLst></xdr:cNvPr></xdr:nvSpPr></xdr:sp>',
        ),
      ),
    ).toMatch(/alternate content or form controls/);
    // Text links are checked by the sheet, against every sheet's edits.
    const linked = read(
      anchor(
        point('from', 1, 1),
        point('to', 2, 4),
        '<xdr:sp textlink="Data!$A$2"/><xdr:sp textlink=""/>',
      ) +
        `<mc:AlternateContent xmlns:mc="urn:mc"><xdr:sp textlink="=$B$1"/></mc:AlternateContent>`,
    );
    expect(linked.textLinks()).toEqual(['Data!$A$2', '=$B$1']);
    expect(
      refused(anchor(point('from', 1, 'x'), point('to', 2, 4), pic(2))),
    ).toMatch(/cells do not read/);
    expect(
      refused(
        `<xdr:twoCellAnchor>${point('from', 1, 1)}${pic(2)}</xdr:twoCellAnchor>`,
      ),
    ).toMatch(/cells do not read/);
    expect(refused(`<xdr:oneCellAnchor>${pic(2)}</xdr:oneCellAnchor>`)).toMatch(
      /cells do not read/,
    );
    // Markup inside a number that would change.
    const marked = anchor(
      '<xdr:from><xdr:col>1</xdr:col><xdr:row>1<!-- c --></xdr:row></xdr:from>',
      point('to', 2, 4),
      pic(2),
    );
    expect(refused(marked)).toMatch(/B2 whose cells hold markup/);
    expect(
      read(marked).checkShift({ axis: 'col', at: 9, count: 1 }),
    ).toBeUndefined();
    expect(read(marked).checkShift(rows(9, 1))).toBeUndefined();
    const markedEnd = anchor(
      point('from', 1, 1),
      '<xdr:to><xdr:col>2</xdr:col><xdr:row><![CDATA[4]]></xdr:row><xdr:rowOff>0<x/></xdr:rowOff></xdr:to>',
      pic(2),
    );
    expect(refused(markedEnd)).toMatch(/hold markup/);
    const markedColumn = anchor(
      '<xdr:from><xdr:col>1<x/></xdr:col><xdr:row>1</xdr:row></xdr:from>',
      point('to', 2, 4),
      pic(2),
    );
    expect(refused(markedColumn)).toBeUndefined();
    expect(
      read(markedColumn).checkShift({ axis: 'col', at: 1, count: 1 }),
    ).toMatch(/hold markup/);
    // Deleting a chart is not done.
    expect(
      read(anchor(point('from', 1, 1), point('to', 2, 4), chart(2))).checkShift(
        rows(2, -3),
      ),
    ).toMatch(/delete a chart or shape/);
    expect(
      read(
        anchor(
          point('from', 1, 1),
          point('to', 2, 4),
          pic(2),
          ' editAs="oneCell"',
        ),
      ).checkShift(rows(3, 1)),
    ).toMatch(/does not size with its cells/);
    // A read-only drawing.
    expect(
      new SheetDrawing(ELEMENT, NS, [], sheetIds()).checkShift(edit),
    ).toMatch(/missing or cannot be read/);
    // No drawing: nothing to refuse.
    expect(
      new SheetDrawing(undefined, NS, [], sheetIds()).checkShift(edit),
    ).toBeUndefined();
  });
});

describe('copying anchors with their rows and columns', () => {
  const read = (body: string) =>
    new SheetDrawing(ELEMENT, NS, [source(ROOT(body))], sheetIds());
  // Rows 4 to 6 (ending at the top of row 7) and columns C to D.
  const two = (id = 2, editAs = '') =>
    `<xdr:twoCellAnchor${editAs}>${point('from', 2, 3)}${point('to', 4, 6)}${pic(id)}<xdr:clientData/></xdr:twoCellAnchor>`;
  const one = `<xdr:oneCellAnchor>${point('from', 8, 9, 952.5)}<xdr:ext cx="1" cy="1"/>${pic(3)}<xdr:clientData/></xdr:oneCellAnchor>`;
  const absolute = `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/>${pic(4)}<xdr:clientData/></xdr:absoluteAnchor>`;
  const shape = `<xdr:twoCellAnchor>${point('from', 0, 20)}${point('to', 1, 22)}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="5" name="Box"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor>`;
  const rows = (at: number, count: number) =>
    ({ axis: 'row', at, count }) as const;
  const text = (drawing: SheetDrawing) => drawing.partChanges().drawing!.text;

  it('says which anchors on the copied cells it cannot copy', () => {
    const drawing = read(absolute + two() + one + shape);
    // Row 5 (between 4 and 6) copied before row 30; column I; nothing.
    expect(drawing.checkCopy(rows(30, 1), 5, 5, 25)).toBeUndefined();
    expect(
      drawing.checkCopy({ axis: 'col', at: 12, count: 1 }, 9, 9, 3),
    ).toBeUndefined();
    expect(drawing.checkCopy(rows(30, 1), 7, 7, 25)).toBeUndefined();
    // A shape copies like a picture; a chart, a group or a shape whose
    // text is linked to a cell does not yet.
    expect(drawing.checkCopy(rows(30, 2), 21, 22, 8)).toBeUndefined();
    expect(
      read(shape.replace('<xdr:sp>', '<xdr:sp textlink="$A$1">')).checkCopy(
        rows(30, 2),
        21,
        22,
        8,
      ),
    ).toMatch(
      /the chart, group or linked shape anchored at A21 is on the copied cells/,
    );
    expect(
      read(
        shape
          .replace('<xdr:sp>', '<xdr:grpSp>')
          .replace('</xdr:sp>', '</xdr:grpSp>'),
      ).checkCopy(rows(30, 2), 21, 22, 8),
    ).toMatch(/chart, group or linked shape/);
    expect(
      read(shape.replace('<xdr:cNvPr id="5"', '<xdr:cNvPr id="x"')).checkCopy(
        rows(30, 2),
        21,
        22,
        8,
      ),
    ).toMatch(/chart, group or linked shape/);
    expect(
      read(
        `<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="1" cy="1"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="6" name="Free"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:absoluteAnchor>`,
      ).checkCopy(rows(30, 2), 21, 22, 8),
    ).toBeUndefined();
    expect(
      read(
        shape.replace(
          '<xdr:twoCellAnchor>',
          '<xdr:twoCellAnchor editAs="absolute">',
        ),
      ).checkCopy(rows(30, 2), 21, 22, 8),
    ).toMatch(/the shape "Box" anchored at A21 does not move with its cells/);
    // (A shape without a name is named "".)
    expect(
      read(
        shape
          .replace(
            '<xdr:twoCellAnchor>',
            '<xdr:twoCellAnchor editAs="absolute">',
          )
          .replace(' name="Box"', ''),
      ).checkCopy(rows(30, 2), 21, 22, 8),
    ).toMatch(/the shape "" anchored at A21/);
    // Copied into itself: the insert grows the picture over the copy.
    expect(drawing.checkCopy(rows(6, 1), 4, 4, 2)).toMatch(
      /the copies would land on the picture "Picture 2" anchored at C4, which the insert would grow over them/,
    );
    // Copied above, the picture's top would leave the sheet (Excel cuts it).
    expect(drawing.checkCopy(rows(1, 1), 7, 7, -6)).toMatch(
      /the copy of the picture "Picture 2" anchored at C4 would start before the sheet's first row/,
    );
    expect(
      drawing.checkCopy({ axis: 'col', at: 16_383, count: 1 }, 3, 3, 16_380),
    ).toMatch(/would go past the sheet's end/);
    // An end inside a row covers it: rows 20 to 22.
    expect(read(twoCell(pic(9), '')).checkCopy(rows(22, 1), 21, 21, 1)).toMatch(
      /the copies would land on the picture "Picture 9"/,
    );
    expect(
      read(twoCell(pic(9))).checkCopy(rows(30, 1), 22, 22, 1),
    ).toBeUndefined();
    // What the insert refuses, it says itself.
    expect(drawing.checkCopy(rows(1, 1_048_576), 5, 5, 1)).toBeUndefined();
    expect(
      read(two(2, ' editAs="absolute"')).checkCopy(rows(30, 1), 5, 5, 25),
    ).toMatch(/does not move with its cells/);
    expect(
      read(
        two().replace('<xdr:row>3</xdr:row>', '<xdr:row>3<!-- c --></xdr:row>'),
      ).checkCopy(rows(30, 1), 5, 5, 25),
    ).toMatch(/has cells that hold markup, which copying it would lose/);
    // Its column markers are left as they are.
    expect(
      read(
        two().replace('<xdr:col>2</xdr:col>', '<xdr:col>2<!-- c --></xdr:col>'),
      ).checkCopy(rows(30, 1), 5, 5, 25),
    ).toBeUndefined();
    expect(
      read(
        two().replace('<xdr:row>3</xdr:row>', '<xdr:row>x</xdr:row>'),
      ).checkCopy(rows(30, 1), 50, 60, 1),
    ).toMatch(/cells do not read/);
    expect(
      new SheetDrawing(ELEMENT, NS, [], sheetIds()).checkCopy(
        rows(30, 1),
        1,
        1,
        1,
      ),
    ).toMatch(/missing or cannot be read/);
  });

  it('copies read pictures whole, with shape ids of their own', () => {
    const moved = (by: number) =>
      shape
        .replace('<xdr:row>22', `<xdr:row>${22 + by}`)
        .replace('<xdr:row>20', `<xdr:row>${20 + by}`);
    const drawing = read(absolute + two() + one + shape);
    drawing.shift(rows(12, 1));
    drawing.copy('row', 5, 10, 7);
    expect(drawing.list().map((p) => [p.id, p.name])).toEqual([
      [4, 'Picture 4'],
      [2, 'Picture 2'],
      [3, 'Picture 3'],
      [6, 'Picture 2'],
      [7, 'Picture 3'],
    ]);
    const xml = text(drawing);
    assertNamespacesBound(xml);
    expect(xml).toContain(
      `${moved(1)}<xdr:twoCellAnchor>${point('from', 2, 10)}${point('to', 4, 13)}${pic(6).replace('name="Picture 6"', 'name="Picture 2"')}` +
        `<xdr:clientData/></xdr:twoCellAnchor><xdr:oneCellAnchor>${point('from', 8, 16, 952.5)}`,
    );
    // The copies are pictures like any other: they move, and share the
    // image until the last one goes.
    drawing.shift(rows(1, 1));
    expect(text(drawing)).toContain(
      `${moved(2)}<xdr:twoCellAnchor>${point('from', 2, 11)}`,
    );
    for (const id of [2, 3, 4, 6]) drawing.remove(id);
    expect(drawing.partChanges().drawing!.relationships).toHaveLength(1);
    drawing.remove(7);
    expect(drawing.partChanges().drawing!.relationships).toHaveLength(0);
  });

  it('keeps the drawing order when copies of read pictures follow added ones', () => {
    const drawing = read(two());
    const ctx = context();
    drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { row: 9, rowOff: 0, col: 2, colOff: 0 },
        cx: 1,
        cy: 1,
      },
      'Added',
      undefined,
      ctx,
    );
    drawing.copy('row', 4, 4, 10);
    drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { row: 30, rowOff: 0, col: 2, colOff: 0 },
        cx: 1,
        cy: 1,
      },
      'Last',
      undefined,
      ctx,
    );
    expect(drawing.list().map((p) => p.name)).toEqual([
      'Picture 2',
      'Added',
      'Picture 2',
      'Last',
    ]);
    const written = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(text(drawing), {
          rId1: '/xl/media/image1.png',
          rId2: '/xl/media/image2.png',
          rId3: '/xl/media/image3.png',
        }),
      ],
      sheetIds(),
    );
    expect(written.list().map((p) => [p.id, p.name])).toEqual([
      [2, 'Picture 2'],
      [3, 'Added'],
      [4, 'Picture 2'],
      [5, 'Last'],
    ]);
  });

  it('copies read and added pictures in their order', () => {
    const drawing = read(two());
    const ctx = context();
    const at = { row: 4, rowOff: 0, col: 3, colOff: 0 };
    drawing.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      'Added',
      undefined,
      ctx,
    );
    drawing.copy('row', 4, 4, 10);
    const order = ['Picture 2', 'Added', 'Picture 2', 'Added'];
    expect(drawing.list().map((p) => p.name)).toEqual(order);
    const written = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(text(drawing), {
          rId1: '/xl/media/image1.png',
          rId2: '/xl/media/image2.png',
        }),
      ],
      sheetIds(),
    );
    expect(written.list().map((p) => p.name)).toEqual(order);
    // Read again, read pictures follow an added one.
    written.add(
      PNG,
      { kind: 'oneCell', from: at, cx: 1, cy: 1 },
      'New',
      undefined,
      ctx,
    );
    written.copy('row', 4, 4, 20);
    expect(written.list().map((p) => p.name)).toEqual([
      ...order,
      'New',
      'Picture 2',
      'Added',
      'New',
    ]);
  });

  it('reads the copies of many alternating pictures once', () => {
    const drawing = read(two());
    const ctx = context();
    drawing.add(
      PNG,
      {
        kind: 'oneCell',
        from: { row: 4, rowOff: 0, col: 9, colOff: 0 },
        cx: 1,
        cy: 1,
      },
      'Added',
      undefined,
      ctx,
    );
    // Each copy doubles the pictures, read and added ones alternating.
    let rows = 3;
    for (let k = 0; k < 9; k++) {
      drawing.copy('row', 4, 3 + rows, rows);
      rows *= 2;
    }
    const started = cpuMillis();
    drawing.copy('row', 4, 3 + rows, rows);
    // Reading the drawing again per copy took seconds of CPU. The budget
    // is CPU milliseconds (`cpuMillis`).
    expect(cpuMillis() - started).toBeLessThan(1000);
    const names = drawing.list().map((p) => p.name);
    expect(names).toHaveLength(2048);
    expect(names.every((n, i) => n === (i % 2 ? 'Added' : 'Picture 2'))).toBe(
      true,
    );
  });

  it('copies shapes read from the file like pictures', () => {
    const drawing = read(two() + shape);
    drawing.copy('row', 21, 22, 10);
    const xml = text(drawing);
    expect(xml).toContain(
      `<xdr:twoCellAnchor>${point('from', 0, 30)}${point('to', 1, 32)}<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="6" name="Box"/></xdr:nvSpPr></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>`,
    );
    // The copy is a shape like the original, which moves with rows.
    drawing.shift(rows(1, 1));
    expect(text(drawing)).toContain(
      `<xdr:twoCellAnchor>${point('from', 0, 31)}${point('to', 1, 33)}<xdr:sp>`,
    );
    expect(drawing.list().map((p) => p.name)).toEqual(['Picture 2']);
  });

  it('copies groups with shape ids of their own, their connections following', () => {
    const member = (id: number, body = '') =>
      `<xdr:sp${body}><xdr:nvSpPr><xdr:cNvPr id="${id}" name="S${id}"/></xdr:nvSpPr></xdr:sp>`;
    const line = (id: number, from: number, to: number) =>
      `<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="L${id}"/><xdr:cNvCxnSpPr><a:stCxn id="${from}" idx="3"/><a:endCxn id="${to}" idx="1"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr></xdr:cxnSp>`;
    const group = (body: string) =>
      `<xdr:twoCellAnchor>${point('from', 0, 20)}${point('to', 1, 22)}<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="5" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>${body}</xdr:grpSp><xdr:clientData/></xdr:twoCellAnchor>`;
    const inner = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="8" name="Inner"/></xdr:nvGrpSpPr><xdr:grpSpPr/>${member(9)}</xdr:grpSp>`;
    const drawing = read(
      two() + group(member(6) + member(7) + line(10, 6, 9) + inner),
    );
    expect(drawing.checkCopy(rows(30, 2), 21, 22, 8)).toBeUndefined();
    drawing.copy('row', 21, 22, 10);
    const xml = text(drawing);
    expect(xml).toContain(
      '<xdr:cNvPr id="11" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>' +
        '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="12" name="S6"/></xdr:nvSpPr></xdr:sp>' +
        '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="13" name="S7"/></xdr:nvSpPr></xdr:sp>' +
        '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="14" name="L10"/><xdr:cNvCxnSpPr><a:stCxn id="12" idx="3"/><a:endCxn id="16" idx="1"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr></xdr:cxnSp>' +
        '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="15" name="Inner"/></xdr:nvGrpSpPr><xdr:grpSpPr/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="16" name="S9"/>',
    );
    // Shape ids stop at 4294967295: the copies need one each, nested ones too.
    const high = (body: string) =>
      read(
        group(body) +
          `<xdr:twoCellAnchor>${point('from', 9, 40)}${point('to', 10, 41)}${member(4_294_967_290)}<xdr:clientData/></xdr:twoCellAnchor>`,
      );
    expect(
      high(member(6) + member(7) + member(8) + member(9)).checkCopy(
        rows(30, 2),
        21,
        22,
        8,
      ),
    ).toBeUndefined();
    expect(
      high(
        member(6) + member(7) + member(8) + member(9) + member(10),
      ).checkCopy(rows(30, 2), 21, 22, 8),
    ).toMatch(/the copies would need shape ids past 4294967295/);
    // A group holding a chart, a shape with linked text, a shape without an
    // id, or a connection to a shape outside it does not copy yet.
    for (const body of [
      '<xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="6" name="Chart"/></xdr:nvGraphicFramePr></xdr:graphicFrame>',
      member(6, ' textlink="$A$1"'),
      member(6).replace('id="6"', 'id="x"'),
      member(6).replace(' id="6"', ''),
      member(6) + line(7, 6, 99),
      member(6) + line(7, 6, 6).replace(' id="6" idx="1"', ' idx="1"'),
    ])
      expect(read(group(body)).checkCopy(rows(30, 2), 21, 22, 8)).toMatch(
        /chart, group or linked shape/,
      );
  });

  it('copies pictures added here, writing their image once', () => {
    const drawing = new SheetDrawing(undefined, NS, [], sheetIds());
    const ctx = context();
    const first = drawing.add(
      PNG,
      {
        kind: 'twoCell',
        from: { row: 2, rowOff: 0, col: 1, colOff: 0 },
        to: { row: 3, rowOff: 9525, col: 2, colOff: 0 },
      },
      'Two',
      undefined,
      ctx,
    );
    expect(
      drawing.checkCopy({ axis: 'col', at: 3, count: 1 }, 1, 1, 4),
    ).toBeUndefined();
    drawing.copy('col', 1, 1, 4);
    expect(drawing.list().map((p) => [p.id, p.name, p.anchor])).toEqual([
      [
        2,
        'Two',
        expect.objectContaining({ from: expect.objectContaining({ col: 1 }) }),
      ],
      [
        3,
        'Two',
        expect.objectContaining({
          from: expect.objectContaining({ col: 5 }),
          to: expect.objectContaining({ col: 6 }),
        }),
      ],
    ]);
    expect(drawing.partNames()).toEqual([
      '/xl/drawings/drawing1.xml',
      '/xl/media/image2.png',
    ]);
    expect(drawing.partChanges().images).toHaveLength(1);
    expect(text(drawing)).toContain(
      `<xdr:twoCellAnchor>${point('from', 4, 1)}${point('to', 5, 2).replace('<xdr:rowOff>0', '<xdr:rowOff>9525')}`,
    );
    drawing.remove(first);
    const changes = drawing.partChanges();
    expect(changes.images).toHaveLength(1);
    expect(changes.drawing!.relationships).toHaveLength(1);
    expect(changes.orphans).toEqual([]);
  });
});

describe('copying the sheet', () => {
  const HYPERLINK =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

  it('gives a copy the drawing, sharing its images', () => {
    const original = new SheetDrawing(
      ELEMENT,
      NS,
      [
        {
          ...source(ROOT(twoCell(pic(2)))),
          relationships: [
            {
              id: 'rId1',
              type: IMAGE_RELATIONSHIP,
              target: '../media/image1.png',
            },
            {
              id: 'rId2',
              type: HYPERLINK,
              target: 'https://example.com',
              targetMode: 'External',
            },
          ],
        },
      ],
      sheetIds(),
    );
    // A fresh name for the image added (the test context would reuse image1).
    const ctx: DrawingContext = {
      newPart: () => ({
        partName: '/xl/media/image2.png',
        target: '../media/image2.png',
      }),
    };
    const added = original.add(
      PNG,
      {
        kind: 'oneCell',
        from: { col: 2, row: 2, colOff: 0, rowOff: 0 },
        cx: 1,
        cy: 1,
      },
      'Added',
      undefined,
      ctx,
    );
    expect(original.checkSheetCopy()).toBeUndefined();
    const part = original.copiedPart()!;
    const copy = new SheetDrawing(
      undefined,
      NS,
      [],
      new RelationshipIds(['rId1']),
    );
    expect(copy.checkSheetCopy()).toBeUndefined();
    expect(copy.copiedPart()).toBeUndefined();
    const copyContext: DrawingContext = {
      newPart: () => ({
        partName: '/xl/drawings/drawing2.xml',
        target: '../drawings/drawing2.xml',
      }),
    };
    copy.addCopy(part, copyContext);
    expect(copy.isModified).toBe(true);
    expect(copy.list()).toEqual(original.list());
    expect(copy.relationshipChanges().added).toEqual([
      {
        id: 'rId2',
        type: DRAWING_RELATIONSHIP,
        target: '../drawings/drawing2.xml',
      },
    ]);
    expect(copy.drawingElement()).toBe('<drawing r:id="rId2"/>');
    // The image added to the original, not yet written, comes with it.
    expect(copy.image(added)).toEqual(PNG.data);
    expect(copy.image(2)).toBe('/xl/media/image1.png');
    expect(copy.partNames()).toEqual([
      '/xl/drawings/drawing2.xml',
      '/xl/media/image2.png',
    ]);
    const changes = copy.partChanges();
    expect(changes.drawing!.text).toBe(original.partChanges().drawing!.text);
    expect(changes.drawing!.relationships).toEqual([
      { id: 'rId1', type: IMAGE_RELATIONSHIP, target: '../media/image1.png' },
      {
        id: 'rId2',
        type: HYPERLINK,
        target: 'https://example.com',
        targetMode: 'External',
      },
      { id: 'rId3', type: IMAGE_RELATIONSHIP, target: '../media/image2.png' },
    ]);
    expect(changes.images).toEqual([
      ['/xl/media/image2.png', PNG.data, 'image/png'],
    ]);
    // A copy of the copy carries the image on.
    expect(copy.copiedPart()!.images).toEqual(changes.images);
    // Its pictures are its own.
    expect(copy.remove(2)).toBe(true);
    expect(original.list()).toHaveLength(2);
  });

  it('keeps a carried image while another picture still leads to it', () => {
    const copy = new SheetDrawing(undefined, NS, [], new RelationshipIds());
    const image = '/xl/media/image1.png';
    copy.addCopy(
      {
        text: ROOT(twoCell(pic(2, 'rId1')) + twoCell(pic(3, 'rId2'))),
        relationships: [
          {
            relationship: {
              id: 'rId1',
              type: IMAGE_RELATIONSHIP,
              target: '../media/image1.png',
            },
            part: image,
          },
          {
            relationship: {
              id: 'rId2',
              type: IMAGE_RELATIONSHIP,
              target: '../media/image1.png',
            },
            part: image,
          },
          // One no relationship of the copy leads to is dropped.
          {
            relationship: {
              id: 'rId3',
              type: IMAGE_RELATIONSHIP,
              target: '../media/image9.png',
            },
            part: undefined,
          },
        ],
        images: [
          [image, PNG.data, 'image/png'],
          ['/xl/media/image9.png', PNG.data, 'image/png'],
        ],
      },
      {
        newPart: () => ({
          partName: '/xl/drawings/drawing2.xml',
          target: '../drawings/drawing2.xml',
        }),
      },
    );
    expect(copy.partChanges().images).toEqual([[image, PNG.data, 'image/png']]);
    expect(copy.remove(2)).toBe(true);
    expect(copy.image(3)).toEqual(PNG.data);
    expect(copy.partChanges().images).toEqual([[image, PNG.data, 'image/png']]);
    expect(copy.remove(3)).toBe(true);
    expect(copy.partChanges().images).toEqual([]);
  });

  it('removes many copied pictures without rescanning its images', () => {
    const start = cpuMillis();
    const original = new SheetDrawing(undefined, NS, [], sheetIds());
    let n = 0;
    const ctx: DrawingContext = {
      newPart: () => ({
        partName: `/xl/media/image${++n}.png`,
        target: `../media/image${n}.png`,
      }),
    };
    const ids: number[] = [];
    for (let i = 0; i < 8000; i++)
      ids.push(
        original.add(
          PNG,
          {
            kind: 'oneCell',
            from: { col: 1, row: i + 1, colOff: 0, rowOff: 0 },
            cx: 1,
            cy: 1,
          },
          undefined,
          undefined,
          ctx,
        ),
      );
    const copy = new SheetDrawing(undefined, NS, [], new RelationshipIds());
    copy.addCopy(original.copiedPart()!, {
      newPart: () => ({
        partName: '/xl/drawings/drawing2.xml',
        target: '../drawings/drawing2.xml',
      }),
    });
    expect(copy.list()).toHaveLength(8000);
    for (const id of ids) expect(copy.remove(id)).toBe(true);
    expect(copy.partChanges().images).toEqual([]);
    // CPU milliseconds (`cpuMillis`). Rescanning the 8,000 pictures for
    // every removal is what this catches.
    expect(cpuMillis() - start).toBeLessThan(3000);
  });

  it('refuses a drawing it cannot read, linked text or other parts', () => {
    const unread = new SheetDrawing(ELEMENT, NS, [], sheetIds());
    expect(unread.checkSheetCopy()).toMatch(/missing or cannot be read/);
    const linked = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(
            twoCell(
              '<xdr:sp textlink="$A$1"><xdr:nvSpPr><xdr:cNvPr id="2" name="S"/></xdr:nvSpPr></xdr:sp>',
            ),
          ),
        ),
      ],
      sheetIds(),
    );
    expect(linked.checkSheetCopy()).toMatch(/text is linked to cells/);
    const chart = new SheetDrawing(
      ELEMENT,
      NS,
      [
        {
          ...source(ROOT(twoCell(pic(2)))),
          relationships: [
            {
              id: 'rId1',
              type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart',
              target: '../charts/chart1.xml',
            },
          ],
        },
      ],
      sheetIds(),
    );
    expect(chart.checkSheetCopy()).toMatch(
      /chart part of its drawing cannot be read/,
    );
    const control = new SheetDrawing(
      ELEMENT,
      NS,
      [
        {
          ...source(ROOT(twoCell(pic(2)))),
          relationships: [
            {
              id: 'rId1',
              type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/control',
              target: '../ctrlProps/ctrlProp1.xml',
            },
          ],
        },
      ],
      sheetIds(),
    );
    expect(control.checkSheetCopy()).toMatch(
      /relates to other parts \(embedded objects/,
    );
  });

  it('numbers the form control shapes of a copy afresh', () => {
    const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main';
    const shape = (id: number) =>
      `<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Check Box ${id}" hidden="1">` +
      `<a:extLst><a:ext uri="{63B3BB69}"><a14:compatExt xmlns:a14="${A14}" spid="_x0000_s${id}"/></a:ext></a:extLst>` +
      '</xdr:cNvPr><xdr:cNvSpPr/></xdr:nvSpPr></xdr:sp>';
    const drawing = (body: string) =>
      new SheetDrawing(
        ELEMENT,
        NS,
        [source(ROOT(twoCell(pic(2)) + twoCell(body)))],
        sheetIds(),
      );
    const copy = drawing(shape(1025)).copiedPart(new Map([[1025, 2049]]))!;
    expect(copy.text).toContain(
      '<xdr:cNvPr id="2049" name="Check Box 1025" hidden="1">',
    );
    expect(copy.text).toContain('spid="_x0000_s2049"');
    // The picture beside it keeps its own id.
    expect(copy.text).toContain('<xdr:cNvPr id="2" name="Picture 2"');
    // A shape the copy's VML drawing has not got is refused.
    expect(() =>
      drawing(shape(1026)).copiedPart(new Map([[1025, 2049]])),
    ).toThrow(
      /form control shape \(_x0000_s1026\) its VML drawing has not got/,
    );
    // A connector tied to a control follows it to its new id; one tied to
    // the picture beside it stays as written.
    const tied =
      '<xdr:cxnSp><xdr:nvCxnSpPr><xdr:cNvPr id="3" name="Connector 3"/>' +
      '<xdr:cNvCxnSpPr><a:stCxn id="1025" idx="0"/><a:endCxn id="2" idx="2"/>' +
      '</xdr:cNvCxnSpPr></xdr:nvCxnSpPr></xdr:cxnSp>';
    const connected = drawing(shape(1025) + tied).copiedPart(
      new Map([[1025, 2049]]),
    )!;
    expect(connected.text).toContain('<a:stCxn id="2049" idx="0"/>');
    expect(connected.text).toContain('<a:endCxn id="2" idx="2"/>');
    // An id a shape of the drawing already has is taken; the copy's shape
    // gets the next free one, and still names its VML shape.
    const beside = new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(twoCell(pic(2049)) + twoCell(pic('x')) + twoCell(shape(1025))),
        ),
      ],
      sheetIds(),
    ).copiedPart(new Map([[1025, 2049]]))!;
    expect(beside.text).toContain('<xdr:cNvPr id="2050" name="Check Box 1025"');
    expect(beside.text).toContain('spid="_x0000_s2049"');
    expect(beside.text).toContain('<xdr:cNvPr id="2049" name="Picture 2049"');
    // A shape id written with character references reads the same.
    expect(
      drawing(
        shape(1025).replace('_x0000_s1025"/>', '_x0000_&#115;1025"/>'),
      ).copiedPart(new Map([[1025, 2049]]))!.text,
    ).toContain('spid="_x0000_s2049"');
    // A control whose own id does not read still takes a new one; no
    // connector can have named it.
    expect(
      drawing(shape(1025).replace('id="1025"', 'id="x"')).copiedPart(
        new Map([[1025, 2049]]),
      )!.text,
    ).toContain('<xdr:cNvPr id="2049" name="Check Box 1025"');
    // A shape id that does not read is no control shape's.
    expect(
      drawing(shape(1025).replace('_x0000_s1025', '_x0000_sX')).copiedPart(
        new Map(),
      )!.text,
    ).toContain('spid="_x0000_sX"');
    // A drawing with no shape ids at all is copied as it is.
    expect(drawing('')!.copiedPart()!.text).toContain('<xdr:cNvPr id="2"');
  });

  it('takes the chart parts a copy of the sheet needs of its own', () => {
    const CHART =
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart';
    const STYLE =
      'http://schemas.microsoft.com/office/2011/relationships/chartStyle';
    const space = (body = '') =>
      `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">${body}</c:chartSpace>`;
    const drawing = (
      chart: Partial<ChartSource> & { text: string },
      relationships = [
        { id: 'rId1', type: CHART, target: '../charts/chart1.xml' },
        { id: 'rId2', type: CHART, target: '../charts/chart2.xml' },
      ],
    ) =>
      new SheetDrawing(
        ELEMENT,
        NS,
        [
          {
            ...source(ROOT(twoCell(pic(2)))),
            relationships,
            charts: [
              {
                relationshipId: 'rId1',
                partName: '/xl/charts/chart1.xml',
                relationships: [],
                ...chart,
              },
              {
                relationshipId: 'rId2',
                partName: '/xl/charts/chart2.xml',
                text: space(),
                relationships: [],
              },
            ],
          },
        ],
        sheetIds(),
      );
    const fine = drawing({ text: space() });
    expect(fine.checkSheetCopy()).toBeUndefined();
    expect(fine.chartCopies().map((c) => c.partName)).toEqual([
      '/xl/charts/chart1.xml',
      '/xl/charts/chart2.xml',
    ]);
    // Only the charts its relationships still lead to.
    expect(
      drawing({ text: space() }, [
        { id: 'rId1', type: CHART, target: '../charts/chart1.xml' },
      ])
        .chartCopies()
        .map((c) => c.partName),
    ).toEqual(['/xl/charts/chart1.xml']);
    expect(drawing({ text: '<notAChart/>' }).checkSheetCopy()).toMatch(
      /kind xcelljs does not model/,
    );
    expect(
      drawing({
        text: space(
          '<c:externalData xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId1" xmlns:r="urn:r"/>',
        ),
      }).checkSheetCopy(),
    ).toMatch(/holds data in a part of its own/);
    // Its own relationships: a style it can take, a part it cannot.
    expect(
      drawing({
        text: space(),
        relationships: [
          {
            relationship: { id: 'rId1', type: STYLE, target: 'colors1.xml' },
            part: '/xl/charts/colors1.xml',
          },
        ],
      }).checkSheetCopy(),
    ).toBeUndefined();
    for (const own of [
      {
        relationship: { id: 'rId1', type: STYLE, target: '../x.xml' },
        part: undefined,
      },
      {
        relationship: {
          id: 'rId1',
          type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/package',
          target: 'embedded.xlsx',
        },
        part: '/xl/embeddings/embedded.xlsx',
      },
    ])
      expect(
        drawing({ text: space(), relationships: [own] }).checkSheetCopy(),
      ).toMatch(/relates to parts xcelljs does not model/);
  });
});

describe('pictures linked to a file outside the workbook', () => {
  const AWAY = 'file:///pictures/away.png';
  const ASVG = 'http://schemas.microsoft.com/office/drawing/2016/SVG/main';
  const SVG_EXT = '{96DAC541-7B7A-43D3-8B79-37D633B846F1}';
  const svgBlip = (attribute: string) =>
    `<a:extLst><a:ext uri="${SVG_EXT}">` +
    `<asvg:svgBlip xmlns:asvg="${ASVG}" ${attribute}/></a:ext></a:extLst>`;
  const picture = (blip: string) =>
    `<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Away"/></xdr:nvPicPr>` +
    `<xdr:blipFill>${blip}</xdr:blipFill></xdr:pic>`;
  const drawing = (blip: string, targets?: Record<string, string>) =>
    new SheetDrawing(
      ELEMENT,
      NS,
      [
        source(
          ROOT(twoCell(picture(blip))),
          targets ?? { rId1: '/xl/media/image1.png', rId2: AWAY },
        ),
      ],
      sheetIds(),
    );
  const only = (blip: string, targets?: Record<string, string>) =>
    drawing(blip, targets).list()[0];

  it('takes the SVG twin’s link when the raster is held in the file', () => {
    const entry = only(
      `<a:blip xmlns:r="${R}" r:embed="rId1">${svgBlip(`xmlns:r="${R}" r:link="rId2"`)}</a:blip>`,
    );
    expect(entry).toMatchObject({
      partName: '/xl/media/image1.png',
      link: AWAY,
    });
  });

  it('lists one whose only image is the SVG twin', () => {
    const away = only(
      `<a:blip xmlns:r="${R}">${svgBlip(`xmlns:r="${R}" r:link="rId2"`)}</a:blip>`,
    );
    expect(away).toMatchObject({ partName: undefined, link: AWAY });
    const held = only(
      `<a:blip xmlns:r="${R}">${svgBlip(`xmlns:r="${R}" r:embed="rId1"`)}</a:blip>`,
    );
    // Its twin stands in for the picture, so there are bytes to read.
    expect(held).toMatchObject({
      partName: '/xl/media/image1.png',
      link: undefined,
    });
  });

  it('looks past everything that is no SVG twin', () => {
    const entry = only(
      `<a:blip xmlns:r="${R}" r:embed="rId1"><a:alphaModFix/>` +
        `<a:extLst><a:ext uri="{OTHER}"><x:thing xmlns:x="urn:x"/></a:ext>` +
        `<a:ext uri="${SVG_EXT}"><a:srgbClr val="FF0000"/></a:ext></a:extLst></a:blip>`,
    );
    expect(entry).toMatchObject({
      partName: '/xl/media/image1.png',
      link: undefined,
    });
  });

  it('gives no link for one naming a part of the file', () => {
    expect(only(`<a:blip xmlns:r="${R}" r:link="rId1"/>`)).toMatchObject({
      partName: undefined,
      link: undefined,
    });
  });

  it('gives no link for one naming something that is no image', () => {
    const hyperlink = new SheetDrawing(
      ELEMENT,
      NS,
      [
        {
          relationshipId: 'rId1',
          partName: '/xl/drawings/drawing1.xml',
          text: ROOT(
            twoCell(picture(`<a:blip xmlns:r="${R}" r:link="rId2"/>`)),
          ),
          relationships: [
            {
              id: 'rId2',
              type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
              target: 'https://example.com/away.png',
              targetMode: 'External',
            },
          ],
          targets: new Map(),
        },
      ],
      sheetIds(),
    );
    expect(hyperlink.list()[0]).toMatchObject({ link: undefined });
  });
});
