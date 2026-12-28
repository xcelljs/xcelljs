import { describe, expect, it } from 'vitest';

import { COMMENTS_RELATIONSHIP } from './comments';
import { NS_MAIN, NS_RELATIONSHIPS, Spelling } from './namespace';
import { type NoteContext, type NoteSources, SheetNotes } from './notes';
import { RelationshipIds } from './relationship-ids';
import { PLAIN_BOX, VML_RELATIONSHIP } from './vml';

const V = 'urn:schemas-microsoft-com:vml';
const O = 'urn:schemas-microsoft-com:office:office';
const X = 'urn:schemas-microsoft-com:office:excel';
const NS = Spelling.DEFAULT;
const text = (value: string) => ({ kind: 'string' as const, value });

const COMMENTS = (body: string) =>
  `<comments xmlns="${NS_MAIN}"><authors><author>Kim</author></authors><commentList>${body}</commentList></comments>`;
const VML = (body: string) =>
  `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${X}"><o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>${body}</xml>`;
const SHAPE = (row: number, col: number, visible = '') =>
  `<v:shape id="_x0000_s${1025 + row}"><x:ClientData ObjectType="Note">${visible}<x:Row>${row}</x:Row><x:Column>${col}</x:Column></x:ClientData></v:shape>`;
const LEGACY = '<legacyDrawing r:id="rId2"/>';

function sources(
  comments?: string,
  vml?: string,
  threaded = false,
): NoteSources {
  return {
    ...(comments === undefined
      ? {}
      : {
          comments: {
            relationshipId: 'rId1',
            partName: '/xl/comments1.xml',
            text: comments,
          },
        }),
    drawings:
      vml === undefined
        ? []
        : [
            {
              relationshipId: 'rId9',
              partName: '/xl/other.vml',
              text: VML(''),
            },
            {
              relationshipId: 'rId2',
              partName: '/xl/drawings/vmlDrawing1.vml',
              text: vml,
            },
          ],
    threaded,
  };
}

function context(): NoteContext & { blocks: number } {
  let n = 0;
  const ctx = {
    blocks: 1,
    newPart: (kind: 'comments' | 'vml') => {
      n++;
      const partName =
        kind === 'comments'
          ? `/xl/comments${n}.xml`
          : `/xl/drawings/vmlDrawing${n}.vml`;
      return { partName, target: `..${partName.slice(3)}` };
    },
    allocateBlock: () => ++ctx.blocks,
  };
  return ctx;
}

describe('a sheet’s notes', () => {
  it('reads notes from the comments part and their boxes from the drawing', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS(
          '<comment ref="A1" authorId="0"><text><t>a</t></text></comment><comment ref="B2" authorId="0"/>',
        ),
        VML(SHAPE(0, 0, '<x:Visible/>')),
      ),
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(notes.get(1, 1)).toEqual({
      text: text('a'),
      author: 'Kim',
      visible: true,
      // The shape writes neither `WithCells` flag, so the box follows
      // its cell both ways.
      box: {
        movesWithCells: true,
        sizesWithCells: true,
        inset: undefined,
        insetMode: undefined,
        locked: undefined,
        lockText: undefined,
      },
    });
    // A note without a box is hidden.
    expect(notes.get(2, 2)?.visible).toBe(false);
    expect(notes.get(3, 3)).toBeUndefined();
    expect(
      notes.list().map(([row, col, note]) => [row, col, note.visible]),
    ).toEqual([
      [1, 1, true],
      [2, 2, false],
    ]);
    expect(notes.partNames()).toEqual([
      '/xl/comments1.xml',
      '/xl/drawings/vmlDrawing1.vml',
    ]);
    expect(notes.isModified).toBe(false);
    expect(notes.legacyDrawing()).toBeUndefined();
    expect(notes.partChanges()).toEqual({ written: [], removed: [] });
  });

  it('has no notes without parts', () => {
    const notes = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(),
    );
    expect(notes.get(1, 1)).toBeUndefined();
    expect(notes.list()).toEqual([]);
    expect(notes.remove(1, 1)).toBe(false);
    expect(notes.partNames()).toEqual([]);
  });

  it('moves nothing, and refuses nothing, without notes', () => {
    const notes = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(),
    );
    const edit = { axis: 'row', at: 1, count: 1 } as const;
    expect(notes.checkShift(edit)).toBeUndefined();
    notes.shift(edit);
    expect(notes.isModified).toBe(false);
    // Notes it cannot change cannot move either.
    const threaded = new SheetNotes(
      LEGACY,
      NS,
      sources(COMMENTS(''), VML(''), true),
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(threaded.checkShift(edit)).toMatch(/threaded comments/);
    // Threaded comments alone (no classic notes) are refused too.
    const only = new SheetNotes(
      undefined,
      NS,
      sources(undefined, undefined, true),
      new RelationshipIds(),
    );
    expect(only.checkShift(edit)).toMatch(/threaded comments/);
  });

  it('refuses moving a note shape whose position holds markup', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS(
          '<comment ref="B3" authorId="0"><text><t>a</t></text></comment>',
        ),
        VML(
          '<v:shape id="_x0000_s1027"><x:ClientData ObjectType="Note"><x:Row>2<z:meta xmlns:z="urn:z"/></x:Row><x:Column>1</x:Column></x:ClientData></v:shape>',
        ),
      ),
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(notes.checkShift({ axis: 'row', at: 1, count: 1 })).toMatch(
      /position of the note shape on B3 holds markup/,
    );
    // Rows below it, or deleting it whole, do not rewrite it.
    expect(notes.checkShift({ axis: 'row', at: 10, count: 1 })).toBeUndefined();
    expect(notes.checkShift({ axis: 'row', at: 3, count: -1 })).toBeUndefined();
    expect(notes.checkShift({ axis: 'col', at: 1, count: 1 })).toMatch(
      /holds markup/,
    );
  });

  it('creates the parts, relationships and <legacyDrawing> for the first note', () => {
    const ctx = context();
    const notes = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(['rId1']),
    );
    notes.set(2, 3, { text: text('hi'), author: 'Lee' }, ctx);
    notes.set(2, 3, { text: text('again') }, ctx);
    expect(notes.get(2, 3)).toEqual({
      text: text('again'),
      author: 'Lee',
      visible: false,
      box: PLAIN_BOX,
    });
    expect(notes.relationshipChanges()).toEqual({
      added: [
        { id: 'rId2', type: COMMENTS_RELATIONSHIP, target: '../comments1.xml' },
        {
          id: 'rId3',
          type: VML_RELATIONSHIP,
          target: '../drawings/vmlDrawing2.vml',
        },
      ],
      removed: new Set(),
    });
    expect(notes.legacyDrawing()).toBe('<legacyDrawing r:id="rId3"/>');
    const { written } = notes.partChanges();
    expect(written.map(([name, , type]) => [name, type])).toEqual([
      [
        '/xl/comments1.xml',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
      ],
      [
        '/xl/drawings/vmlDrawing2.vml',
        'application/vnd.openxmlformats-officedocument.vmlDrawing',
      ],
    ]);
    expect(written[1]![1]).toContain('data="2"');
    expect(notes.isModified).toBe(true);
  });

  it('writes <legacyDrawing> with the bindings in effect', () => {
    const ns = new Spelling('x', false, undefined, new Map([['x', NS_MAIN]]));
    const notes = new SheetNotes(
      undefined,
      ns,
      sources(),
      new RelationshipIds(),
    );
    notes.set(1, 1, { text: text('a') }, context());
    expect(notes.legacyDrawing()).toBe(
      `<x:legacyDrawing xmlns:r="${NS_RELATIONSHIPS}" r:id="rId2"/>`,
    );
  });

  it('keeps a shown note shown unless told otherwise', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS('<comment ref="A1" authorId="0"/>'),
        VML(SHAPE(0, 0, '<x:Visible/>')),
      ),
      new RelationshipIds(['rId1', 'rId2']),
    );
    const ctx = context();
    notes.set(1, 1, { text: text('b') }, ctx);
    expect(notes.get(1, 1)?.visible).toBe(true);
    notes.set(1, 1, { text: text('b'), visible: false }, ctx);
    expect(notes.get(1, 1)?.visible).toBe(false);
    // The drawing is reused: no new relationship.
    expect(notes.relationshipChanges().added).toEqual([]);
    expect(notes.legacyDrawing()).toBeUndefined();
  });

  it('puts notes into a drawing of form controls, and keeps it when they go', () => {
    const control =
      '<v:shape id="_x0000_s1100"><x:ClientData ObjectType="Checkbox"/></v:shape>';
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(undefined, VML(control)),
      new RelationshipIds(['rId2']),
    );
    const ctx = context();
    notes.set(1, 1, { text: text('a') }, ctx);
    expect(notes.relationshipChanges().added.map((r) => r.type)).toEqual([
      COMMENTS_RELATIONSHIP,
    ]);
    notes.remove(1, 1);
    expect(notes.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId1']),
    });
    expect(notes.legacyDrawing()).toBeUndefined();
    const { written, removed } = notes.partChanges();
    expect(removed).toEqual(['/xl/comments1.xml']);
    expect(written[0]![1]).toBe(VML(control));
  });

  it('removes the parts with the last note', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS(
          '<comment ref="A1" authorId="0"/><comment ref="B1" authorId="0"/>',
        ),
        VML(SHAPE(0, 0) + SHAPE(0, 1)),
      ),
      new RelationshipIds(['rId1', 'rId2']),
    );
    expect(notes.remove(1, 1)).toBe(true);
    expect(notes.partChanges().removed).toEqual([]);
    expect(notes.remove(1, 2)).toBe(true);
    expect(notes.relationshipChanges().removed).toEqual(
      new Set(['rId1', 'rId2']),
    );
    expect(notes.partChanges()).toEqual({
      written: [],
      removed: ['/xl/comments1.xml', '/xl/drawings/vmlDrawing1.vml'],
    });
    expect(notes.legacyDrawing()).toBe('');
    expect(notes.partNames()).toEqual([]);
    // Adding again creates parts; a part name taken again is not removed.
    notes.set(1, 1, { text: text('back') }, context());
    expect(notes.partChanges().removed).toEqual([
      '/xl/drawings/vmlDrawing1.vml',
    ]);
    expect(notes.partNames()).toEqual([
      '/xl/comments1.xml',
      '/xl/drawings/vmlDrawing2.vml',
    ]);
  });

  it('drops a removed new part’s relationship instead of removing it', () => {
    const notes = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(),
    );
    notes.set(1, 1, { text: text('a') }, context());
    notes.remove(1, 1);
    expect(notes.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId1', 'rId2']),
    });
  });

  it.each([
    [
      'threaded comments',
      () =>
        new SheetNotes(
          undefined,
          NS,
          sources(undefined, undefined, true),
          new RelationshipIds(),
        ),
      /threaded comments/,
    ],
    [
      'an unreadable comments part',
      () =>
        new SheetNotes(
          LEGACY,
          NS,
          sources('<comments', VML('')),
          new RelationshipIds(),
        ),
      /comments part cannot be read/,
    ],
    [
      'a missing drawing',
      () =>
        new SheetNotes(
          LEGACY,
          NS,
          sources(COMMENTS('')),
          new RelationshipIds(),
        ),
      /VML drawing is missing/,
    ],
    [
      'a drawing that is not well-formed',
      () =>
        new SheetNotes(
          LEGACY,
          NS,
          sources(COMMENTS(''), '<xml><br></xml>'),
          new RelationshipIds(),
        ),
      /VML drawing is missing or cannot be read/,
    ],
    [
      'no <legacyDrawing>',
      () =>
        new SheetNotes(
          undefined,
          NS,
          sources(COMMENTS('<comment ref="A1" authorId="0"/>')),
          new RelationshipIds(),
        ),
      /no VML drawing/,
    ],
    [
      'Strict OOXML',
      () =>
        new SheetNotes(
          undefined,
          new Spelling('', true, undefined),
          sources(),
          new RelationshipIds(),
        ),
      /Strict/,
    ],
  ])('refuses changes on a sheet with %s', (_, make, error) => {
    const notes = make();
    expect(() => notes.set(1, 1, { text: text('a') }, context())).toThrow(
      error,
    );
  });

  it('refuses removing from a read-only sheet, but reads it', () => {
    const notes = new SheetNotes(
      undefined,
      NS,
      sources(COMMENTS('<comment ref="A1" authorId="0"/>'), undefined, true),
      new RelationshipIds(),
    );
    expect(notes.get(1, 1)?.author).toBe('Kim');
    expect(notes.remove(2, 2)).toBe(false);
    expect(() => notes.remove(1, 1)).toThrow(/cannot change notes/);
  });
});

describe('copying notes', () => {
  it('copies notes, read or added, with their shapes', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS(
          '<comment ref="B3" authorId="0"><text><t>b</t></text></comment>' +
            '<comment ref="C3" authorId="0"><text><t>no shape</t></text></comment>',
        ),
        VML(
          '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:Anchor>2, 15, 1, 10, 4, 15, 5, 4</x:Anchor><x:Visible/><x:Row>2</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>',
        ),
      ),
      new RelationshipIds(['rId1', 'rId2', 'rId9']),
    );
    const ctx = context();
    notes.set(3, 4, { text: text('d') }, ctx);
    expect(notes.checkCopy([])).toBeUndefined();
    expect(notes.checkCopy([{ row: 3, col: 2 }])).toBeUndefined();
    notes.copy([], ctx);
    expect(notes.isModified).toBe(true);
    notes.copy(
      [2, 3, 4].map((col) => ({ from: { row: 3, col }, to: { row: 7, col } })),
      ctx,
    );
    expect(notes.list().map(([r, c, n]) => [r, c, n.visible])).toEqual([
      [3, 2, true],
      [3, 3, false],
      [3, 4, false],
      [7, 2, true],
      [7, 3, false],
      [7, 4, false],
    ]);
    const vml = notes
      .partChanges()
      .written.find(([name]) => name.endsWith('.vml'))![1];
    // Every shape has an id of its own; a note without one gets none.
    expect([...vml.matchAll(/id="(_x0000_s\d+)"/g)].map((m) => m[1])).toEqual([
      '_x0000_s1025',
      '_x0000_s1026',
      '_x0000_s1027',
      '_x0000_s1028',
    ]);
    expect(vml).toContain('<x:Row>6</x:Row><x:Column>3</x:Column>');
  });

  it('refuses copying on a read-only sheet or a shape it cannot copy', () => {
    const readOnly = new SheetNotes(
      undefined,
      NS,
      sources(COMMENTS('<comment ref="A1" authorId="0"/>'), undefined, true),
      new RelationshipIds(),
    );
    expect(readOnly.checkCopy([{ row: 1, col: 1 }])).toMatch(/threaded/);
    const marked = new SheetNotes(
      LEGACY,
      NS,
      sources(COMMENTS('<comment ref="A1" authorId="0"/>'), VML(SHAPE(0, 0))),
      new RelationshipIds(),
    );
    expect(marked.checkCopy([{ row: 1, col: 1 }])).toMatch(/no anchor/);
  });
});

describe('copying the sheet', () => {
  it('gives a copy of the sheet the notes, with parts of its own', () => {
    const notes = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS(
          '<comment ref="B3" authorId="0"><text><t>b</t></text></comment>',
        ),
        VML(SHAPE(2, 1, '<x:Visible/>')),
      ),
      new RelationshipIds(['rId1', 'rId2', 'rId9']),
    );
    const ctx = context();
    notes.set(5, 1, { text: text('added'), author: 'Lee' }, ctx);
    expect(notes.checkSheetCopy()).toBeUndefined();
    const parts = notes.copiedParts(ctx.allocateBlock)!;
    expect(ctx.blocks).toBe(2);
    const copy = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(['rId1']),
    );
    copy.addCopy(parts, context());
    expect(copy.isModified).toBe(true);
    expect(copy.list()).toEqual(notes.list());
    expect(copy.relationshipChanges().added).toEqual([
      { id: 'rId2', type: COMMENTS_RELATIONSHIP, target: '../comments1.xml' },
      {
        id: 'rId3',
        type: VML_RELATIONSHIP,
        target: '../drawings/vmlDrawing2.vml',
      },
    ]);
    expect(copy.legacyDrawing()).toBe('<legacyDrawing r:id="rId3"/>');
    // Written though unchanged since: the parts are new.
    const written = copy.partChanges().written;
    expect(written.map(([name]) => name)).toEqual([
      '/xl/comments1.xml',
      '/xl/drawings/vmlDrawing2.vml',
    ]);
    expect(written[1]![1]).toContain('data="2"');
    expect(written[1]![1]).toContain('id="_x0000_s2049"');
  });

  it('copies nothing without notes, and refuses notes it cannot copy', () => {
    const none = new SheetNotes(
      undefined,
      NS,
      sources(),
      new RelationshipIds(),
    );
    expect(none.checkSheetCopy()).toBeUndefined();
    expect(none.copiedParts(() => 1)).toBeUndefined();
    // A drawing of form controls alone (no notes, no comments part) is
    // copied, so the copy's controls have shapes of their own.
    const controls = new SheetNotes(
      LEGACY,
      NS,
      sources(
        undefined,
        VML(
          '<v:rect id="_x0000_s1030"><x:ClientData ObjectType="Drop">' +
            '<x:FmlaLink>Data!$C$3</x:FmlaLink></x:ClientData></v:rect>',
        ),
      ),
      new RelationshipIds(),
    );
    expect(controls.checkSheetCopy()).toBeUndefined();
    const copy = controls.copiedParts(
      () => 2,
      (formula) => formula.replace('Data!', "'Data (2)'!"),
    )!;
    expect(copy.comments).toBeUndefined();
    expect(copy.drawing).toContain('<v:rect id="_x0000_s2049">');
    expect(copy.drawing).toContain(`<x:FmlaLink>'Data (2)'!$C$3</x:FmlaLink>`);
    expect([...copy.shapeIds]).toEqual([[1030, 2049]]);
    // Without a rename the links stay as written.
    expect(controls.copiedParts(() => 3)!.drawing).toContain(
      '<x:FmlaLink>Data!$C$3</x:FmlaLink>',
    );
    // An empty drawing alone is left behind.
    const empty = new SheetNotes(
      LEGACY,
      NS,
      sources(undefined, VML('')),
      new RelationshipIds(),
    );
    expect(empty.checkSheetCopy()).toBeUndefined();
    expect(empty.copiedParts(() => 1)).toBeUndefined();
    const shapesOnly = new SheetNotes(
      LEGACY,
      NS,
      sources(undefined, VML(SHAPE(0, 0))),
      new RelationshipIds(),
    );
    expect(shapesOnly.checkSheetCopy()).toMatch(
      /note shape on A1 without a note/,
    );
    // One shape without its note is enough.
    const partly = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS('<comment ref="A1" authorId="0"/>'),
        VML(SHAPE(0, 0) + SHAPE(0, 1)),
      ),
      new RelationshipIds(),
    );
    expect(partly.checkSheetCopy()).toMatch(/note shape on B1 without a note/);
    // Notes it cannot read are refused, not taken for none.
    for (const vml of [undefined, VML('')]) {
      const unread = new SheetNotes(
        vml && LEGACY,
        NS,
        sources('<notComments/>', vml),
        new RelationshipIds(),
      );
      expect(unread.checkSheetCopy()).toMatch(/comments part cannot be read/);
    }
    const lost = new SheetNotes(LEGACY, NS, sources(), new RelationshipIds());
    expect(lost.checkSheetCopy()).toMatch(/VML drawing is missing/);
    const threaded = new SheetNotes(
      undefined,
      NS,
      sources(COMMENTS('<comment ref="A1" authorId="0"/>'), undefined, true),
      new RelationshipIds(),
    );
    expect(threaded.checkSheetCopy()).toMatch(/threaded/);
    const others = new SheetNotes(
      LEGACY,
      NS,
      sources(
        COMMENTS('<comment ref="A1" authorId="0"/>'),
        VML(`${SHAPE(0, 0)}<v:shape id="_x0000_s1026"/>`),
      ),
      new RelationshipIds(),
    );
    expect(others.checkSheetCopy()).toMatch(/shapes xcelljs does not model/);
  });
});
