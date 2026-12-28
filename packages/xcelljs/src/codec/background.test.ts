import type { Relationship } from '../opc';

import { describe, expect, it } from 'vitest';

import { SheetBackground } from './background';
import { IMAGE_RELATIONSHIP } from './drawing';
import { NS_MAIN, Spelling } from './namespace';
import { RelationshipIds } from './relationship-ids';

const ns = Spelling.DEFAULT;
const image: Relationship = {
  id: 'rId1',
  type: IMAGE_RELATIONSHIP,
  target: '../media/image1.png',
};

const context = {
  newPart: (_kind: 'drawing' | 'media', extension?: string) => ({
    partName: `/xl/media/image9.${extension}`,
    target: `../media/image9.${extension}`,
  }),
};

function background(
  element: string | undefined,
  relationships: readonly Relationship[] = [],
  taken: readonly string[] = [],
): SheetBackground {
  return new SheetBackground(
    element,
    ns,
    relationships,
    new RelationshipIds(taken),
  );
}

const png = new Uint8Array([1, 2, 3]);

describe('SheetBackground', () => {
  it('reads the part the sheet names, and says when it names none', () => {
    expect(background(undefined).target).toBeUndefined();
    expect(background('<picture/>', [image]).target).toBeUndefined();
    expect(background('<picture r:id="rId1"/>', [image]).target).toBe(
      '../media/image1.png',
    );
    // A relationship the sheet does not have leads nowhere.
    expect(
      background('<picture r:id="rId7"/>', [image]).target,
    ).toBeUndefined();
    expect(background(undefined).isModified).toBe(false);
  });

  it('reads a prefix the element declares itself', () => {
    expect(
      background(`<x:picture xmlns:x="${NS_MAIN}" r:id="rId1"/>`, [image])
        .target,
    ).toBe('../media/image1.png');
  });

  it('writes the element, the relationship and the part', () => {
    const sheet = background(undefined, [], ['rId1']);
    sheet.set({ data: png, type: 'png' }, context);
    expect(sheet.isModified).toBe(true);
    expect(sheet.markup()).toBe('<picture r:id="rId2"/>');
    expect(sheet.target).toBe('../media/image9.png');
    expect(sheet.addedData).toBe(png);
    expect(sheet.relationshipChanges()).toEqual({
      added: [
        { id: 'rId2', type: IMAGE_RELATIONSHIP, target: '../media/image9.png' },
      ],
      removed: new Set(),
    });
    expect(sheet.partChanges()).toEqual({
      images: [['/xl/media/image9.png', png, 'image/png']],
      spare: [],
      orphans: [],
    });
  });

  it('writes the prefix the sheet binds, and declares one where it binds none', () => {
    const bound = new SheetBackground(
      undefined,
      new Spelling('', false, 'rel'),
      [],
      new RelationshipIds([]),
    );
    bound.set({ data: png, type: 'gif' }, context);
    expect(bound.markup()).toBe('<picture rel:id="rId1"/>');

    const loose = new SheetBackground(
      undefined,
      new Spelling('', false, undefined, new Map([['', NS_MAIN]])),
      [],
      new RelationshipIds([]),
    );
    loose.set({ data: png, type: 'gif' }, context);
    expect(loose.markup()).toBe(
      '<picture xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>',
    );
  });

  it('lets go of the one it replaces', () => {
    const sheet = background('<picture r:id="rId1"/>', [image], ['rId1']);
    sheet.set({ data: png, type: 'png' }, context, '/xl/media/image1.png');
    expect(sheet.relationshipChanges().removed).toEqual(new Set(['rId1']));
    expect(sheet.partChanges().orphans).toEqual(['/xl/media/image1.png']);
    // Replacing again drops the one added a moment ago, not the new one.
    // Its bytes are still offered: a copy of this sheet made before the
    // replacement names that part, and the writer keeps what is named.
    sheet.set({ data: png, type: 'gif' }, context, '/xl/media/image9.png');
    expect(sheet.partChanges()).toEqual({
      images: [['/xl/media/image9.gif', png, 'image/gif']],
      spare: [['/xl/media/image9.png', png, 'image/png']],
      orphans: ['/xl/media/image1.png', '/xl/media/image9.png'],
    });
  });

  it('shows a part the package already holds, with no bytes of its own', () => {
    const sheet = background('<picture r:id="rId1"/>', [image], ['rId1']);
    sheet.show(
      '/xl/media/image5.png',
      '../media/image5.png',
      '/xl/media/image1.png',
    );
    expect(sheet.target).toBe('../media/image5.png');
    expect(sheet.addedData).toBeUndefined();
    expect(sheet.partChanges()).toEqual({
      images: [],
      spare: [],
      orphans: ['/xl/media/image1.png'],
    });
    expect(sheet.relationshipChanges().added).toEqual([
      { id: 'rId2', type: IMAGE_RELATIONSHIP, target: '../media/image5.png' },
    ]);
    // Showing the one it already shows changes nothing.
    const again = background('<picture r:id="rId1"/>', [image], ['rId1']);
    again.show('/xl/media/image1.png', '../media/image1.png');
    expect(again.isModified).toBe(false);
  });

  it('takes the background away, and says when there was none', () => {
    const empty = background(undefined);
    expect(empty.remove()).toBe(false);
    expect(empty.isModified).toBe(false);
    const sheet = background('<picture r:id="rId1"/>', [image], ['rId1']);
    expect(sheet.remove('/xl/media/image1.png')).toBe(true);
    expect(sheet.remove()).toBe(false);
    expect(sheet.markup()).toBe('');
    expect(sheet.target).toBeUndefined();
    expect(sheet.addedData).toBeUndefined();
    expect(sheet.relationshipChanges()).toEqual({
      added: [],
      removed: new Set(['rId1']),
    });
    expect(sheet.partChanges()).toEqual({
      images: [],
      spare: [],
      orphans: ['/xl/media/image1.png'],
    });
  });

  it('lets go of nothing it was not told about', () => {
    const sheet = background('<picture r:id="rId1"/>', [image], ['rId1']);
    expect(sheet.remove()).toBe(true);
    expect(sheet.partChanges().orphans).toEqual([]);
  });
});
