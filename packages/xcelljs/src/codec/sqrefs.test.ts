import { describe, expect, it } from 'vitest';

import { NS_MAIN } from './namespace';
import { copySqrefs, shiftSqrefs, sqrefsRefusal } from './sqrefs';

const bindings = new Map([['', NS_MAIN]]);
const protect = (sqref: string) =>
  `<protectedRanges><protectedRange sqref="${sqref}" name="R1"/></protectedRanges>`;
const ignore = (sqref: string) =>
  `<ignoredErrors><ignoredError sqref="${sqref}" numberStoredAsText="1"/></ignoredErrors>`;

describe('protected ranges and ignored errors following an edit', () => {
  it('moves every range of every child', () => {
    expect(
      shiftSqrefs(
        protect('A2:B4 D6'),
        { axis: 'row', at: 1, count: 1 },
        bindings,
        true,
      ),
    ).toBe(protect('A3:B5 D7'));
    expect(
      shiftSqrefs(
        ignore('A2:B4 D6'),
        { axis: 'col', at: 1, count: 1 },
        bindings,
        false,
      ),
    ).toBe(ignore('B2:C4 E6'));
    // Nothing of it moved: the markup as it was.
    const below = protect('A2:B4');
    expect(
      shiftSqrefs(below, { axis: 'row', at: 9, count: 1 }, bindings, true),
    ).toBe(below);
  });

  it('covers the cells an insert makes only where Excel covers them', () => {
    // A protected range takes them in; an ignored error splits around them.
    expect(
      shiftSqrefs(
        protect('A2:B4'),
        { axis: 'row', at: 3, count: 1 },
        bindings,
        true,
      ),
    ).toBe(protect('A2:B5'));
    expect(
      shiftSqrefs(
        ignore('A2:B4'),
        { axis: 'row', at: 3, count: 1 },
        bindings,
        false,
      ),
    ).toBe(ignore('A2:B2 A4:B5'));
    expect(
      shiftSqrefs(
        ignore('A2:B4'),
        { axis: 'col', at: 2, count: 1 },
        bindings,
        false,
      ),
    ).toBe(ignore('A2:A4 C2:C4'));
    // A delete needs no splitting either way.
    expect(
      shiftSqrefs(
        ignore('A2:B4'),
        { axis: 'row', at: 3, count: -1 },
        bindings,
        false,
      ),
    ).toBe(ignore('A2:B3'));
  });

  it('drops a child left naming no cell, and the element with its last one', () => {
    expect(
      shiftSqrefs(
        '<ignoredErrors><ignoredError sqref="A2:B4" numberStoredAsText="1"/>' +
          '<ignoredError sqref="F10" formula="1"/></ignoredErrors>',
        { axis: 'row', at: 2, count: -3 },
        bindings,
        false,
      ),
    ).toBe(
      '<ignoredErrors><ignoredError sqref="F7" formula="1"/></ignoredErrors>',
    );
    expect(
      shiftSqrefs(
        protect('A2:B4'),
        { axis: 'row', at: 2, count: -3 },
        bindings,
        true,
      ),
    ).toBe('');
    // One holding or carrying anything else keeps it, as a breaks element does.
    expect(
      shiftSqrefs(
        '<protectedRanges><protectedRange sqref="A2:B4"/>' +
          '<x:meta xmlns:x="urn:x"/></protectedRanges>',
        { axis: 'row', at: 2, count: -3 },
        bindings,
        true,
      ),
    ).toBe('<protectedRanges><x:meta xmlns:x="urn:x"/></protectedRanges>');
    expect(
      shiftSqrefs(
        `<protectedRanges xmlns:x="urn:x" x:meta="keep"><protectedRange sqref="A2:B4"/></protectedRanges>`,
        { axis: 'row', at: 2, count: -3 },
        bindings,
        true,
      ),
    ).toBe('<protectedRanges xmlns:x="urn:x" x:meta="keep"></protectedRanges>');
  });

  it('leaves a child of another namespace alone', () => {
    const foreign =
      '<protectedRanges><x:item xmlns:x="urn:x" sqref="A2:B4"/>' +
      '<protectedRange sqref="A2:B4" name="R1"/></protectedRanges>';
    expect(
      shiftSqrefs(foreign, { axis: 'row', at: 2, count: -3 }, bindings, true),
    ).toBe(
      '<protectedRanges><x:item xmlns:x="urn:x" sqref="A2:B4"/></protectedRanges>',
    );
  });

  it('names the copied cells again where the copies land', () => {
    const band = { top: 2, bottom: 3, left: 1, right: 16384 };
    expect(copySqrefs(protect('A2:B4 D6'), band, 10, 0, bindings)).toBe(
      protect('A2:B4 D6 A12:B13'),
    );
    // Nothing of it on the copied rows: the markup as it was.
    expect(copySqrefs(protect('D6'), band, 10, 0, bindings)).toBe(
      protect('D6'),
    );
  });

  it('says why it cannot follow an edit', () => {
    expect(sqrefsRefusal(protect('A2:B4 D6'), bindings)).toBeUndefined();
    // A child naming no cells at all is none to read.
    expect(
      sqrefsRefusal('<ignoredErrors><ignoredError/></ignoredErrors>', bindings),
    ).toBeUndefined();
    expect(sqrefsRefusal(protect('A2:B4 D'), bindings)).toMatch(
      /cells cannot be read/,
    );
    // A fallback of markup compatibility holds children of its own, which
    // would be left where they are written.
    expect(
      sqrefsRefusal(
        '<protectedRanges><mc:AlternateContent xmlns:mc="urn:mc"><mc:Fallback>' +
          '<protectedRange sqref="A2:B4"/></mc:Fallback></mc:AlternateContent>' +
          '</protectedRanges>',
        bindings,
      ),
    ).toMatch(/does not model/);
  });
});
