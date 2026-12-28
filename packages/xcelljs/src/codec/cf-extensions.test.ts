import { describe, expect, it } from 'vitest';

import {
  MAX_PRIORITY,
  cfExtensionsRefusal,
  cfExtensionsRest,
  cfWrapperHoldings,
  shiftCfExtensions,
} from './cf-extensions';
import { NS_MAIN } from './namespace';

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const XM = 'http://schemas.microsoft.com/office/excel/2006/main';
const MAIN = new Map([['', NS_MAIN]]);
const own = { sheet: 'Data', own: true, order: ['Data', 'Other'] };
const other = { sheet: 'Data', own: false, order: ['Data', 'Other'] };

/** An `<extLst>` as Excel writes one, holding `body` as its conditional formats. */
const extLst = (body: string, rest = '') =>
  `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
  `<x14:conditionalFormattings>${body}</x14:conditionalFormattings>` +
  `</ext>${rest}</extLst>`;

/** One `<x14:conditionalFormatting>` on `sqref`, its rule reading `formulas`. */
const format = (sqref: string, formulas: readonly string[] = []) =>
  `<x14:conditionalFormatting xmlns:xm="${XM}">` +
  '<x14:cfRule type="dataBar" id="{1}"><x14:dataBar>' +
  formulas
    .map((f) => `<x14:cfvo type="formula"><xm:f>${f}</xm:f></x14:cfvo>`)
    .join('') +
  `</x14:dataBar></x14:cfRule><xm:sqref>${sqref}</xm:sqref>` +
  '</x14:conditionalFormatting>';

describe('the Excel 2010 conditional formats of a sheet', () => {
  it('moves each with its cells and what it reads', () => {
    const text = extLst(format('B2:B6 D9', ['$A$2']));
    const moved = shiftCfExtensions(
      text,
      { axis: 'row', at: 1, count: 2 },
      own,
      MAIN,
    );
    expect(moved).toContain('<xm:sqref>B4:B8 D11</xm:sqref>');
    expect(moved).toContain('<xm:f>$A$4</xm:f>');
    // A threshold whose cell is deleted reads nothing, as in Excel.
    expect(
      shiftCfExtensions(text, { axis: 'row', at: 2, count: -1 }, own, MAIN),
    ).toContain('<xm:f>#REF!</xm:f>');
    // Nothing of it moved: the markup as it was written.
    expect(
      shiftCfExtensions(text, { axis: 'row', at: 20, count: 1 }, own, MAIN),
    ).toBe(text);
  });

  it('moves what a rule on another sheet reads, and leaves its cells', () => {
    const text = extLst(format('B2:B6', ['Data!$A$5']));
    const moved = shiftCfExtensions(
      text,
      { axis: 'row', at: 1, count: 1 },
      other,
      MAIN,
    );
    expect(moved).toContain('<xm:sqref>B2:B6</xm:sqref>');
    expect(moved).toContain('<xm:f>Data!$A$6</xm:f>');
    // One reading only its own sheet is left alone altogether.
    expect(
      shiftCfExtensions(
        extLst(format('B2:B6', ['$A$5'])),
        { axis: 'row', at: 1, count: 1 },
        other,
        MAIN,
      ),
    ).toContain('<xm:sqref>B2:B6</xm:sqref>');
  });

  it('drops a format whose cells all go, and the wrappers it leaves empty', () => {
    const text = extLst(format('B2:B3') + format('D9'));
    const edit = { axis: 'row', at: 2, count: -2 } as const;
    const some = shiftCfExtensions(text, edit, own, MAIN);
    expect(some).not.toContain('B2:B3');
    expect(some).toContain('<xm:sqref>D7</xm:sqref>');
    // The last one leaves nothing behind it.
    expect(shiftCfExtensions(extLst(format('B2:B3')), edit, own, MAIN)).toBe(
      '',
    );
    // Anything else written in the extension list is kept all the same.
    expect(
      shiftCfExtensions(
        extLst(
          format('B2:B3'),
          '<ext uri="{other}"><z:meta xmlns:z="urn:z"/></ext>',
        ),
        edit,
        own,
        MAIN,
      ),
    ).toBe(
      '<extLst><ext uri="{other}"><z:meta xmlns:z="urn:z"/></ext></extLst>',
    );
    // So is an attribute of a wrapper's own.
    expect(
      shiftCfExtensions(
        extLst(format('B2:B3')).replace(
          '<x14:conditionalFormattings>',
          '<x14:conditionalFormattings z="1">',
        ),
        edit,
        own,
        MAIN,
      ),
    ).toContain('<x14:conditionalFormattings z="1">');
  });

  it('says what it cannot move', () => {
    const edit = { axis: 'row', at: 1, count: 1 } as const;
    expect(
      cfExtensionsRefusal(extLst(format('B2:B6')), edit, own, MAIN),
    ).toBeUndefined();
    expect(
      cfExtensionsRefusal(extLst(format('nope')), edit, own, MAIN),
    ).toMatch(
      /cells of an Excel 2010 conditional format \(x14\) cannot be read/,
    );
    // A rule spanning sheets cannot be read at all.
    expect(
      cfExtensionsRefusal(
        extLst(format('B2:B6', ['Data:Other!$A$1'])),
        edit,
        own,
        MAIN,
      ),
    ).toMatch(/reference across sheets/);
    // One whose cells would come to read different things splits, with
    // every rule of it in every piece.
    const edge = { axis: 'row', at: 10, count: 1 } as const;
    expect(
      cfExtensionsRefusal(extLst(format('B2:B6', ['A8'])), edge, own, MAIN),
    ).toBeUndefined();
    const two = format('B2:B6', ['A8'])
      .replace(
        '<x14:cfRule type="dataBar" id="{1}">',
        '<x14:cfRule type="dataBar" priority="1" id="{1}">',
      )
      .replace(
        '</x14:cfRule>',
        '</x14:cfRule><x14:cfRule type="dataBar" priority="2" id="{2}"/>',
      );
    expect(cfExtensionsRefusal(extLst(two), edge, own, MAIN)).toBeUndefined();
    // The numbers a piece takes are counted against the highest one a
    // rule can be given: two rules need two, and the last one left is
    // not enough for them.
    expect(
      cfExtensionsRefusal(extLst(two), edge, own, MAIN, MAX_PRIORITY),
    ).toMatch(/would pass the highest a rule can be given/);
    expect(
      cfExtensionsRefusal(extLst(two), edge, own, MAIN, MAX_PRIORITY - 1),
    ).toBeUndefined();
    // A format the edit takes away gives none of its numbers back, so
    // it counts for nothing beside one that splits.
    const gone = format('B22:B23', ['$A$2']).replace(
      '<x14:cfRule type="dataBar" id="{1}">',
      '<x14:cfRule type="dataBar" priority="9" id="{3}">',
    );
    const cut = { axis: 'row', at: 22, count: -2 } as const;
    const splitting = format('D5:D9', ['A20'])
      .replace(
        '<x14:cfRule type="dataBar" id="{1}">',
        '<x14:cfRule type="dataBar" priority="1" id="{1}">',
      )
      .replace(
        '</x14:cfRule>',
        '</x14:cfRule><x14:cfRule type="dataBar" priority="2" id="{2}"/>',
      );
    const beside = extLst(gone + splitting);
    // The one that stays splits in three, so its two rules want four
    // numbers; the one the edit takes away wants none and gives none.
    expect(
      cfExtensionsRefusal(beside, cut, own, MAIN, MAX_PRIORITY - 3),
    ).toBeUndefined();
    expect(
      cfExtensionsRefusal(beside, cut, own, MAIN, MAX_PRIORITY - 2),
    ).toMatch(/would pass the highest a rule can be given/);
    // Nothing splits, so nothing is taken, however far the numbers go.
    expect(
      cfExtensionsRefusal(extLst(two), edit, own, MAIN, MAX_PRIORITY),
    ).toBeUndefined();
    // A rule writing no number of its own is a 2007 rule's twin, which
    // the piece would name a second time under the same id.
    const twin = format('B2:B6', ['A8']).replace(
      '</x14:cfRule>',
      '</x14:cfRule><x14:cfRule type="dataBar" id="{2}"/>',
    );
    expect(cfExtensionsRefusal(extLst(twin), edge, own, MAIN)).toMatch(
      /over B2:B6 would split, which a rule of it written beside a 2007 rule cannot do yet/,
    );
  });

  it('splits a format whose cells come to read different things', () => {
    const text = extLst(format('B2:B6', ['A8']));
    const edge = { axis: 'row', at: 10, count: 1 } as const;
    let next = 6;
    const moved = shiftCfExtensions(text, edge, own, MAIN, () => next++);
    // The piece names the same rule, over the cells that read on.
    expect(
      [...moved.matchAll(/<xm:sqref>([^<]*)</g)].map((one) => one[1]),
    ).toEqual(['B2:B3', 'B4:B6']);
    expect([...moved.matchAll(/<xm:f>([^<]*)</g)].map((one) => one[1])).toEqual(
      ['A8', 'A11'],
    );
    // A rule writing a number of its own takes a new one in the piece.
    const numbered = extLst(
      format('B2:B6', ['A8']).replace(
        '<x14:cfRule type="dataBar" id="{1}">',
        '<x14:cfRule type="dataBar" priority="3" id="{1}">',
      ),
    );
    next = 6;
    expect(
      [
        ...shiftCfExtensions(numbered, edge, own, MAIN, () => next++).matchAll(
          /<x14:cfRule [^>]*priority="(\d+)"/g,
        ),
      ].map((one) => one[1]),
    ).toEqual(['3', '6']);
    // Every rule of a format that splits goes into the piece, each with
    // a number of its own and the id it was written under, as Excel
    // writes them (Excel 16.115, 2026-11-20).
    const several = extLst(
      format('B2:B6', ['A8'])
        .replace(
          '<x14:cfRule type="dataBar" id="{1}">',
          '<x14:cfRule type="dataBar" priority="3" id="{1}">',
        )
        .replace(
          '</x14:cfRule>',
          '</x14:cfRule><x14:cfRule type="cellIs" priority="4" id="{2}">' +
            `<xm:f>Other!$C$1</xm:f></x14:cfRule>`,
        ),
    );
    next = 6;
    const pieces = shiftCfExtensions(several, edge, own, MAIN, () => next++);
    expect(
      [
        ...pieces.matchAll(/<x14:cfRule [^>]*priority="(\d+)" id="(\{\d\})"/g),
      ].map((one) => `${one[2]}p${one[1]}`),
    ).toEqual(['{1}p3', '{2}p4', '{1}p6', '{2}p7']);
    // What the second rule reads is absolute, so the piece reads it too.
    expect(
      [...pieces.matchAll(/<xm:sqref>([^<]*)</g)].map((one) => one[1]),
    ).toEqual(['B2:B3', 'B4:B6']);
    expect(
      [...pieces.matchAll(/<xm:f>([^<]*)</g)].map((one) => one[1]),
    ).toEqual(['A8', 'Other!$C$1', 'A11', 'Other!$C$1']);
    // The numbers go by the ones the rules already have, not by where
    // they are written: the piece keeps the order they apply in, as
    // Excel keeps it.
    const reversed = extLst(
      format('B2:B6', ['A8'])
        .replace(
          '<x14:cfRule type="dataBar" id="{1}">',
          '<x14:cfRule type="dataBar" priority="4" id="{1}">',
        )
        .replace(
          '</x14:cfRule>',
          '</x14:cfRule><x14:cfRule type="cellIs" priority="2" id="{2}">' +
            '<xm:f>Other!$C$1</xm:f></x14:cfRule>',
        ),
    );
    next = 6;
    expect(
      [
        ...shiftCfExtensions(reversed, edge, own, MAIN, () => next++).matchAll(
          /<x14:cfRule [^>]*priority="(\d+)" id="(\{\d\})"/g,
        ),
      ].map((one) => `${one[2]}p${one[1]}`),
    ).toEqual(['{1}p4', '{2}p2', '{1}p7', '{2}p6']);
    // Asked for none, the piece takes the first number.
    expect(shiftCfExtensions(numbered, edge, own, MAIN)).toContain(
      'priority="1"',
    );
    // A threshold reading the same cell from either piece stays as it is.
    expect(
      [
        ...shiftCfExtensions(
          extLst(format('B2:B6', ['A8', '$Z$1'])),
          edge,
          own,
          MAIN,
        ).matchAll(/<xm:f>([^<]*)</g),
      ].map((one) => one[1]),
    ).toEqual(['A8', '$Z$1', 'A11', '$Z$1']);
  });

  it('leaves what it is not written to move', () => {
    const edit = { axis: 'row', at: 1, count: 1 } as const;
    // A format with cells of its own and a threshold on another sheet:
    // the cells move, the threshold is read where it was written.
    const away = shiftCfExtensions(
      extLst(format('B2:B6', ['Other!$A$1'])),
      edit,
      own,
      MAIN,
    );
    expect(away).toContain('<xm:sqref>B3:B7</xm:sqref>');
    expect(away).toContain('<xm:f>Other!$A$1</xm:f>');
    // Something else inside the wrapper is no conditional format of the
    // sheet's, and one with no cells named is on none.
    const odd = extLst(
      '<z:meta xmlns:z="urn:z"/>' +
        `<x14:conditionalFormatting xmlns:xm="${XM}"><x14:cfRule type="dataBar" id="{2}"/></x14:conditionalFormatting>`,
    );
    expect(shiftCfExtensions(odd, edit, own, MAIN)).toBe(odd);
    expect(cfExtensionsRest(odd, MAIN)).toBe(odd);
  });

  it('keeps a wrapper that holds more than the formats', () => {
    const edit = { axis: 'row', at: 2, count: -2 } as const;
    // An extension list with an attribute of its own stays.
    const named = extLst(format('B2:B3')).replace('<extLst>', '<extLst z="1">');
    expect(shiftCfExtensions(named, edit, own, MAIN)).toBe(
      '<extLst z="1"></extLst>',
    );
    // So does an extension that is not the one Excel writes them in.
    const alien = extLst(format('B2:B3')).replace(
      '{78C0D931-6437-407d-A8EE-F0AAD7539E65}',
      '{00000000-0000-0000-0000-000000000000}',
    );
    const left = shiftCfExtensions(alien, edit, own, MAIN);
    expect(left).toContain('{00000000-0000-0000-0000-000000000000}');
    expect(left).not.toContain('x14:conditionalFormattings');
  });

  it('refuses an edit that would write away what it cannot write again', () => {
    const z = '<z:meta xmlns:z="urn:z"/>';
    const of = (markup: string, at = 1, count = 1) =>
      cfExtensionsRefusal(markup, { axis: 'row', at, count }, own, MAIN);
    // The cells and the thresholds are written again from their text.
    expect(of(extLst(format('B2:B6', [`${z}$A$2`])))).toMatch(
      /holds elements xcelljs does not model, which the edit would lose/,
    );
    expect(
      of(extLst(format('B2:B6').replace('<xm:sqref>', `<xm:sqref>${z}`))),
    ).toMatch(/would lose/);
    // Dropped whole, the format takes them with it.
    expect(of(extLst(format('B2:B3', [`${z}$A$2`])), 2, -2)).toMatch(
      /would lose/,
    );
    // A piece after the first writes its own cells and thresholds, so
    // what they hold is read for every piece, not only the first.
    const splitting = extLst(format('B2:B6', [`${z}A8`]));
    expect(of(splitting, 10)).toMatch(
      /holds elements xcelljs does not model, which the edit would lose/,
    );
    expect(
      shiftCfExtensions(
        splitting,
        { axis: 'row', at: 10, count: 1 },
        own,
        MAIN,
      ),
    ).toContain(`${z}A8`);
    // Nothing of it written again: nothing of it to lose.
    expect(of(extLst(format('B2:B6', [`${z}$A$2`])), 20)).toBeUndefined();
    expect(
      shiftCfExtensions(
        extLst(format('B2:B6', [`${z}$A$2`])),
        { axis: 'row', at: 20, count: 1 },
        own,
        MAIN,
      ),
    ).toContain(z);
  });

  it('tells what is left of the extension list to judge', () => {
    const rest = cfExtensionsRest(
      extLst(
        format('B2:B6', ['$A$2']),
        `<ext uri="{sparkline}"><x14:sparklineGroups xmlns:x14="${X14}">` +
          `<xm:sqref xmlns:xm="${XM}">C1</xm:sqref></x14:sparklineGroups></ext>`,
      ),
      MAIN,
    );
    expect(rest).not.toContain('B2:B6');
    expect(rest).not.toContain('$A$2');
    expect(rest).toContain('C1');
  });
});

describe('what the wrappers hold beside the conditional formats', () => {
  const wrap = (inside: string) =>
    `<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}">` +
    `<x14:conditionalFormattings>${inside}` +
    '</x14:conditionalFormattings></ext></extLst>';
  const one =
    `<x14:conditionalFormatting xmlns:xm="${XM}">` +
    '<x14:cfRule type="iconSet" priority="2" id="{1}"/>' +
    '<xm:sqref>C1:C9</xm:sqref></x14:conditionalFormatting>';

  it('says no for the plain shapes', () => {
    expect(cfWrapperHoldings(wrap(one), MAIN)).toBe(false);
    expect(cfWrapperHoldings(wrap(`\n  ${one}\n `), MAIN)).toBe(false);
    expect(cfWrapperHoldings(wrap(''), MAIN)).toBe(false);
  });

  it('says yes for a comment, wherever it sits', () => {
    expect(cfWrapperHoldings(wrap(`<!--c-->${one}`), MAIN)).toBe(true);
    expect(cfWrapperHoldings(wrap(`${one}<!--c-->`), MAIN)).toBe(true);
    expect(cfWrapperHoldings(wrap(`${one}<!--c-->${one}`), MAIN)).toBe(true);
    expect(
      cfWrapperHoldings(wrap(one).replace('<ext ', '<!--e--><ext '), MAIN),
    ).toBe(true);
    expect(
      cfWrapperHoldings(
        wrap(one).replace(
          '<x14:conditionalFormattings>',
          '<!--g--><x14:conditionalFormattings>',
        ),
        MAIN,
      ),
    ).toBe(true);
  });

  it('leaves another extension of the sheet out of it', () => {
    const other =
      '<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" ' +
      `xmlns:x14="${X14}"><!--s--><x14:sparklineGroups/></ext>`;
    expect(
      cfWrapperHoldings(
        wrap(one).replace('</extLst>', `${other}</extLst>`),
        MAIN,
      ),
    ).toBe(false);
  });
});
