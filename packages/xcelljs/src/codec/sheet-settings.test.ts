import { describe, expect, it } from 'vitest';

import { NS_MAIN, Spelling } from './namespace';
import {
  readAutoFilter,
  readOutlineSummary,
  readTabColor,
  writeAutoFilter,
  writeOutlineSummary,
  writeTabColor,
} from './sheet-settings';

const ns = Spelling.DEFAULT;
const x = new Spelling('x', false, 'r');

describe('namespace redeclarations', () => {
  const hiding = 'xmlns="urn:other"';
  it('writes the outline summary under a redeclared default namespace', () => {
    const pr = writeOutlineSummary(`<sheetPr ${hiding}/>`, ns, {
      below: false,
      right: true,
    });
    expect(pr).toBe(
      `<sheetPr ${hiding}><outlinePr xmlns="${NS_MAIN}" summaryBelow="0" summaryRight="1"/></sheetPr>`,
    );
  });
});

describe('autofilter', () => {
  it('reads and writes the range', () => {
    expect(readAutoFilter(undefined)).toBeUndefined();
    expect(
      readAutoFilter(
        '<autoFilter ref="A1:C9"><filterColumn colId="0"/></autoFilter>',
      ),
    ).toBe('A1:C9');
    expect(writeAutoFilter(undefined, x, 'A1:B2')).toBe(
      '<x:autoFilter ref="A1:B2"/>',
    );
    expect(writeAutoFilter('<autoFilter ref="A1:B2"/>', ns, undefined)).toBe(
      '',
    );
  });

  it('keeps the criteria when the range does not change', () => {
    // Only a new range has to clear the filter's criteria and its sort:
    // over the same cells they still line up, and setting a filter to
    // what it already is must not throw them away.
    const markup =
      '<autoFilter ref="A1:C9"><filterColumn colId="0"/><sortState ref="A2:C9"/></autoFilter>';
    expect(writeAutoFilter(markup, ns, 'A1:C9')).toBe(markup);
    // A file may name the same cells with `$`, as Excel and ExcelJS do.
    const absolute = markup.replace('ref="A1:C9"', 'ref="$A$1:$C$9"');
    expect(writeAutoFilter(absolute, ns, 'A1:C9')).toBe(absolute);
    // A reference that names no cells, or none at all, is no match: the
    // criteria go, as they do for any other change of range.
    for (const [ref, written] of [
      ['ref="nope"', '<autoFilter ref="A1:C9"></autoFilter>'],
      ['', '<autoFilter ref="A1:C9" ></autoFilter>'],
    ])
      expect(
        writeAutoFilter(markup.replace('ref="A1:C9"', ref!), ns, 'A1:C9'),
      ).toBe(written);
  });

  it('keeps unmodelled attributes and children when the range changes', () => {
    expect(
      writeAutoFilter(
        '<autoFilter ref="A1:C9" xmlns:z="urn:z" z:k="v"><filterColumn colId="0"/><sortState ref="A2:C9"/><z:x/><extLst/></autoFilter>',
        ns,
        'A1:D20',
      ),
    ).toBe(
      '<autoFilter ref="A1:D20" xmlns:z="urn:z" z:k="v"><z:x/><extLst/></autoFilter>',
    );
    expect(
      writeAutoFilter('<autoFilter ref="A1:C9" z:k="v"/>', ns, 'B2:C3'),
    ).toBe('<autoFilter ref="B2:C3" z:k="v"/>');
  });
});

describe('outline summary position', () => {
  it('reads Excel’s defaults when nothing is written', () => {
    expect(readOutlineSummary(undefined, ns)).toEqual({
      below: true,
      right: true,
    });
    expect(readOutlineSummary('<sheetPr/>', ns)).toEqual({
      below: true,
      right: true,
    });
    expect(
      readOutlineSummary(
        '<sheetPr><outlinePr summaryBelow="0" summaryRight="1"/></sheetPr>',
        ns,
      ),
    ).toEqual({ below: false, right: true });
  });

  it('sets the attributes and keeps everything else', () => {
    const off = { below: false, right: false };
    expect(writeOutlineSummary(undefined, x, off)).toBe(
      '<x:sheetPr><x:outlinePr summaryBelow="0" summaryRight="0"/></x:sheetPr>',
    );
    expect(
      writeOutlineSummary(
        '<sheetPr codeName="S"><outlinePr applyStyles="1" summaryBelow="1"/></sheetPr>',
        ns,
        off,
      ),
    ).toBe(
      '<sheetPr codeName="S"><outlinePr applyStyles="1" summaryBelow="0" summaryRight="0"/></sheetPr>',
    );
    expect(
      writeOutlineSummary(
        '<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>',
        ns,
        off,
      ),
    ).toBe(
      '<sheetPr><tabColor rgb="FFFF0000"/><outlinePr summaryBelow="0" summaryRight="0"/><pageSetUpPr fitToPage="1"/></sheetPr>',
    );
    expect(
      writeOutlineSummary(
        '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>',
        ns,
        off,
      ),
    ).toBe(
      '<sheetPr><outlinePr summaryBelow="0" summaryRight="0"/><pageSetUpPr fitToPage="1"/></sheetPr>',
    );
    expect(writeOutlineSummary('<sheetPr codeName="S"/>', ns, off)).toBe(
      '<sheetPr codeName="S"><outlinePr summaryBelow="0" summaryRight="0"/></sheetPr>',
    );
  });
});

describe('tab colour', () => {
  it('reads the colour the sheet names', () => {
    expect(readTabColor(undefined, ns)).toBeUndefined();
    expect(readTabColor('<sheetPr codeName="S"/>', ns)).toBeUndefined();
    expect(
      readTabColor('<sheetPr><tabColor theme="4" tint="0.4"/></sheetPr>', ns),
    ).toEqual({ theme: 4, tint: 0.4 });
    expect(
      readTabColor('<x:sheetPr><x:tabColor rgb="ffff0000"/></x:sheetPr>', x),
    ).toEqual({ rgb: 'FFFF0000' });
  });

  it('writes it before the other children of sheetPr', () => {
    expect(writeTabColor(undefined, x, { rgb: 'FFFF0000' })).toBe(
      '<x:sheetPr><x:tabColor rgb="FFFF0000"/></x:sheetPr>',
    );
    expect(
      writeTabColor(
        '<sheetPr codeName="S"><pageSetUpPr fitToPage="1"/></sheetPr>',
        ns,
        { auto: true },
      ),
    ).toBe(
      '<sheetPr codeName="S"><tabColor auto="1"/><pageSetUpPr fitToPage="1"/></sheetPr>',
    );
  });

  it('writes a colour that is not automatic as such', () => {
    expect(writeTabColor(undefined, ns, { auto: false, theme: 1 })).toBe(
      '<sheetPr><tabColor auto="0" theme="1"/></sheetPr>',
    );
  });

  it('replaces the whole colour, so the old one leaves nothing behind', () => {
    expect(
      writeTabColor(
        '<sheetPr><tabColor rgb="FFFF0000" tint="0.5"/></sheetPr>',
        ns,
        {
          theme: 1,
        },
      ),
    ).toBe('<sheetPr><tabColor theme="1"/></sheetPr>');
  });

  it('takes the colour away, and sheetPr with it when nothing is left', () => {
    expect(
      writeTabColor(
        '<sheetPr><tabColor rgb="FFFF0000"/></sheetPr>',
        ns,
        undefined,
      ),
    ).toBe('');
    expect(writeTabColor(undefined, ns, undefined)).toBe('');
    expect(
      writeTabColor(
        '<sheetPr codeName="S"><tabColor rgb="FFFF0000"/></sheetPr>',
        ns,
        undefined,
      ),
      // The tags the file wrote stay as they are, empty.
    ).toBe('<sheetPr codeName="S"></sheetPr>');
    expect(
      writeTabColor(
        '<sheetPr><tabColor rgb="FFFF0000"/><pageSetUpPr fitToPage="1"/></sheetPr>',
        ns,
        undefined,
      ),
    ).toBe('<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>');
  });

  it('takes a colour away whose element declared its own prefix', () => {
    // The declaration is there for the element's own name, so it does
    // not keep an emptied `<tabColor>` alive — one left behind would
    // read back as the automatic colour, not as no colour at all.
    expect(
      writeTabColor(
        `<sheetPr><s:tabColor xmlns:s="${NS_MAIN}" rgb="FFFF0000"/></sheetPr>`,
        ns,
        undefined,
      ),
    ).toBe('');
    // One that says something else of its own stays.
    expect(
      writeTabColor(
        '<sheetPr><tabColor rgb="FFFF0000" mc:Ignorable="x"/></sheetPr>',
        ns,
        undefined,
      ),
    ).toBe('<sheetPr><tabColor mc:Ignorable="x"/></sheetPr>');
  });

  it('keeps a sheetPr that still says something of its own', () => {
    expect(
      writeTabColor(
        '<sheetPr><!--why--><tabColor rgb="FFFF0000"/></sheetPr>',
        ns,
        undefined,
      ),
    ).toBe('<sheetPr><!--why--></sheetPr>');
  });
});
