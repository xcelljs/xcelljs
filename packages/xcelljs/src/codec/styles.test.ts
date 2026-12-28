import { describe, expect, it } from 'vitest';

import { assertNamespacesBound } from '../testing/namespaces';
import { SpreadsheetError } from '../util/errors';
import { splice } from '../xml';
import { outline } from './outline';
import { withElementAttributes } from './style-xml';
import {
  StylesPart,
  appendChildren,
  appendToSection,
  setAttribute,
} from './styles';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const sheet = (body: string, open = `<styleSheet xmlns="${NS}">`) =>
  `${open}${body}</styleSheet>`;
const BASIC =
  '<fonts count="1"><font><sz val="11"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
  '<borders count="1"><border/></borders>' +
  '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>';

describe('styles', () => {
  it('inserts a missing section in schema order', () => {
    const styles = StylesPart.parse(
      '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<fonts count="1"><font/></fonts><fills count="1"><fill><patternFill/></fill></fills>' +
        '<borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs></styleSheet>',
    );
    const index = styles.intern({
      ...styles.resolve(0),
      numberFormat: '0.000',
    });
    expect(index).toBe(1);
    const xml = styles.serialize()!;
    expect(xml).toMatch(
      /^<styleSheet[^>]*><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"\/><\/numFmts><fonts/,
    );
    expect(xml).toContain(
      '<cellXfs count="2"><xf/><xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></cellXfs>',
    );
  });

  it('uses built-in number format ids and avoids existing custom ids', () => {
    const styles = StylesPart.parse(
      '<x:styleSheet xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
        '<x:numFmts count="1"><x:numFmt numFmtId="170" formatCode="0.0"/></x:numFmts>' +
        '<x:fonts count="1"><x:font/></x:fonts><x:fills count="1"><x:fill/></x:fills>' +
        '<x:borders count="1"><x:border/></x:borders><x:cellXfs count="1"><x:xf/></x:cellXfs></x:styleSheet>',
    );
    const base = styles.resolve(0);
    expect(
      styles.cellFormat(styles.intern({ ...base, numberFormat: '0.00%' }))!
        .numFmtId,
    ).toBe(10);
    expect(
      styles.cellFormat(styles.intern({ ...base, numberFormat: '0.0' }))!
        .numFmtId,
    ).toBe(170);
    expect(
      styles.cellFormat(styles.intern({ ...base, numberFormat: '#,##0.000' }))!
        .numFmtId,
    ).toBe(171);
    expect(styles.serialize()).toContain(
      '<x:numFmt numFmtId="171" formatCode="#,##0.000"/></x:numFmts>',
    );
  });

  it('rejects a root that is not <styleSheet>', () => {
    expect(() => StylesPart.parse(`<sst xmlns="${NS}"/>`)).toThrow(
      SpreadsheetError,
    );
  });

  it('reads number formats, skipping malformed entries', () => {
    const styles = StylesPart.parse(
      sheet(
        '<numFmts count="4"><numFmt numFmtId="164" formatCode="0.0"/>' +
          '<numFmt numFmtId="x" formatCode="0"/><numFmt numFmtId="165"/><other/></numFmts>' +
          '<numFmts count="1"><numFmt numFmtId="200" formatCode="ignored"/></numFmts>' +
          '<e:ext xmlns:e="urn:e"/>' +
          BASIC,
      ),
    );
    expect([...styles.numberFormats]).toEqual([[164, '0.0']]);
    expect(styles.numberFormatCode(164)).toBe('0.0');
    expect(styles.numberFormatCode(14)).toBe('mm-dd-yy');
    expect(styles.numberFormatCode(99)).toBe('General');
    expect(styles.formatCount).toBe(1);
    expect(styles.cellFormat(0)).toEqual({
      numFmtId: 0,
      fontId: 0,
      fillId: 0,
      borderId: 0,
      xfId: 0,
    });
    expect(styles.cellFormat(5)).toBeUndefined();
  });

  it('interns to the first of duplicated records in the file', () => {
    const styles = StylesPart.parse(
      sheet(
        BASIC.replace(
          '<fonts count="1"><font><sz val="11"/></font></fonts>',
          '<fonts count="2"><font><b/></font><font><b/></font></fonts>',
        ),
      ),
    );
    expect(styles.intern({ ...styles.resolve(0), font: { bold: true } })).toBe(
      0,
    );
    expect(styles.isModified).toBe(false);
  });

  it('freezes loaded and interned records', () => {
    const styles = StylesPart.parse(sheet(BASIC));
    const style = styles.resolve(0);
    expect(Object.isFrozen(style)).toBe(true);
    expect(Object.isFrozen(style.font)).toBe(true);
    const index = styles.intern({ ...style, font: { bold: true } });
    expect(Object.isFrozen(styles.resolve(index).font)).toBe(true);
  });

  it('resolves out-of-range indexes like 0 and fills in missing tables', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font><b/></font></fonts>' +
          '<cellXfs count="1"><xf numFmtId="10" fontId="0" fillId="3" borderId="2">' +
          '<alignment horizontal="right"/><protection locked="0"/></xf></cellXfs>',
      ),
    );
    const expected = {
      numberFormat: '0.00%',
      font: { bold: true },
      fill: { type: 'pattern', pattern: 'none' },
      border: {},
      alignment: { horizontal: 'right' },
      protection: { locked: false },
    };
    expect(styles.resolve(0)).toEqual(expected);
    expect(styles.resolve(7)).toEqual(expected);

    const empty = StylesPart.parse(`<styleSheet xmlns="${NS}"/>`);
    expect(empty.resolve(0)).toEqual({
      numberFormat: 'General',
      font: {},
      fill: { type: 'pattern', pattern: 'none' },
      border: {},
    });
  });

  it('caches isDateFormat for existing records only', () => {
    const styles = StylesPart.parse(
      sheet(
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd"/></numFmts>' +
          BASIC.replace(
            '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
            '<cellXfs count="3"><xf/><xf numFmtId="164"/><xf numFmtId="22"/></cellXfs>',
          ),
      ),
    );
    expect(styles.isDateFormat(0)).toBe(false);
    expect(styles.isDateFormat(1)).toBe(true);
    expect(styles.isDateFormat(1)).toBe(true);
    expect(styles.isDateFormat(2)).toBe(true);
    // Index 3 does not exist yet; once a date format is appended there,
    // isDateFormat must see it.
    expect(styles.isDateFormat(3)).toBe(false);
    const index = styles.intern({
      ...styles.resolve(0),
      numberFormat: 'mm-dd-yy',
    });
    expect(index).toBe(3);
    expect(styles.isDateFormat(3)).toBe(true);
  });

  it('interns with a base, carrying xfId, quotePrefix and extra over', () => {
    const styles = StylesPart.parse(
      sheet(
        BASIC.replace(
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>',
          '<cellXfs count="2"><xf/><xf xfId="2" quotePrefix="1"><extLst><ext/></extLst></xf></cellXfs>',
        ),
      ),
    );
    const base = styles.resolve(1);
    const index = styles.intern(
      {
        ...base,
        font: { bold: true },
        fill: {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { rgb: 'FFFF0000' },
        },
        border: { left: { style: 'thin' } },
        alignment: { wrapText: true },
        protection: { hidden: true },
      },
      1,
    );
    expect(index).toBe(2);
    expect(styles.cellFormat(2)).toEqual({
      numFmtId: 0,
      fontId: 1,
      fillId: 1,
      borderId: 1,
      xfId: 2,
      alignment: { wrapText: true },
      protection: { hidden: true },
      applyFont: true,
      applyFill: true,
      applyBorder: true,
      applyAlignment: true,
      applyProtection: true,
      quotePrefix: true,
      extra: '<extLst><ext/></extLst>',
    });
    // Same content again is found, not appended.
    expect(
      styles.intern(
        {
          ...base,
          font: { bold: true },
          fill: {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { rgb: 'FFFF0000' },
          },
          border: { left: { style: 'thin' } },
          alignment: { wrapText: true },
          protection: { hidden: true },
        },
        1,
      ),
    ).toBe(2);
    expect(styles.serialize()).toBe(
      sheet(
        '<fonts count="2"><font><sz val="11"/></font><font><b/></font></fonts>' +
          '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
          '<fill><patternFill patternType="solid"><fgColor rgb="FFFF0000"/></patternFill></fill></fills>' +
          '<borders count="2"><border/><border><left style="thin"/><right/><top/><bottom/><diagonal/></border></borders>' +
          '<cellXfs count="3"><xf/><xf xfId="2" quotePrefix="1"><extLst><ext/></extLst></xf>' +
          '<xf numFmtId="0" fontId="1" fillId="1" borderId="1" xfId="2" quotePrefix="1" ' +
          'applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1" applyProtection="1">' +
          '<alignment wrapText="1"/><protection hidden="1"/><extLst><ext/></extLst></xf></cellXfs>',
      ),
    );
  });

  it('drops empty alignment/protection and ignores an out-of-range base', () => {
    const styles = StylesPart.parse(sheet(BASIC));
    const index = styles.intern(
      {
        ...styles.resolve(0),
        alignment: {},
        protection: {},
        numberFormat: '0',
      },
      9,
    );
    expect(styles.cellFormat(index)).toEqual({
      numFmtId: 1,
      fontId: 0,
      fillId: 0,
      borderId: 0,
      xfId: 0,
      applyNumberFormat: true,
    });
  });

  it('interning an existing style changes nothing', () => {
    const text = sheet(BASIC);
    const styles = StylesPart.parse(text);
    expect(styles.intern(styles.resolve(0), 0)).toBe(0);
    expect(styles.isModified).toBe(false);
    expect(styles.serialize()).toBeUndefined();
    expect(styles.text()).toBe(text);
  });

  it('text() returns the new text after a change', () => {
    const styles = StylesPart.parse(sheet(BASIC));
    styles.intern({ ...styles.resolve(0), font: { italic: true } });
    expect(styles.text()).toBe(styles.serialize());
    expect(styles.text()).toContain(
      '<fonts count="2"><font><sz val="11"/></font><font><i/></font></fonts>',
    );
  });

  it('skips a built-in id that the file redefines and picks ids above all existing', () => {
    const styles = StylesPart.parse(
      sheet(
        '<numFmts count="2"><numFmt numFmtId="2" formatCode="0.000"/>' +
          '<numFmt numFmtId="300" formatCode="#"/></numFmts>' +
          BASIC,
      ),
    );
    const base = styles.resolve(0);
    // Built-in 2 is "0.00" but the file uses id 2 for "0.000".
    const a = styles.intern({ ...base, numberFormat: '0.00' });
    expect(styles.cellFormat(a)!.numFmtId).toBe(301);
    const b = styles.intern({ ...base, numberFormat: '0.000' });
    expect(styles.cellFormat(b)!.numFmtId).toBe(2);
    expect(styles.serialize()).toContain(
      '<numFmts count="3"><numFmt numFmtId="2" formatCode="0.000"/>' +
        '<numFmt numFmtId="300" formatCode="#"/><numFmt numFmtId="301" formatCode="0.00"/></numFmts>',
    );
  });

  it('escapes format codes', () => {
    const styles = StylesPart.parse(sheet(BASIC));
    styles.intern({ ...styles.resolve(0), numberFormat: '"a&b"0' });
    expect(styles.serialize()).toContain(
      '<numFmts count="1"><numFmt numFmtId="164" formatCode="&quot;a&amp;b&quot;0"/></numFmts>',
    );
  });

  it('appends to self-closing sections and creates missing ones at the end', () => {
    const styles = StylesPart.parse(
      `<x:styleSheet xmlns:x="${NS}"><x:fonts count="0"/><x:fills /></x:styleSheet>`,
    );
    styles.intern({
      numberFormat: '0.0',
      font: { bold: true },
      fill: { type: 'pattern', pattern: 'none' },
      border: {},
    });
    expect(styles.serialize()).toBe(
      `<x:styleSheet xmlns:x="${NS}">` +
        '<x:numFmts count="1"><x:numFmt numFmtId="164" formatCode="0.0"/></x:numFmts>' +
        '<x:fonts count="1"><x:font><x:b/></x:font></x:fonts>' +
        '<x:fills count="1"><x:fill><x:patternFill patternType="none"/></x:fill></x:fills>' +
        '<x:borders count="1"><x:border><x:left/><x:right/><x:top/><x:bottom/><x:diagonal/></x:border></x:borders>' +
        '<x:cellXfs count="1"><x:xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/></x:cellXfs>' +
        '</x:styleSheet>',
    );
  });

  it('inserts a missing section before the next later one', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills>' +
          '<borders count="1"><border/></borders><cellStyles count="0"/><dxfs count="0"/>',
      ),
    );
    styles.intern(styles.resolve(0));
    expect(styles.serialize()).toBe(
      sheet(
        '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills>' +
          '<borders count="1"><border/></borders>' +
          '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
          '<cellStyles count="0"/><dxfs count="0"/>',
      ),
    );
  });

  it('creates a minimal part', () => {
    const styles = StylesPart.create();
    expect(styles.isModified).toBe(false);
    expect(styles.formatCount).toBe(1);
    expect(styles.resolve(0)).toEqual({
      numberFormat: 'General',
      font: { size: 11, name: 'Calibri', family: 2 },
      fill: { type: 'pattern', pattern: 'none' },
      border: { left: {}, right: {}, top: {}, bottom: {}, diagonal: {} },
    });
    expect(styles.text()).toMatch(/^<\?xml[^>]*\?>\s*<styleSheet /);
  });
});

describe('section helpers', () => {
  const node = (xml: string) => outline(xml, 0);

  it('appendToSection sets the count and appends before the end tag', () => {
    const xml = '<a count="1"><b/></a>';
    expect(splice(xml, appendToSection(xml, node(xml), '<b/>', 2))).toBe(
      '<a count="2"><b/><b/></a>',
    );
  });

  it('appendToSection expands a self-closing section and uses a custom attribute', () => {
    const xml = '<sst count="0" uniqueCount="0" />';
    expect(
      splice(xml, appendToSection(xml, node(xml), '<si/>', 1, 'uniqueCount')),
    ).toBe('<sst count="0" uniqueCount="1"><si/></sst>');
  });

  it('appendChildren handles open and self-closing elements', () => {
    const open = '<x:a k="v"><b/></x:a>';
    expect(splice(open, appendChildren(open, node(open), '<c/>'))).toBe(
      '<x:a k="v"><b/><c/></x:a>',
    );
    const closed = '<x:a k="v" />';
    expect(splice(closed, appendChildren(closed, node(closed), '<c/>'))).toBe(
      '<x:a k="v"><c/></x:a>',
    );
  });

  it('setAttribute replaces or adds a value', () => {
    expect(setAttribute('<a b = \'1\' c="2">', 'b', '3')).toBe(
      '<a b = "3" c="2">',
    );
    expect(setAttribute('<a>', 'b', 'x"y')).toBe('<a b="x&quot;y">');
    expect(setAttribute('<a c="1"/>', 'b', '2')).toBe('<a c="1" b="2"/>');
    expect(setAttribute('<a ab="1"/>', 'b', '2')).toBe('<a ab="1" b="2"/>');
    expect(setAttribute('<a x:b="1"/>', 'x:b', '2')).toBe('<a x:b="2"/>');
    expect(setAttribute('<a xb="1"/>', 'x.b', '2')).toBe('<a xb="1" x.b="2"/>');
  });
});

describe('interning keeps what the caller did not change', () => {
  const twins =
    '<fonts count="2"><font><sz val="11"/></font><font><sz val="11"/></font></fonts>' +
    '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>' +
    '<xf numFmtId="27" fontId="1" fillId="0" borderId="0" applyNumberFormat="1"/></cellXfs>';

  it('keeps a locale-specific built-in number format id (Korean date, 27)', () => {
    const styles = StylesPart.parse(sheet(twins));
    const base = styles.resolve(1);
    const bold = styles.intern(
      { ...base, font: { ...base.font, bold: true } },
      1,
    );
    expect(styles.cellFormat(bold)!.numFmtId).toBe(27);
    expect(styles.isDateFormat(bold)).toBe(true);
  });

  it('keeps the base record ids of untouched parts even when an equal record exists earlier', () => {
    const styles = StylesPart.parse(sheet(twins));
    const base = styles.resolve(1);
    const wrapped = styles.intern(
      { ...base, alignment: { wrapText: true } },
      1,
    );
    expect(styles.cellFormat(wrapped)).toMatchObject({
      numFmtId: 27,
      fontId: 1,
    });
  });

  it('interns a changed number format normally', () => {
    const styles = StylesPart.parse(sheet(twins));
    const percent = styles.intern(
      { ...styles.resolve(1), numberFormat: '0%' },
      1,
    );
    expect(styles.cellFormat(percent)!.numFmtId).toBe(9);
  });
});

describe('default font', () => {
  it('replaces font 0 in place and nothing else', () => {
    const text = sheet(
      '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><b/><sz val="11"/><name val="Calibri"/></font></fonts>' +
        '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs><extLst><keep/></extLst>',
    );
    const styles = StylesPart.parse(text);
    expect(styles.defaultFont).toEqual({ size: 11, name: 'Calibri' });
    styles.setDefaultFont({ size: 10, name: '맑은 고딕' });
    expect(styles.isModified).toBe(true);
    expect(styles.resolve(0).font).toEqual({ size: 10, name: '맑은 고딕' });
    expect(Object.isFrozen(styles.defaultFont)).toBe(true);
    expect(styles.serialize()).toBe(
      text.replace(
        '<font><sz val="11"/><name val="Calibri"/></font>',
        '<font><sz val="10"/><name val="맑은 고딕"/></font>',
      ),
    );
  });

  it('keeps interning consistent after the replacement', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="2"><font><sz val="11"/></font><font><sz val="10"/></font></fonts><fills count="1"><fill/></fills>' +
          '<borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs>',
      ),
    );
    styles.setDefaultFont({ size: 10 });
    const base = styles.resolve(0);
    // {sz 10} now lives at index 0 (and still at 1); {sz 11} no longer exists.
    expect(
      styles.cellFormat(styles.intern({ ...base, font: { size: 10 } }))!.fontId,
    ).toBe(0);
    expect(
      styles.cellFormat(styles.intern({ ...base, font: { size: 11 } }))!.fontId,
    ).toBe(2);
  });

  it('adds font 0 when the file has no fonts', () => {
    const styles = StylesPart.parse(
      sheet('<cellXfs count="1"><xf/></cellXfs>'),
    );
    expect(styles.defaultFont).toEqual({});
    styles.setDefaultFont({ name: 'Arial' });
    expect(styles.serialize()).toContain(
      '<fonts count="1"><font><name val="Arial"/></font></fonts>',
    );
  });
});

describe('review fa8d2c2: default font and namespaces', () => {
  const nsFonts = (font: string) =>
    sheet(
      `<fonts count="1">${font}</fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs>`,
    );

  it('keeps a font’s namespaced children valid when the default font is replaced', () => {
    const styles = StylesPart.parse(
      nsFonts('<font xmlns:z="urn:z"><sz val="11"/><z:keep/></font>'),
    );
    styles.setDefaultFont({ ...styles.defaultFont, name: 'Arial' });
    const xml = assertNamespacesBound(styles.serialize()!);
    expect(xml).toContain(
      '<font xmlns:z="urn:z"><sz val="11"/><name val="Arial"/><z:keep xmlns:z="urn:z"/></font>',
    );
  });

  it('keeps them valid in a record derived from that font', () => {
    const styles = StylesPart.parse(
      nsFonts('<font xmlns:z="urn:z"><sz val="11"/><z:keep/></font>'),
    );
    const base = styles.resolve(0);
    styles.intern({ ...base, font: { ...base.font, bold: true } }, 0);
    assertNamespacesBound(styles.serialize()!);
  });

  it('updates an appended font 0 when the file had no fonts', () => {
    const styles = StylesPart.parse(
      sheet('<cellXfs count="1"><xf/></cellXfs>'),
    );
    styles.setDefaultFont({ name: 'Arial' });
    styles.setDefaultFont({ name: 'Arial', size: 12 });
    expect(styles.serialize()).toContain(
      '<fonts count="1"><font><sz val="12"/><name val="Arial"/></font></fonts>',
    );
  });

  it('leaves everything unchanged when a default font is rejected', () => {
    const styles = StylesPart.parse(nsFonts('<font><sz val="11"/></font>'));
    expect(() => styles.setDefaultFont({ name: 'bad\u0001name' })).toThrow(
      /cannot be written to XML/,
    );
    expect(styles.defaultFont).toEqual({ size: 11 });
    expect(styles.isModified).toBe(false);
    const base = styles.resolve(0);
    expect(styles.intern({ ...base, font: { size: 11, bold: true } })).toBe(1);
    expect(() => styles.serialize()).not.toThrow();
  });
});

describe('record element attributes (mc:Ignorable and friends) are kept', () => {
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const withMc = (fonts: string, rest = '') =>
    sheet(
      `<fonts count="1">${fonts}</fonts><fills count="1"><fill/></fills>` +
        `<borders count="1"><border xmlns:z="urn:z" mc:Ignorable="z" z:future="1" diagonalUp="1"/></borders>` +
        `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:hint="2" xmlns:z="urn:z"/></cellXfs>${rest}`,
      `<styleSheet xmlns="${NS}" xmlns:mc="${MC}">`,
    );
  const FONT =
    '<font xmlns:z="urn:z" mc:Ignorable="z"><sz val="11"/><z:glow/></font>';

  it('on the replaced default font', () => {
    const styles = StylesPart.parse(withMc(FONT));
    styles.setDefaultFont({ ...styles.defaultFont, name: 'Arial' });
    const xml = assertNamespacesBound(styles.serialize()!);
    expect(xml).toContain(
      '<font xmlns:z="urn:z" mc:Ignorable="z"><sz val="11"/><name val="Arial"/>',
    );
  });

  it('on fonts, borders and cell formats derived from a record', () => {
    const styles = StylesPart.parse(withMc(FONT));
    const base = styles.resolve(0);
    styles.intern(
      {
        ...base,
        font: { ...base.font, bold: true },
        border: { ...base.border, left: { style: 'thin' } },
      },
      0,
    );
    const xml = assertNamespacesBound(styles.serialize()!);
    expect(xml).toContain(
      '<font xmlns:z="urn:z" mc:Ignorable="z"><b/><sz val="11"/>',
    );
    expect(xml).toMatch(
      /<border diagonalUp="1" xmlns:z="urn:z" mc:Ignorable="z" z:future="1"><left style="thin"\/>/,
    );
    expect(xml).toMatch(
      /<xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="0"[^>]* z:hint="2" xmlns:z="urn:z"\/>/,
    );
  });

  it('never duplicates an attribute the regenerated markup already has', () => {
    expect(
      withElementAttributes('<font><b/></font>', [
        { name: 'xmlns:z', value: 'u' },
      ]),
    ).toBe('<font xmlns:z="u"><b/></font>');
    expect(
      withElementAttributes('<xf a="1>0"  />', [
        { name: 'a', value: '2' },
        { name: 'b', value: '3' },
      ]),
    ).toBe('<xf a="1>0" b="3"  />');
    expect(
      withElementAttributes('<xf numFmtId="1"/>', [
        { name: 'numFmtId', value: '9' },
        { name: 'a', value: 'b' },
      ]),
    ).toBe('<xf numFmtId="1" a="b"/>');
  });
});

describe('review 3886d80: element attributes across edits and interning', () => {
  const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
  const open = `<styleSheet xmlns="${NS}" xmlns:mc="${MC}" xmlns:z="urn:z">`;

  it('keeps them through consecutive derivations', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font mc:Ignorable="z" z:x="1"><sz val="11"/></font></fonts><fills count="1"><fill/></fills>' +
          '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:hint="h"/></cellXfs>',
        open,
      ),
    );
    const bold = styles.intern(
      { ...styles.resolve(0), font: { size: 11, bold: true } },
      0,
    );
    const both = styles.intern(
      { ...styles.resolve(bold), font: { size: 11, bold: true, italic: true } },
      bold,
    );
    const xml = assertNamespacesBound(styles.serialize()!);
    expect(xml).toContain(
      '<font mc:Ignorable="z" z:x="1"><b/><sz val="11"/></font>',
    );
    expect(xml).toContain(
      '<font mc:Ignorable="z" z:x="1"><b/><i/><sz val="11"/></font>',
    );
    expect(xml.match(/z:hint="h"/g)).toHaveLength(3);
    expect(styles.cellFormat(both)!.fontId).toBe(2);
  });

  it('keeps records that differ only in them apart', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
          '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:hint="first"/>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:hint="second"/></cellXfs>',
        open,
      ),
    );
    const a = styles.intern(
      { ...styles.resolve(0), font: { size: 11, bold: true } },
      0,
    );
    const b = styles.intern(
      { ...styles.resolve(1), font: { size: 11, bold: true } },
      1,
    );
    expect(a).not.toBe(b);
    const xml = styles.serialize()!;
    expect(xml).toContain(
      'fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" z:hint="first"/>',
    );
    expect(xml).toContain(
      'fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1" z:hint="second"/>',
    );
    // And the same derivation again reuses each one.
    expect(
      styles.intern(
        { ...styles.resolve(1), font: { size: 11, bold: true } },
        1,
      ),
    ).toBe(b);
  });
});

describe('deriving from a cell format that points at missing records', () => {
  it('starts the derived records without element attributes', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
          '<cellXfs count="1"><xf numFmtId="0" fontId="7" fillId="7" borderId="7"/></cellXfs>',
      ),
    );
    const base = styles.resolve(0);
    const derived = styles.intern(
      {
        ...base,
        font: { bold: true },
        fill: { type: 'pattern', pattern: 'solid' },
        border: { left: { style: 'thin' } },
      },
      0,
    );
    expect(styles.cellFormat(derived)).toMatchObject({
      fontId: 1,
      fillId: 1,
      borderId: 1,
    });
  });
});

describe('review 83d3ffd: attribute values cannot make keys collide', () => {
  it('keeps formats apart when one value contains what looks like another attribute', () => {
    const styles = StylesPart.parse(
      sheet(
        '<fonts count="1"><font><sz val="11"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
          '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:a="one&quot; z:b=&quot;two"/>' +
          '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" z:a="one" z:b="two"/></cellXfs>',
        `<styleSheet xmlns="${NS}" xmlns:z="urn:z">`,
      ),
    );
    const first = styles.intern(
      { ...styles.resolve(0), font: { size: 11, bold: true } },
      0,
    );
    const second = styles.intern(
      { ...styles.resolve(1), font: { size: 11, bold: true } },
      1,
    );
    expect(first).not.toBe(second);
    const xml = styles.serialize()!;
    expect(xml).toContain('applyFont="1" z:a="one&quot; z:b=&quot;two"/>');
    expect(xml).toContain('applyFont="1" z:a="one" z:b="two"/>');
  });
});

describe('differential formats', () => {
  it('reads existing dxfs and appends new ones once', () => {
    const styles = StylesPart.parse(
      sheet(`${BASIC}<dxfs count="1"><dxf><font><i/></font></dxf></dxfs>`),
    );
    expect(styles.differentialStyle(0)).toEqual({ font: { italic: true } });
    expect(styles.differentialStyle(1)).toBeUndefined();
    expect(styles.internDifferentialStyle({ font: { italic: true } })).toBe(0);
    const id = styles.internDifferentialStyle({ numberFormat: '0.000' });
    expect(id).toBe(1);
    expect(styles.internDifferentialStyle({ numberFormat: '0.000' })).toBe(1);
    const xml = styles.serialize()!;
    expect(xml).toContain(
      '<dxfs count="2"><dxf><font><i/></font></dxf><dxf><numFmt numFmtId="164" formatCode="0.000"/></dxf></dxfs>',
    );
    expect(xml).toContain(
      '<numFmt numFmtId="164" formatCode="0.000"/></numFmts>',
    );
  });

  it('reads a dxf’s alignment and protection, and writes them in order', () => {
    const styles = StylesPart.parse(
      sheet(
        `${BASIC}<dxfs count="1"><dxf><font><b/></font>` +
          '<alignment horizontal="center" wrapText="1"/>' +
          '<protection locked="0"/></dxf></dxfs>',
      ),
    );
    expect(styles.differentialStyle(0)).toEqual({
      font: { bold: true },
      alignment: { horizontal: 'center', wrapText: true },
      protection: { locked: false },
    });
    // A dxf saying the same is the same record; one saying less is not.
    expect(
      styles.internDifferentialStyle({
        font: { bold: true },
        alignment: { horizontal: 'center', wrapText: true },
        protection: { locked: false },
      }),
    ).toBe(0);
    expect(styles.internDifferentialStyle({ font: { bold: true } })).toBe(1);
    // CT_Dxf's order: font, numFmt, fill, border, alignment, protection.
    const made = StylesPart.create();
    made.internDifferentialStyle({
      alignment: { vertical: 'top' },
      protection: { hidden: true },
      font: { bold: true },
    });
    expect(made.serialize()).toContain(
      '<dxf><font><b/></font><alignment vertical="top"/>' +
        '<protection hidden="1"/></dxf>',
    );
  });

  it('does not reuse a dxf whose unmodelled parts differ', () => {
    const styles = StylesPart.parse(
      sheet(
        `${BASIC}<dxfs count="1"><dxf><font><b/></font><extLst><ext uri="{X}"/></extLst></dxf></dxfs>`,
      ),
    );
    expect(styles.differentialStyle(0)).toEqual({ font: { bold: true } });
    expect(styles.internDifferentialStyle({ font: { bold: true } })).toBe(1);
  });

  it('creates <dxfs> in schema order and opens a self-closing one', () => {
    const missing = StylesPart.parse(sheet(`${BASIC}<tableStyles count="0"/>`));
    missing.internDifferentialStyle({ font: { bold: true } });
    expect(missing.serialize()).toContain(
      '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs><tableStyles',
    );
    const created = StylesPart.create();
    created.internDifferentialStyle({ font: { strike: true } });
    expect(created.serialize()).toContain(
      '<dxfs count="1"><dxf><font><strike/></font></dxf></dxfs>',
    );
  });

  it('sets attributes in a start tag', () => {
    expect(setAttribute('<a count="1">', 'count', '2')).toBe('<a count="2">');
    expect(setAttribute('<a count=\'1\' x="y"/>', 'count', '2')).toBe(
      '<a count="2" x="y"/>',
    );
    expect(setAttribute('<a/>', 'count', '3')).toBe('<a count="3"/>');
    expect(setAttribute('<a b="1">', 'ref', 'A1:B2')).toBe(
      '<a b="1" ref="A1:B2">',
    );
  });

  it('reads inside a record that declares the prefix it uses', () => {
    // The record's markup is cut out of the part, so the declaration
    // standing over it has to travel with it.
    const part = StylesPart.parse(
      `<styleSheet xmlns="${NS}"><fonts count="1">` +
        `<x:font xmlns:x="${NS}"><x:b/></x:font></fonts>` +
        '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellXfs count="1"><xf/></cellXfs></styleSheet>',
    );
    expect(part.defaultFont?.bold).toBe(true);
  });

  it('reads inside a record spelled with another prefix', () => {
    // The record lands in the right slot, and what is in it is read
    // too: a font that is only placed would come back blank.
    const part = StylesPart.parse(
      `<styleSheet xmlns="${NS}" xmlns:x="${NS}">` +
        '<fonts count="1"><x:font><x:b/></x:font></fonts>' +
        '<fills count="1"><fill/></fills><borders count="1"><border/></borders>' +
        '<cellXfs count="1"><x:xf applyAlignment="1">' +
        '<x:alignment horizontal="center"/></x:xf></cellXfs></styleSheet>',
    );
    expect(part.defaultFont?.bold).toBe(true);
    expect(part.cellFormat(0)?.alignment).toEqual({ horizontal: 'center' });
  });

  it('reads a record spelled with another prefix for the same namespace', () => {
    // Dropping one does not only lose it: every record after it moves
    // up, so a cell styled `s="1"` is quietly given another format.
    const part = StylesPart.parse(
      `<styleSheet xmlns="${NS}" xmlns:x="${NS}">` +
        '<fonts count="1"><font/></fonts><fills count="2"><fill/><fill/></fills>' +
        '<borders count="1"><border/></borders>' +
        '<cellXfs count="3"><xf/><x:xf numFmtId="2"/><xf numFmtId="9"/></cellXfs>' +
        '</styleSheet>',
    );
    expect(part.formatCount).toBe(3);
    expect(part.cellFormat(1)?.numFmtId).toBe(2);
    expect(part.cellFormat(2)?.numFmtId).toBe(9);
  });
});

describe('markup a style carries from another workbook', () => {
  const extra = '<z:more/>';
  const styled = (part: StylesPart) => part.resolve(0);

  it('is refused where its prefix is not bound, and nothing is written', () => {
    const part = StylesPart.create();
    const style = styled(part);
    const wrong = 'no namespace is bound to "z"';
    for (const change of [
      { ...style, font: { ...style.font, extra } },
      { ...style, border: { ...style.border, extra } },
      // What comes before the border is not left behind.
      {
        ...style,
        numberFormat: '0.0"x"',
        font: { bold: true },
        border: { extra },
      },
    ])
      expect(() => part.intern(change, 0)).toThrow(wrong);
    expect(() => part.intern({ ...style, border: { extra } })).toThrow(wrong);
    expect(() => part.setDefaultFont({ name: 'A', extra })).toThrow(wrong);
    expect(part.serialize()).toBeUndefined();
    // The first font of a part that has none is added, not replaced.
    const fontless = StylesPart.parse(
      StylesPart.create()
        .text()
        .replace(/<fonts.*<\/fonts>/, ''),
    );
    expect(() => fontless.setDefaultFont({ name: 'A', extra })).toThrow(wrong);
    expect(fontless.serialize()).toBeUndefined();
    // A part with no such section yet has only its root to bind it.
    const bare = StylesPart.parse(
      StylesPart.create()
        .text()
        .replace(/<borders.*<\/borders>/, ''),
    );
    expect(() =>
      bare.intern({ ...styled(bare), border: { extra } }, 0),
    ).toThrow(wrong);
  });

  it('is taken where the part or the section binds it', () => {
    const declared = ' xmlns:z="urn:z"';
    const text = StylesPart.create().text();
    for (const [from, to] of [
      ['<styleSheet ', `<styleSheet${declared} `],
      ['<fonts ', `<fonts${declared} `],
    ] as const) {
      const part = StylesPart.parse(text.replace(from, to));
      const style = styled(part);
      part.intern({ ...style, font: { ...style.font, extra } }, 0);
      expect(assertNamespacesBound(part.text())).toContain(extra);
    }
  });
});
