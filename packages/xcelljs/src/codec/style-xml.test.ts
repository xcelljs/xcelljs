import { describe, expect, it } from 'vitest';

import { NS_MAIN, Spelling } from './namespace';
import {
  parseBorder,
  parseCellFormat,
  parseColor,
  parseDxf,
  parseFill,
  parseFont,
  serializeBorder,
  serializeCellFormat,
  serializeColor,
  serializeDxf,
  serializeFill,
  serializeFont,
} from './style-xml';

const ns = Spelling.DEFAULT;
const x = new Spelling('x', false, 'r');
const attrs = (pairs: Record<string, string>) => ({
  attributes: Object.entries(pairs).map(([name, value]) => ({ name, value })),
});

describe('colors', () => {
  it('parses every attribute and upper-cases rgb', () => {
    expect(
      parseColor(
        attrs({
          rgb: 'ff00aa11',
          theme: '4',
          indexed: '64',
          tint: '-0.25',
          auto: '1',
        }),
      ),
    ).toEqual({
      rgb: 'FF00AA11',
      theme: 4,
      indexed: 64,
      tint: -0.25,
      auto: true,
    });
    expect(parseColor(attrs({ auto: '0' }))).toEqual({ auto: false });
    expect(parseColor(attrs({ auto: 'true' }))).toEqual({ auto: true });
  });

  it('ignores blank and non-numeric numbers', () => {
    expect(
      parseColor(attrs({ theme: ' ', indexed: 'abc', tint: 'Infinity' })),
    ).toEqual({});
  });

  it('serializes in attribute order and writes booleans as 1/0', () => {
    expect(
      serializeColor('color', {
        rgb: 'FF000000',
        theme: 1,
        indexed: 8,
        tint: 0.5,
        auto: false,
      }),
    ).toBe('<color auto="0" indexed="8" rgb="FF000000" theme="1" tint="0.5"/>');
    expect(serializeColor('x:fgColor', { auto: true })).toBe(
      '<x:fgColor auto="1"/>',
    );
    expect(serializeColor('color', {})).toBe('<color/>');
  });
});

describe('fonts', () => {
  it('parses every field', () => {
    expect(
      parseFont(
        '<font><b/><i val="1"/><strike val="true"/><condense val="0"/><extend/>' +
          '<outline val="false"/><shadow/><u val="double"/><vertAlign val="superscript"/>' +
          '<sz val="11.5"/><color theme="1"/><name val="Calibri"/><family val="2"/>' +
          '<charset val="129"/><scheme val="minor"/></font>',
        ns,
      ),
    ).toEqual({
      bold: true,
      italic: true,
      strike: true,
      condense: false,
      extend: true,
      outline: false,
      shadow: true,
      underline: 'double',
      vertAlign: 'superscript',
      size: 11.5,
      color: { theme: 1 },
      name: 'Calibri',
      family: 2,
      charset: 129,
      scheme: 'minor',
    });
  });

  it('defaults <u/> to single and drops unparsable numbers', () => {
    expect(parseFont('<font><u/><sz val="big"/><family/></font>', ns)).toEqual({
      underline: 'single',
    });
    expect(parseFont('<font/>', ns)).toEqual({});
  });

  it('keeps unknown and foreign children in extra', () => {
    const font = parseFont(
      '<font xmlns:e="urn:e"><b/><e:glow val="1"/><future a="b"><deep/></future></font>',
      ns,
    );
    expect(font).toEqual({
      bold: true,
      extra:
        '<e:glow xmlns:e="urn:e" val="1"/><future xmlns:e="urn:e" a="b"><deep/></future>',
    });
  });

  it('does not treat Object.prototype names as known tags', () => {
    expect(
      parseFont('<font><constructor/><toString val="1"/></font>', ns),
    ).toEqual({ extra: '<constructor/><toString val="1"/>' });
  });

  it('reads rich-text run properties with a prefix and rFont', () => {
    expect(
      parseFont('<x:rPr><x:b/><x:rFont val="Arial"/><b/></x:rPr>', x),
    ).toEqual({ bold: true, name: 'Arial', extra: '<b/>' });
  });

  it('serializes every field in schema order', () => {
    expect(
      serializeFont(
        {
          bold: true,
          italic: false,
          strike: true,
          condense: false,
          extend: true,
          outline: true,
          shadow: false,
          underline: 'doubleAccounting',
          vertAlign: 'subscript',
          size: 9,
          color: { rgb: 'FFFF0000' },
          name: 'A&B',
          family: 2,
          charset: 0,
          scheme: 'major',
          extra: '<extLst/>',
        },
        ns,
      ),
    ).toBe(
      '<font><b/><strike/><extend/><outline/>' +
        '<u val="doubleAccounting"/><vertAlign val="subscript"/><sz val="9"/>' +
        '<color rgb="FFFF0000"/><name val="A&amp;B"/><family val="2"/><charset val="0"/>' +
        '<scheme val="major"/><extLst/></font>',
    );
  });

  it('writes a flag that is off only where there is a font under it', () => {
    const font = { bold: false, italic: false, strike: true };
    expect(serializeFont(font, ns)).toBe('<font><strike/></font>');
    expect(serializeFont(font, ns, 'run')).toBe('<rPr><strike/></rPr>');
    expect(serializeFont(font, ns, 'dxf')).toBe(
      '<font><b val="0"/><i val="0"/><strike/></font>',
    );
    expect(serializeDxf({ font }, ns, undefined)).toBe(
      '<dxf><font><b val="0"/><i val="0"/><strike/></font></dxf>',
    );
  });

  it('serializes single underline, run properties and empty fonts', () => {
    expect(
      serializeFont({ underline: 'single', name: 'Arial' }, x, 'run'),
    ).toBe('<x:rPr><x:u/><x:rFont val="Arial"/></x:rPr>');
    expect(serializeFont({}, ns)).toBe('<font/>');
    expect(serializeFont({}, ns, 'run')).toBe('<rPr/>');
  });
});

describe('fills', () => {
  it('parses pattern fills with colors', () => {
    expect(
      parseFill(
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFFF00"/>' +
          '<bgColor indexed="64"/><other/></patternFill></fill>',
        ns,
      ),
    ).toEqual({
      type: 'pattern',
      pattern: 'solid',
      fgColor: { rgb: 'FFFFFF00' },
      bgColor: { indexed: 64 },
    });
    expect(parseFill('<fill><patternFill/></fill>', ns)).toEqual({
      type: 'pattern',
    });
  });

  it('reads a gradient fill, saying only what the file says', () => {
    const gradient =
      '<gradientFill degree="90"><stop position="0"><color theme="0"/></stop>' +
      '<stop position="1"><color rgb="FF0000FF" tint="0.5"/></stop></gradientFill>';
    const fill = {
      type: 'gradient',
      degree: 90,
      stops: [
        { position: 0, color: { theme: 0 } },
        { position: 1, color: { rgb: 'FF0000FF', tint: 0.5 } },
      ],
    } as const;
    expect(parseFill(`<fill>${gradient}</fill>`, ns)).toEqual(fill);
    expect(serializeFill(fill, ns)).toBe(`<fill>${gradient}</fill>`);
  });

  it('leaves a gradient the file does not describe undescribed', () => {
    // No `type`, no `degree`, no sides: writing it back says no more
    // than the file did, so the bytes do not grow.
    const gradient = '<gradientFill/>';
    const fill = { type: 'gradient', stops: [] } as const;
    expect(parseFill(`<fill>${gradient}</fill>`, ns)).toEqual(fill);
    expect(serializeFill(fill, ns)).toBe(`<fill>${gradient}</fill>`);
  });

  it('reads the rectangle a path gradient runs out from', () => {
    const gradient =
      '<gradientFill type="path" left="0.2" right="0.8" top="0.3" bottom="0.9">' +
      '<stop position="0"/></gradientFill>';
    const fill = {
      type: 'gradient',
      gradient: 'path',
      left: 0.2,
      right: 0.8,
      top: 0.3,
      bottom: 0.9,
      stops: [{ position: 0 }],
    } as const;
    expect(parseFill(`<fill>${gradient}</fill>`, ns)).toEqual(fill);
    expect(serializeFill(fill, ns)).toBe(`<fill>${gradient}</fill>`);
  });

  it('reads stops that a gradient binds its own prefix for', () => {
    // The prefix is declared on the `<gradientFill>` itself, so reading
    // by the part root's spelling alone would lose every stop.
    const gradient =
      '<gradientFill xmlns:s="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      ' degree="45"><s:stop position="0"><s:color rgb="FFFF0000"/></s:stop>' +
      '<s:stop position="1"><s:color rgb="FF0000FF"/></s:stop></gradientFill>';
    expect(parseFill(`<fill>${gradient}</fill>`, ns)).toEqual({
      type: 'gradient',
      degree: 45,
      stops: [
        { position: 0, color: { rgb: 'FFFF0000' } },
        { position: 1, color: { rgb: 'FF0000FF' } },
      ],
    });
  });

  it('leaves alone a stop in some other namespace', () => {
    expect(
      parseFill(
        '<fill><gradientFill xmlns:o="urn:other"><o:stop position="0"/>' +
          '<stop position="1"><o:color rgb="FFFF0000"/>' +
          '<color theme="2"/></stop></gradientFill></fill>',
        ns,
      ),
    ).toEqual({
      type: 'gradient',
      stops: [{ position: 1, color: { theme: 2 } }],
    });
  });

  it('passes over a gradient type and children it does not know', () => {
    expect(
      parseFill(
        '<fill><gradientFill type="spiral"><unknown/>' +
          '<stop><color rgb="FFFF0000"/><other/></stop></gradientFill></fill>',
        ns,
      ),
    ).toEqual({
      // `spiral` is no gradient type, and a `<stop>` with no position
      // stands at the start.
      type: 'gradient',
      stops: [{ position: 0, color: { rgb: 'FFFF0000' } }],
    });
  });

  it('treats a fill without a known child as an empty pattern', () => {
    expect(parseFill('<fill/>', ns)).toEqual({ type: 'pattern' });
    expect(parseFill('<fill><unknown/></fill>', ns)).toEqual({
      type: 'pattern',
    });
  });

  it('serializes pattern fills', () => {
    expect(
      serializeFill(
        {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { rgb: 'FF00FF00' },
          bgColor: { indexed: 64 },
        },
        x,
      ),
    ).toBe(
      '<x:fill><x:patternFill patternType="solid"><x:fgColor rgb="FF00FF00"/>' +
        '<x:bgColor indexed="64"/></x:patternFill></x:fill>',
    );
    expect(serializeFill({ type: 'pattern', pattern: 'none' }, ns)).toBe(
      '<fill><patternFill patternType="none"/></fill>',
    );
    expect(serializeFill({ type: 'pattern' }, ns)).toBe(
      '<fill><patternFill/></fill>',
    );
  });
});

describe('borders', () => {
  it('parses edges, start/end aliases, flags and extra', () => {
    expect(
      parseBorder(
        '<border diagonalUp="1" diagonalDown="0" outline="true">' +
          '<start style="thin"><color rgb="ff000000"/></start><end/>' +
          '<top style="double"/><bottom/><diagonal style="hair"/>' +
          '<vertical style="dotted"/><horizontal/><extLst><ext/></extLst></border>',
        ns,
      ),
    ).toEqual({
      diagonalUp: true,
      diagonalDown: false,
      outline: true,
      left: { style: 'thin', color: { rgb: 'FF000000' } },
      right: {},
      top: { style: 'double' },
      bottom: {},
      diagonal: { style: 'hair' },
      vertical: { style: 'dotted' },
      horizontal: {},
      extra: '<extLst><ext/></extLst>',
    });
  });

  it('keeps foreign and prototype-named children in extra', () => {
    expect(
      parseBorder('<border xmlns:e="urn:e"><e:left/><toString/></border>', ns),
    ).toEqual({
      extra: '<e:left xmlns:e="urn:e"/><toString xmlns:e="urn:e"/>',
    });
  });

  it('serializes the five main edges always and the others only when set', () => {
    expect(serializeBorder({}, ns)).toBe(
      '<border><left/><right/><top/><bottom/><diagonal/></border>',
    );
    expect(
      serializeBorder(
        {
          left: { style: 'thin', color: { indexed: 64 } },
          bottom: { style: 'medium' },
          vertical: {},
          horizontal: { style: 'dashed' },
          diagonalUp: true,
          diagonalDown: false,
          outline: false,
          extra: '<extLst/>',
        },
        x,
      ),
    ).toBe(
      '<x:border diagonalUp="1" diagonalDown="0" outline="0">' +
        '<x:left style="thin"><x:color indexed="64"/></x:left><x:right/><x:top/>' +
        '<x:bottom style="medium"/><x:diagonal/><x:vertical/>' +
        '<x:horizontal style="dashed"/><extLst/></x:border>',
    );
  });
});

describe('cell formats', () => {
  it('defaults ids to 0 and omits absent attributes', () => {
    expect(parseCellFormat('<xf/>', ns)).toEqual({
      numFmtId: 0,
      fontId: 0,
      fillId: 0,
      borderId: 0,
    });
  });

  it('parses every attribute, alignment, protection and extra', () => {
    expect(
      parseCellFormat(
        '<xf numFmtId="14" fontId="2" fillId="3" borderId="1" xfId="0" applyNumberFormat="1" ' +
          'applyFont="true" applyFill="0" applyBorder="1" applyAlignment="1" applyProtection="1" ' +
          'quotePrefix="1" pivotButton="0">' +
          '<alignment horizontal="center" vertical="top" indent="2" relativeIndent="1" ' +
          'textRotation="90" readingOrder="2" wrapText="1" shrinkToFit="0" justifyLastLine="true"/>' +
          '<protection locked="0" hidden="1"/><extLst><ext uri="x"/></extLst></xf>',
        ns,
      ),
    ).toEqual({
      numFmtId: 14,
      fontId: 2,
      fillId: 3,
      borderId: 1,
      xfId: 0,
      applyNumberFormat: true,
      applyFont: true,
      applyFill: false,
      applyBorder: true,
      applyAlignment: true,
      applyProtection: true,
      quotePrefix: true,
      pivotButton: false,
      alignment: {
        horizontal: 'center',
        vertical: 'top',
        indent: 2,
        relativeIndent: 1,
        textRotation: 90,
        readingOrder: 2,
        wrapText: true,
        shrinkToFit: false,
        justifyLastLine: true,
      },
      protection: { locked: false, hidden: true },
      extra: '<extLst><ext uri="x"/></extLst>',
    });
  });

  it('parses empty alignment and protection as empty objects', () => {
    expect(
      parseCellFormat(
        '<x:xf><x:alignment indent=""/><x:protection/></x:xf>',
        x,
      ),
    ).toEqual({
      numFmtId: 0,
      fontId: 0,
      fillId: 0,
      borderId: 0,
      alignment: {},
      protection: {},
    });
  });

  it('serializes every field', () => {
    expect(
      serializeCellFormat(
        {
          numFmtId: 164,
          fontId: 1,
          fillId: 2,
          borderId: 3,
          xfId: 0,
          quotePrefix: true,
          pivotButton: false,
          applyNumberFormat: true,
          applyFont: true,
          applyFill: true,
          applyBorder: true,
          applyAlignment: true,
          applyProtection: true,
          alignment: {
            horizontal: 'left',
            vertical: 'center',
            textRotation: 45,
            wrapText: true,
            indent: 1,
            relativeIndent: 0,
            justifyLastLine: false,
            shrinkToFit: true,
            readingOrder: 1,
          },
          protection: { locked: true, hidden: false },
          extra: '<extLst/>',
        },
        ns,
      ),
    ).toBe(
      '<xf numFmtId="164" fontId="1" fillId="2" borderId="3" xfId="0" quotePrefix="1" ' +
        'pivotButton="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" ' +
        'applyAlignment="1" applyProtection="1">' +
        '<alignment horizontal="left" vertical="center" textRotation="45" wrapText="1" ' +
        'indent="1" relativeIndent="0" justifyLastLine="0" shrinkToFit="1" readingOrder="1"/>' +
        '<protection locked="1" hidden="0"/><extLst/></xf>',
    );
  });

  it('omits empty alignment and protection', () => {
    expect(
      serializeCellFormat(
        {
          numFmtId: 0,
          fontId: 0,
          fillId: 0,
          borderId: 0,
          alignment: {},
          protection: {},
        },
        x,
      ),
    ).toBe('<x:xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>');
  });

  it('round-trips a parsed record', () => {
    const xml =
      '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">' +
      '<alignment wrapText="1"/></xf>';
    expect(serializeCellFormat(parseCellFormat(xml, ns), ns)).toBe(xml);
  });
});

describe('differential formats', () => {
  it('writes a solid fill as Excel does, with its color as bgColor', () => {
    const dxf = {
      font: { bold: true, color: { rgb: 'FF9C0006' } },
      numberFormat: '0.0%',
      fill: {
        type: 'pattern' as const,
        pattern: 'solid' as const,
        fgColor: { rgb: 'FFFFC7CE' },
      },
      border: { bottom: { style: 'thin' as const } },
    };
    const xml = serializeDxf(dxf, ns, 164);
    expect(xml).toBe(
      '<dxf><font><b/><color rgb="FF9C0006"/></font><numFmt numFmtId="164" formatCode="0.0%"/>' +
        '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>' +
        '<border><left/><right/><top/><bottom style="thin"/><diagonal/></border></dxf>',
    );
    expect(parseDxf(xml, ns)).toEqual(dxf);
    expect(serializeDxf({}, x, undefined)).toBe('<x:dxf/>');
  });

  it('reads other fills and solid fills spelled either way', () => {
    const pattern = {
      type: 'pattern' as const,
      pattern: 'lightGrid' as const,
      fgColor: { rgb: 'FF000000' },
      bgColor: { rgb: 'FFFFFFFF' },
    };
    const xml = serializeDxf({ fill: pattern }, ns, undefined);
    expect(parseDxf(xml, ns).fill).toEqual(pattern);
    expect(
      parseDxf(
        '<dxf><fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill></dxf>',
        ns,
      ).fill,
    ).toEqual({ type: 'pattern', pattern: 'solid', fgColor: { theme: 4 } });
    // CT_Dxf's order puts the alignment between the fill and the
    // border, where Excel and ExcelJS write it (4.4.0, 2026-12-03).
    expect(
      serializeDxf(
        {
          font: { bold: true },
          fill: { type: 'pattern', pattern: 'solid' },
          border: { bottom: { style: 'thin' } },
          alignment: { horizontal: 'center' },
          protection: { locked: false },
        },
        ns,
        undefined,
      ),
    ).toBe(
      '<dxf><font><b/></font><fill><patternFill/></fill>' +
        '<alignment horizontal="center"/>' +
        '<border><left/><right/><top/><bottom style="thin"/><diagonal/></border>' +
        '<protection locked="0"/></dxf>',
    );
    // A child that declares its own prefix for SpreadsheetML is read
    // all the same, as the sheet's own elements are.
    expect(
      parseDxf(
        `<dxf xmlns:p="${NS_MAIN}"><p:alignment horizontal="center"/>` +
          '<p:protection hidden="1"/></dxf>',
        ns,
      ),
    ).toEqual({
      alignment: { horizontal: 'center' },
      protection: { hidden: true },
    });
    // An `<alignment>` saying nothing is read as nothing, and written
    // back as nothing; what is still not modelled stays as markup.
    expect(
      parseDxf(
        '<dxf><fill><patternFill/></fill><alignment/><extLst><ext uri="{X}"/></extLst></dxf>',
        ns,
      ),
    ).toEqual({
      fill: { type: 'pattern' },
      alignment: {},
      extra: '<extLst><ext uri="{X}"/></extLst>',
    });
    expect(
      serializeDxf(
        {
          fill: { type: 'pattern' },
          alignment: {},
          extra: '<extLst><ext uri="{X}"/></extLst>',
        },
        ns,
        undefined,
      ),
    ).toBe(
      '<dxf><fill><patternFill/></fill><extLst><ext uri="{X}"/></extLst></dxf>',
    );
    expect(
      serializeDxf(
        { fill: { type: 'pattern', pattern: 'solid' } },
        ns,
        undefined,
      ),
    ).toBe('<dxf><fill><patternFill/></fill></dxf>');
  });
});
