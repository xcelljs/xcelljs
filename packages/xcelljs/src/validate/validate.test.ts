import type { RuleName } from './rules';

import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { RULES } from './rules';
import { mayHold, validate } from './validate';

/** What a part of that name is, which decides the rules that read it. */
function typeOf(name: string): string {
  const main = 'application/vnd.openxmlformats-officedocument.';
  if (name.startsWith('/xl/drawings/')) return `${main}drawing+xml`;
  const kind = Object.entries({
    '/xl/worksheets/': 'worksheet',
    '/xl/tables/': 'table',
    '/xl/styles': 'styles',
    '/xl/metadata': 'sheetMetadata',
  }).find(([start]) => name.startsWith(start));
  return kind ? `${main}spreadsheetml.${kind[1]}+xml` : 'application/xml';
}

const RULE_NAMES = Object.keys(RULES) as RuleName[];
const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const XDR =
  'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing';

/** A package holding exactly the parts a case needs, as bytes. */
async function pack(
  parts: Readonly<Record<string, string | Uint8Array>>,
): Promise<Uint8Array> {
  const pkg = OpcPackage.create();
  for (const [name, body] of Object.entries(parts))
    pkg.setPart(
      name,
      typeof body === 'string' ? new TextEncoder().encode(body) : body,
      typeOf(name),
    );
  return pkg.write();
}

/** The findings as `rule where`, which is what each case is about. */
async function said(
  parts: Readonly<Record<string, string | Uint8Array>>,
): Promise<string[]> {
  const found = await validate(await pack(parts));
  return found.map((one) => `${one.rule} ${one.where}`);
}

describe('the cheap read that comes before a save', () => {
  /** The bytes handed over in the pieces given, as a stream. */
  function pieces(...said: string[]): ReadableStream<Uint8Array> {
    const encoder = new TextEncoder();
    return new ReadableStream<Uint8Array>({
      start(controller) {
        for (const one of said) controller.enqueue(encoder.encode(one));
        controller.close();
      },
    });
  }

  const ALL = new Set<RuleName>();

  it('finds a marker split between two pieces', async () => {
    // A piece ends where the ZIP reader happens to end it, so nothing
    // may depend on where that is: only the tail of each piece is
    // kept, and the marker has to survive being cut anywhere in it.
    for (let at = 1; at < '#REF!'.length; at++)
      expect([
        at,
        await mayHold(
          pieces(`<f>${'#REF!'.slice(0, at)}`, `${'#REF!'.slice(at)}A1</f>`),
          ALL,
        ),
      ]).toEqual([at, true]);
  });

  it('finds an instruction, and not the one a part opens with', async () => {
    const only = new Set(
      RULE_NAMES.filter((name) => name !== 'ref-error-keeps-address'),
    );
    const open = '<?xml version="1.0"?>';
    const split = `${open}<f>#REF<?x?>!A1</f>`;
    for (let at = 1; at < split.length; at++)
      expect([
        at,
        await mayHold(pieces(split.slice(0, at), split.slice(at)), only),
      ]).toEqual([at, true]);
    for (const mark of ['', '\uFEFF'])
      for (let at = 1; at < 8; at++) {
        const plain = `${mark}${open}<v>1</v>`;
        expect(
          await mayHold(pieces(plain.slice(0, at), plain.slice(at)), only),
        ).toBe(false);
      }
  });

  it('says no to a part that holds none of them', async () => {
    expect(await mayHold(pieces('<v>plain text</v>'), ALL)).toBe(false);
  });

  it('reads a sheet for its merges only when they may overlap', async () => {
    const only = new Set(
      RULE_NAMES.filter((name) => name !== 'merges-overlap'),
    );
    const cells = '<v/>'.repeat(50);
    const sheet = (merges: string) =>
      `${cells}<mergeCells count="2">${merges}</mergeCells><pageMargins/>`;
    const one = '<mergeCell ref="A1:B2"/>';
    for (const [merges, may] of [
      [`${one}<x:mergeCell ref="C1:D2"/><mergeCell ref=""/>`, false],
      [`${one}<mergeCell ref="B2:C3"/>`, true],
      // Not how it is usually written, so it has to be read to know.
      [`${one}<mergeCell ref="&#66;2:C3"/>`, true],
      [`${one}<mergeCell z="1" ref="D1:E2"/>`, true],
      ["<mergeCell ref='A1:B2'/>", true],
    ] as const) {
      const text = sheet(merges);
      for (let at = 1; at < text.length; at += 7)
        expect([
          merges,
          await mayHold(pieces(text.slice(0, at), text.slice(at)), only),
          await mayHold(pieces(text.slice(0, at), text.slice(at)), ALL),
        ]).toEqual([merges, may, may]);
      expect(await mayHold(pieces(text), new Set(RULE_NAMES))).toBe(false);
    }
    expect(await mayHold(pieces('<mergeCells count="0"/>'), only)).toBe(false);
  });

  it('reads a sheet for its validations only when a string may be long', async () => {
    const only = new Set(
      RULE_NAMES.filter((name) => name !== 'validation-string-too-long'),
    );
    const long = 'x'.repeat(256);
    const rule = (inside: string, x = '') =>
      `<${x}dataValidation prompt="${long}"><${x}formula1>${inside}</${x}formula1></${x}dataValidation>`;
    for (const [rules, may] of [
      [rule('"a,b"') + rule('A1:A3', 'x:') + rule('formula1'), false],
      // An extension's, which is no matter of this rule's.
      [rule(`<xm:f>S!A1:A9</xm:f>`, 'x14:'), false],
      [rule(`"${long}"`), true],
      [rule('"a,b"') + rule(`"${long}"`, 'x:'), true],
      [rule('"a<!-- -->b"'), true],
      [rule(`"${long}"<!-- keep <tag> -->`), true],
      [rule(`"${long}"<?keep <tag> ?>`), true],
      [rule('<![CDATA["a"]]>'), true],
    ] as const) {
      const text = `<sheetData/>${rules}<pageMargins/>`;
      for (let at = 1; at < text.length; at += 7)
        expect([
          rules,
          await mayHold(pieces(text.slice(0, at), text.slice(at)), only),
        ]).toEqual([rules, may]);
      expect(await mayHold(pieces(text), new Set(RULE_NAMES))).toBe(false);
    }
  });

  it('reads a sheet for its lists only when one may be empty', async () => {
    const only = new Set(RULE_NAMES.filter((name) => name !== 'empty-list'));
    const long = `sqref="${'A1 '.repeat(20)}"`;
    for (const [list, may] of [
      ['<cols><col min="1"/></cols><sheetData/>', false],
      [
        `<conditionalFormatting ${long}><cfRule/></conditionalFormatting>`,
        false,
      ],
      ['<mergeCells count="1"><mergeCell/></mergeCells></worksheet>', false],
      ['<t>cols</t><t>protocols /></t>', false],
      ['<t>two:cols here</t><v/>', false],
      ['<cols/>', true],
      ['<x:cols />', true],
      ['<cols></cols>', true],
      ['<cols>\n<!-- none --></cols>', true],
      [`<conditionalFormatting ${long}/>`, true],
      [`<conditionalFormatting ${long}> </conditionalFormatting>`, true],
    ] as const)
      for (let at = 1; at < list.length; at++)
        expect([
          list,
          at,
          await mayHold(pieces(list.slice(0, at), list.slice(at)), only),
        ]).toEqual([list, at, may]);
  });

  it('holds none of what a list is spaced out with', async () => {
    const only = new Set(RULE_NAMES.filter((name) => name !== 'empty-list'));
    const encoder = new TextEncoder();
    const space = encoder.encode(' '.repeat(1 << 16));
    const spaced = (start: string, end: string) => {
      let left = 1024;
      return new ReadableStream<Uint8Array>({
        start: (to) => to.enqueue(encoder.encode(start)),
        pull(to) {
          left -= 1;
          to.enqueue(left < 0 ? encoder.encode(end) : space);
          if (left < 0) to.close();
        },
      });
    };
    // 64 MB, looked at once. Looking again at all of it with every piece
    // is 32 GB, which no machine does in this.
    const began = cpuMillis();
    expect(await mayHold(spaced('<cols>', '<col/></cols>'), only)).toBe(false);
    expect(cpuMillis() - began).toBeLessThan(3000);
    expect(await mayHold(spaced('<cols>', '</cols>'), only)).toBe(true);
    expect(await mayHold(spaced('<cols', '/>'), only)).toBe(true);
  });

  it('does not hold a sheet because a cell says the word', async () => {
    const filler = '<v/>'.repeat(1 << 18);
    const said = ['<t>mergeCell ref="A1"</t>', ...Array(5).fill(filler)];
    expect(await mayHold(pieces(...said), ALL)).toBe(true);
  });

  it('says no when there is nothing left to look for', async () => {
    expect(
      await mayHold(pieces('<table ref="A2:B1"/>'), new Set(RULE_NAMES)),
    ).toBe(false);
  });
});

describe('reading a formula rather than searching its text', () => {
  const sheet = (formula: string): Record<string, string> => ({
    '/xl/worksheets/sheet1.xml':
      `<worksheet xmlns="${MAIN}"><sheetData><row r="1">` +
      `<c r="A1"><f>${formula}</f></c></row></sheetData></worksheet>`,
  });

  it.each([
    ['a string that merely says it', 'IF(A1=&quot;#REF!x&quot;,1,0)'],
    ['a sheet of that name, quoted', "'#REF!A'!A1"],
    ['a workbook reference', "'[1]#REF'!A1"],
    ['the error on its own', '#REF!+1'],
    ['the error with space after it', '#REF! A1'],
  ])('leaves %s', async (_what, formula) => {
    // Searching the text said yes to the first two, and Excel 16.118
    // opened a file holding the first one without a word (2026-12-22).
    expect(await said(sheet(formula))).toEqual([]);
  });

  it.each([
    ['an address against it', '#REF!A1+1'],
    ['a range', 'SUM(#REF!B2:B4)'],
    ['a dollar sign', '#REF!$A$1'],
    ['the error spelled as a character reference', '&#35;REF!A1'],
  ])('finds %s', async (_what, formula) => {
    expect(await said(sheet(formula))).toEqual([
      'ref-error-keeps-address c[@r="A1"]/f',
    ]);
  });

  it('leaves a formula it cannot read at all', async () => {
    // An unclosed quote is not a thing to refuse a file over.
    expect(await said(sheet('#REF!A1+&quot;unclosed'))).toEqual([]);
  });
});

describe('saying what Excel will not read', () => {
  it('finds a table whose range ends before it starts', async () => {
    // ExcelJS writes this for a table with no header row and no data.
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" displayName="T" ref="A2:B1"/>`,
      }),
    ).toEqual(['table-range-backwards A2:B1']);
  });

  it('finds a table whose range counts a row down to nothing', async () => {
    // What ExcelJS 4.4.0 writes when the header row is off as well
    // (measured 2026-12-21). The sheet's own reader will not read row
    // 0 at all, so this is counted rather than parsed.
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A1:B0"/>`,
      }),
    ).toEqual(['table-range-backwards A1:B0']);
  });

  it.each([
    ['one cell', 'A1'],
    ['the right way round', 'A1:B2'],
    ['a column that is not one', 'ZZZZ1:A2'],
    ['a row that is not one', 'A1:Bx'],
    ['no row at all', 'A1:B'],
  ])('leaves a table range that is %s', async (_what, ref) => {
    // A range this cannot read is not a range this can call backwards.
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="${ref}"/>`,
      }),
    ).toEqual([]);
  });

  it.each([
    ['a group that is flipped', 'flipH', ' true '],
    ['a group that is turned over', 'flipV', ' 1 '],
  ])('finds space around %s', async (_what, name, value) => {
    expect(
      await said({
        '/xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${XDR}"><xdr:grpSp><xdr:xfrm ${name}="${value}"/></xdr:grpSp></xdr:wsDr>`,
      }),
    ).toEqual([`flag-with-space xfrm/@${name}`]);
  });

  it.each([
    ['copy', 'copy'],
    ['pasteAll', 'pasteAll'],
  ])('finds space around a metadata type\u2019s %s', async (_what, name) => {
    expect(
      await said({
        '/xl/metadata.xml': `<metadata xmlns="${MAIN}"><metadataType ${name}=" 1 "/></metadata>`,
      }),
    ).toEqual([`flag-with-space metadataType/@${name}`]);
  });

  it('says nothing about the same spelling in a sheet', async () => {
    // A sheet opens and ignores the value; only a drawing and the
    // metadata part turn the whole workbook away over it.
    expect(
      await said({
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><cols><col copy=" 1 "/></cols></worksheet>`,
      }),
    ).toEqual([]);
  });

  it('leaves a flag written without the space', async () => {
    expect(
      await said({
        '/xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="${XDR}"><xdr:xfrm flipH="true" flipV="1"/></xdr:wsDr>`,
      }),
    ).toEqual([]);
  });

  it.each([
    ['a cell after it', '#REF!A1+1'],
    ['a fixed cell after it', '#REF!$A$1'],
  ])('finds a formula that keeps %s', async (_what, formula) => {
    expect(
      await said({
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData><row><c r="B7"><f>${formula}</f></c></row></sheetData></worksheet>`,
      }),
    ).toEqual(['ref-error-keeps-address c[@r="B7"]/f']);
  });

  it.each([
    [
      'a shared string',
      `<sst xmlns="${MAIN}"><si><t>#REF!Apple</t></si></sst>`,
    ],
    [
      "a cell's own text",
      `<worksheet xmlns="${MAIN}"><sheetData><row><c r="A1" t="str"><v>#REF!Apple</v></c></row></sheetData></worksheet>`,
    ],
  ])('leaves `#REF!` written in %s', async (_what, body) => {
    // What was measured was a formula. Somebody's word that happens to
    // read this way is their word.
    expect(await said({ '/xl/sharedStrings.xml': body })).toEqual([]);
  });

  it.each([
    [
      'a shape in an extension',
      '/xl/drawings/drawing1.xml',
      `<xdr:wsDr xmlns:xdr="${XDR}"><xdr:extLst><xdr:ext><xdr:xfrm flipH=" 1 "/></xdr:ext></xdr:extLst></xdr:wsDr>`,
    ],
    [
      'another flag of a metadata type',
      '/xl/metadata.xml',
      `<metadata xmlns="${MAIN}"><metadataTypes copy=" 1 "/></metadata>`,
    ],
    [
      'a name of its own in a drawing',
      '/xl/drawings/drawing1.xml',
      `<xdr:wsDr xmlns:xdr="${XDR}"><xfrm xmlns="urn:x" flipH=" 1 "/></xdr:wsDr>`,
    ],
  ])('leaves %s', async (_what, part, body) => {
    // Nobody measured these, and the attribute may be no flag there.
    expect(await said({ [part]: body })).toEqual([]);
  });

  it('names the formula alone when the cell does not say where it is', async () => {
    expect(
      await said({
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><f>#REF!A1</f></worksheet>`,
      }),
    ).toEqual(['ref-error-keeps-address f']);
  });

  it.each([
    [
      'markup this parser will not read',
      '<!DOCTYPE svg><svg xmlns="http://www.w3.org/2000/svg"/>',
    ],
    ['nothing at all', ''],
  ])('passes over a part holding %s', async (_what, body) => {
    // An SVG with a doctype in front of it is a part Excel opens quite
    // happily. Sinking the whole file over it would turn a green build
    // red on a file that is perfectly well.
    expect(
      await said({
        '/xl/media/image1.svg': body,
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
      }),
    ).toEqual(['table-range-backwards A2:B1']);
  });

  it('gives up loudly on a part it does read that stops part way through', async () => {
    // Half a sheet read and the file called well is a green build on
    // a file Excel will not open. The part's name is what says these
    // rules read it: its markup has already stopped making sense.
    await expect(
      said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"><oops></table>`,
      }),
    ).rejects.toThrow('/xl/tables/table1.xml');
  });

  it.each([
    ['nothing after it', '#REF!+1'],
    ['a function around it', 'SUM(#REF!)'],
  ])('leaves a formula with %s', async (_what, formula) => {
    expect(
      await said({
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData><row><c r="A1"><f>${formula}</f></c></row></sheetData></worksheet>`,
      }),
    ).toEqual([]);
  });

  it('finds a gradient stop that names no color', async () => {
    expect(
      await said({
        '/xl/styles.xml': `<styleSheet xmlns="${MAIN}"><fills><fill><gradientFill><stop position="0"/><stop position="1"><color rgb="FFFF0000"/></stop></gradientFill></fill></fills></styleSheet>`,
      }),
    ).toEqual(['gradient-stop-without-color gradientFill/stop[@position="0"]']);
  });

  it('finds a table with no header row that keeps its filter', async () => {
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" displayName="T" ref="A1:B2" headerRowCount="0"><autoFilter ref="A1:B2"/></table>`,
      }),
    ).toEqual([
      'autofilter-without-header-row table[@displayName="T"]/autoFilter',
    ]);
  });

  it('leaves a filter on a table that has a header row', async () => {
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" displayName="T" ref="A1:B2"><autoFilter ref="A1:B2"/></table>`,
      }),
    ).toEqual([]);
  });

  it('names the part each finding is in', async () => {
    const found = await validate(
      await pack({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
      }),
    );
    expect(found).toEqual([
      {
        rule: 'table-range-backwards',
        part: '/xl/tables/table1.xml',
        where: 'A2:B1',
        message: "the table's range `A2:B1` ends before it starts",
      },
    ]);
  });

  it('leaves out a rule it was told to skip', async () => {
    const parts = {
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    };
    expect(
      await validate(await pack(parts), { skip: ['table-range-backwards'] }),
    ).toEqual([]);
  });

  it('passes over a part it cannot read as text', async () => {
    // Bytes that are no UTF-8 come through the package untouched, and
    // nothing here has anything to say about them.
    expect(
      await said({
        '/xl/media/image1.png': new Uint8Array([0xff, 0xfe, 0x00, 0x80]),
      }),
    ).toEqual([]);
  });

  it('reads names by namespace, not by the prefix a writer picked', async () => {
    expect(
      await said({
        '/xl/tables/table1.xml': `<x:table xmlns:x="${MAIN}" ref="A2:B1"/>`,
      }),
    ).toEqual(['table-range-backwards A2:B1']);
  });

  it('says nothing about an element of some other namespace', async () => {
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="urn:z" ref="A2:B1"/>`,
      }),
    ).toEqual([]);
  });

  it('reads an element that is in no namespace at all', async () => {
    // Nothing of SpreadsheetML's is spelled this way, so nothing fires.
    expect(
      await said({ '/xl/tables/table1.xml': `<table ref="A2:B1"/>` }),
    ).toEqual([]);
  });

  /** A stylesheet with this gradient among the cells\u2019 fills. */
  const painted = (attributes: string, stops: string) => ({
    '/xl/styles.xml': `<x:styleSheet xmlns:x="${MAIN}"><x:fills><x:fill><x:gradientFill${attributes}>${stops}</x:gradientFill></x:fill></x:fills></x:styleSheet>`,
  });
  const stop = (position: string) =>
    `<x:stop position="${position}"><x:color rgb="FFFF0000"/></x:stop>`;

  it.each(['-1', '2', '1.001', '1.0000000000000002', '-1E-3', '-.5', '2.'])(
    'finds a gradient stop at %s',
    async (position) => {
      expect(await said(painted('', stop('0') + stop(position)))).toEqual([
        `gradient-out-of-range gradientFill/stop[@position="${position}"]`,
      ]);
    },
  );

  it('finds every side of a gradient off its scale', async () => {
    expect(
      await said(
        painted(
          ' type="path" left="1.5" right="-0.5" top="2" bottom="3"',
          stop('0') + stop('1'),
        ),
      ),
    ).toEqual([
      'gradient-out-of-range gradientFill/@left',
      'gradient-out-of-range gradientFill/@right',
      'gradient-out-of-range gradientFill/@top',
      'gradient-out-of-range gradientFill/@bottom',
    ]);
  });

  it.each([
    [
      'the ends themselves',
      painted(' left="0" top="1"', stop('0') + stop('1')),
    ],
    ['a bare point', painted(' left=".5"', stop('.0') + stop('1.'))],
    ['no digits', painted(' left="-."', stop('.'))],
    ['an exponent', painted('', stop('5.0E-1') + stop('1e0'))],
    // Not spellings that were measured.
    ['a number with space around it', painted(' left=" 2 "', stop(' 2 '))],
    ['no number', painted(' left=""', stop('two'))],
    ['no position', painted('', '<x:stop><x:color rgb="FFFF0000"/></x:stop>')],
    [
      'a conditional format, which was not measured',
      {
        '/xl/styles.xml': `<styleSheet xmlns="${MAIN}"><dxfs><dxf><fill><gradientFill left="2"><stop position="2"><color rgb="FFFF0000"/></stop></gradientFill></fill></dxf></dxfs></styleSheet>`,
      },
    ],
    [
      'an element of no known place',
      {
        '/xl/styles.xml': `<gradientFill xmlns="${MAIN}" left="2"/>`,
      },
    ],
  ])('leaves a gradient alone over %s', async (_, parts) => {
    expect(await said(parts)).toEqual([]);
  });

  it.each([
    [
      'a stylesheet',
      '/xl/styles.xml',
      `<styleSheet xmlns="${MAIN}"><extLst><ext><fills><fill><gradientFill left="2"><stop position="2"/></gradientFill></fill></fills></ext></extLst></styleSheet>`,
    ],
    [
      'a sheet',
      '/xl/worksheets/sheet1.xml',
      `<worksheet xmlns="${MAIN}"><extLst><ext><worksheet><mergeCells><mergeCell ref="A1:B2"/><mergeCell ref="A1:B2"/></mergeCells><f>#REF!A1</f></worksheet></ext></extLst></worksheet>`,
    ],
    [
      'a table',
      '/xl/tables/table1.xml',
      `<table xmlns="${MAIN}" ref="A1:B2"><extLst><ext><table ref="A2:B1" headerRowCount="0"><autoFilter/></table></ext></extLst></table>`,
    ],
  ])('leaves what an extension of %s holds', async (_, part, body) => {
    expect(await said({ [part]: body })).toEqual([]);
  });

  const merging = (...refs: string[]) => ({
    '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData/><mergeCells>${refs.map((ref) => `<mergeCell ref="${ref}"/>`).join('')}</mergeCells></worksheet>`,
  });

  it.each([
    [['A1:B2', 'B2:C3'], ['B2:C3']],
    [['A1:B2', 'A1:B2'], ['A1:B2']],
    [['A1:B2', 'B2:B2'], ['B2:B2']],
    // Each against the one Excel keeps, not against one it drops.
    [
      ['A1:B2', 'B2:C3', 'C3:D4', 'A2:A9'],
      ['B2:C3', 'A2:A9'],
    ],
  ])('finds the merges of %j that overlap', async (refs, found) => {
    expect(await said(merging(...refs))).toEqual(
      found.map((ref) => `merges-overlap mergeCells/mergeCell[@ref="${ref}"]`),
    );
  });

  it('names the range a merge overlaps', async () => {
    const [found] = await validate(await pack(merging('A1:B2', 'B2:C3')));
    expect(found!.message).toBe('the merged range `B2:C3` overlaps `A1:B2`');
  });

  it.each([
    ['side by side', merging('A1:B2', 'C1:D2', 'A3:D3')],
    ['of one cell', merging('A1:A1', 'B1')],
    ['it cannot read', merging('A1:B2', '', 'A1:', 'A1:B2 ')],
    [
      'without a reference',
      {
        '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><mergeCells><mergeCell/><mergeCell/></mergeCells></worksheet>`,
      },
    ],
    [
      'on two sheets',
      {
        ...merging('A1:B2'),
        '/xl/worksheets/sheet2.xml':
          merging('A1:B2')['/xl/worksheets/sheet1.xml'],
      },
    ],
    [
      'somewhere that is no sheet',
      {
        '/xl/other.xml': `<mergeCells xmlns="${MAIN}"><mergeCell ref="A1:B2"/><mergeCell ref="A1:B2"/></mergeCells>`,
      },
    ],
  ])('leaves merges alone: %s', async (_, parts) => {
    expect(await said(parts)).toEqual([]);
  });

  it('says where it can when the file does not name the place', async () => {
    expect(
      await said({
        '/xl/styles.xml': `<styleSheet xmlns="${MAIN}"><gradientFill><stop/></gradientFill></styleSheet>`,
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A1:B2" headerRowCount="0"><autoFilter/></table>`,
      }),
    ).toEqual([
      'gradient-stop-without-color gradientFill/stop[@position=""]',
      'autofilter-without-header-row table[@displayName=""]/autoFilter',
    ]);
  });

  it('leaves text alone when the rule for it is skipped', async () => {
    const parts = {
      '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><f>#REF!A1</f></worksheet>`,
    };
    expect(
      await validate(await pack(parts), { skip: ['ref-error-keeps-address'] }),
    ).toEqual([]);
  });

  it('leaves text that is not SpreadsheetML\u2019s', async () => {
    // A `#REF!A1` in someone else\u2019s markup is their word, not a
    // formula this can read.
    expect(
      await said({
        '/xl/drawings/drawing1.xml': `<wsDr xmlns="${XDR}"><f>#REF!A1</f></wsDr>`,
      }),
    ).toEqual([]);
  });
});

describe('a list with nothing in it', () => {
  const sheet = (inside: string, root = 'worksheet') => ({
    '/xl/worksheets/sheet1.xml': `<${root} xmlns="${MAIN}">${inside}</${root}>`,
  });

  it.each(RULES['empty-list'].needs)('is said of `%s`', async (name) => {
    for (const list of [
      `<${name}/>`,
      `<${name} count="0"> <!-- none --> </${name}>`,
    ])
      expect(await said(sheet(list))).toEqual([`empty-list worksheet/${name}`]);
    expect(await said(sheet(`<${name}><one/></${name}>`))).toEqual([]);
  });

  it('is said only of a list Excel minds, where it minds it', async () => {
    expect(await said(sheet('<rowBreaks count="0"/><sheetData/>'))).toEqual([]);
    expect(await said(sheet('<cols xmlns="urn:x"/>'))).toEqual([]);
    expect(await said(sheet('<extLst><ext><cols/></ext></extLst>'))).toEqual(
      [],
    );
    expect(await said(sheet('<sheetViews/>', 'chartsheet'))).toEqual([]);
  });

  it.each([
    `<worksheet xmlns="${MAIN}"><cols/></worksheet>`,
    `<worksheet xmlns="${MAIN}"><c><f>#REF!A1</f></c></worksheet>`,
    `<table xmlns="${MAIN}" ref="A2:B1"/>`,
  ])('is nobody\u2019s business in custom XML: %s', async (held) => {
    expect(await said({ '/customXml/item1.xml': held })).toEqual([]);
  });

  it('is said of a worksheet, and of no other part', async () => {
    const [held] = Object.values(sheet('<cols/>'));
    expect(await said({ '/xl/tables/table1.xml': held! })).toEqual([]);
  });

  it('is left out when asked', async () => {
    const bytes = await pack(sheet('<cols/>'));
    expect(await validate(bytes, { skip: ['empty-list'] })).toEqual([]);
  });
});

describe('rows and cells out of order', () => {
  const sheet = (rows: string, rest = '') =>
    `<x:worksheet xmlns:x="${MAIN}"><x:sheetData>${rows}</x:sheetData>${rest}</x:worksheet>`;
  const part = '/xl/worksheets/sheet1.xml';

  it('says so once a sheet, naming the first', async () => {
    const found = await validate(
      await pack({
        [part]: sheet(
          '<x:row r="5"><x:c r="B5"/><x:c r="A5"/></x:row><x:row r="2"/>',
        ),
        '/xl/worksheets/sheet2.xml': sheet('<x:row r="2"/><x:row r="2"/>'),
      }),
    );
    expect(found).toEqual([
      {
        rule: 'cells-out-of-order',
        part,
        where: 'sheetData/row/c[@r="A5"]',
        message: 'A5 comes after B5 (and 1 more like it)',
      },
    ]);
  });

  it('is about the rows of the sheet and nothing named like them', async () => {
    const back = '<x:row r="5"/><x:row r="2"><x:c r="B2"/></x:row>';
    const formula = '<x:c r="A1"><x:f t="shared" si="0"/></x:c>';
    expect(
      await said({
        // In an extension, in no sheet, and in a part that is no sheet.
        [part]: sheet(
          '<x:row r="9"/>',
          `<x:extLst><x:sheetData>${back}</x:sheetData></x:extLst>${back}${formula}<x:other><x:sheetData>${back}</x:sheetData></x:other>`,
        ),
        '/custom/item1.xml': sheet(back),
      }),
    ).toEqual([]);
  });
});

describe('a table whose columns do not match', () => {
  const table = (ref: string, ids: readonly string[], also = '') => ({
    '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="${ref}"><tableColumns count="9">${ids
      .map((id) => `<tableColumn${id && ` id="${id}"`}/>`)
      .join('')}${also}</tableColumns></table>`,
  });
  const rule = 'table-columns-mismatch';

  it('is said of too few, too many and two of one id', async () => {
    const wide = `${rule} table/tableColumns`;
    expect(await said(table('A1:B3', ['1']))).toEqual([wide]);
    expect(await said(table('A1:B3', ['1', '2', '3']))).toEqual([wide]);
    expect(await said(table('A1:C3', ['1', '01', '1']))).toEqual([
      `${wide}/tableColumn[@id="01"]`,
    ]);
    const [found] = await validate(await pack(table('A1:B3', ['1'])));
    expect(found!.message).toBe(
      "the table's range `A1:B3` is 2 wide, and it lists 1",
    );
  });

  it('is not said of columns that may be in something else', async () => {
    const wrapped =
      '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="x"><tableColumn id="2"/></mc:Choice><mc:Fallback><tableColumn id="2"/></mc:Fallback></mc:AlternateContent>';
    expect(await said(table('A1:B3', ['1'], wrapped))).toEqual([]);
    expect(await said(table('A1:C3', ['1', '1'], wrapped))).toEqual([
      `${rule} table/tableColumns/tableColumn[@id="1"]`,
    ]);
  });

  it('is not said of one Excel takes, or that nobody measured', async () => {
    expect(await said(table('A1:B3', ['2', '1']))).toEqual([]);
    expect(await said(table('A1:B3', ['', 'x']))).toEqual([]);
    expect(await said(table('A1:B3', []))).toEqual([]);
    expect(await said(table('?', ['1']))).toEqual([]);
    expect(
      await said(table('A1:A3', ['1'], '<x:tableColumn xmlns:x="u" id="1"/>')),
    ).toEqual([]);
    expect(
      await said({
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}"><tableColumns><tableColumn/></tableColumns></table>`,
      }),
    ).toEqual([]);
    // Another rule has that one.
    expect(await said(table('B3:A1', ['1']))).toEqual([
      'table-range-backwards B3:A1',
    ]);
  });

  it('is left out when asked', async () => {
    const bytes = await pack(table('A1:B3', ['1']));
    expect(await validate(bytes, { skip: [rule] })).toEqual([]);
  });
});

describe('a data validation with a long string', () => {
  const sheet = (formula: string, at = 'dataValidations') => ({
    '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><${at}><dataValidation sqref="D1"><formula1>${formula}</formula1></dataValidation></${at}></worksheet>`,
  });
  const x = (n: number) => 'x'.repeat(n);
  const found = [
    'validation-string-too-long dataValidation[@sqref="D1"]/formula1',
  ];

  it.each([
    `"${x(256)}"`,
    `"${'\u{1F600}'.repeat(100)}${x(56)}"`,
    `"${x(200)}<!-- -->${x(56)}"`,
    `LEN("${x(256)}")&gt;1`,
    `COUNTIF(SalesOne['#code],"${x(256)}")`,
    `COUNTIF(SalesOne[[#All],['"a"]],"${x(256)}")`,
    `IF('a"b'!A1,"""","${x(256)}")`,
  ])('is said of %s', async (formula) => {
    expect(await said(sheet(formula))).toEqual(found);
  });

  it.each([
    `"${x(255)}"`,
    `"&amp;${x(254)}"`,
    `"${'\u{1F600}'.repeat(100)}${x(55)}"`,
    `"""${x(254)}"`,
    `IF(A1=1,"${x(200)}","${x(200)}")`,
    `'${x(256)}'!A1`,
    `COUNTIF(SalesOne["${x(256)}"],1)`,
    // No formula at all, so not what was measured.
    `"${x(300)}`,
  ])('is not said of %s', async (formula) => {
    expect(await said(sheet(formula))).toEqual([]);
  });

  it('is said of a sheet\u2019s own, and only when asked', async () => {
    const long = `"${x(256)}"`;
    expect(await said(sheet(long, 'other'))).toEqual([]);
    const [held] = Object.values(sheet(long));
    expect(await said({ '/xl/tables/table1.xml': held! })).toEqual([]);
    expect(
      await said({
        '/xl/worksheets/sheet1.xml': held!.replace(' sqref="D1"', ''),
      }),
    ).toEqual([
      'validation-string-too-long dataValidation[@sqref=""]/formula1',
    ]);
    expect(
      await validate(await pack(sheet(long)), {
        skip: ['validation-string-too-long'],
      }),
    ).toEqual([]);
  });
});
