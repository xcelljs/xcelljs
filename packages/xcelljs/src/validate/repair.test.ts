import type { WriteOptions } from './rules';

import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { Workbook } from '../api';
import { OpcPackage, RelationshipType } from '../opc';
import { cpuMillis } from '../testing/cpu';
import { utf8Encode } from '../util/bytes';
import { validate } from './validate';

const SHEET = '/xl/worksheets/sheet1.xml';
const DRAWING = '/xl/drawings/drawing1.xml';
const TABLE = '/xl/tables/table1.xml';
const FIXTURE = readFileSync(
  new URL(
    '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
    import.meta.url,
  ),
);

type Change = (held: string) => string;

/** The fixture with some of its parts written another way. */
async function bent(
  changes: Record<string, Change>,
  also?: (pkg: OpcPackage) => Promise<void>,
): Promise<Uint8Array> {
  const pkg = await OpcPackage.open(FIXTURE);
  for (const [part, change] of Object.entries(changes)) {
    const held = await pkg.readText(part);
    const made = change(held);
    expect(made).not.toBe(held);
    pkg.setPart(part, utf8Encode(made));
  }
  await also?.(pkg);
  return pkg.write({ dropStaleParts: false });
}

const holding =
  (formula: string): Change =>
  (held) =>
    held.replace('<f>SUM(B2:B4)</f>', `<f>${formula}</f>`);

async function fixed(
  bytes: Uint8Array,
  options: WriteOptions = {},
): Promise<OpcPackage> {
  const out = await (
    await Workbook.read(bytes)
  ).write({ ...options, check: 'fix' });
  if (options.skip === undefined) expect(await validate(out)).toEqual([]);
  return OpcPackage.open(out);
}

describe('putting a flag right', () => {
  it('takes the space away and leaves the rest of the part', async () => {
    // Two in one tag, one single-quoted, one spelled as a reference.
    const change =
      (flags: string): Change =>
      (held) =>
        held.replace('<a:xfrm', `<a:xfrm ${flags}`);
    const pkg = await fixed(
      await bent({ [DRAWING]: change(`flipH=" true " flipV='&#32;1'`) }),
    );
    const plain = await (await OpcPackage.open(FIXTURE)).readText(DRAWING);
    expect(await pkg.readText(DRAWING)).toBe(
      change('flipH="true" flipV="1"')(plain),
    );
    // No formula changed, so nothing is asked to be worked out again.
    expect(await pkg.readText('/xl/workbook.xml')).toBe(
      await (await OpcPackage.open(FIXTURE)).readText('/xl/workbook.xml'),
    );
  });

  it.each(['" "', '" yes "', '"\u00a01"'])(
    'refuses %s, which spells no flag',
    async (said) => {
      const wb = await Workbook.read(
        await bent({
          [DRAWING]: (held) => held.replace('<a:xfrm', `<a:xfrm flipH=${said}`),
        }),
      );
      await expect(wb.write({ check: 'fix' })).rejects.toThrow(
        'flag-with-space',
      );
    },
  );
});

describe('an empty list', () => {
  const plain = async () =>
    (await (await OpcPackage.open(FIXTURE)).readText(SHEET)).replace(
      /<cols>.*<\/cols>/su,
      '',
    );
  const listed = async (list: string, also?: (pkg: OpcPackage) => void) => {
    const held = await plain();
    return Workbook.read(
      await bent(
        { [SHEET]: () => held.replace('<sheetData>', `${list}<sheetData>`) },
        async (pkg) => also?.(pkg),
      ),
    );
  };

  it.each([
    ['<cols/>', ''],
    ['<cols xmlns:v="urn:v">\n <![CDATA[ ]]> </cols>', ''],
    [
      '<cols>\n <!-- a <?b?> --> <?keep me?>\n</cols>',
      '<!-- a <?b?> --><?keep me?>',
    ],
    ['<mergeCells count="0"/>', ''],
  ])('refuses a save, and goes when asked: %s', async (list, left) => {
    const wb = await listed(list);
    await expect(wb.write()).rejects.toThrow("check: 'fix' puts it right");
    const bytes = await wb.write({ check: 'fix' });
    expect(await (await OpcPackage.open(bytes)).readText(SHEET)).toBe(
      (await plain()).replace('<sheetData>', `${left}<sheetData>`),
    );
    expect(await validate(bytes)).toEqual([]);
  });

  it.each([
    '<cols xmlns:v="urn:v" v:label="preserve"/>',
    '<cols label="preserve"/>',
    '<cols>words</cols>',
    '<cols><![CDATA[words]]></cols>',
  ])('is not taken out with something in hand: %s', async (list) => {
    const wb = await listed(list);
    await expect(wb.write()).rejects.not.toThrow('puts it right');
    await expect(wb.write({ check: 'fix' })).rejects.toThrow('empty-list');
  });

  it('stays in custom XML, which is no sheet', async () => {
    const part = '/customXml/item1.xml';
    const kept = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols/></worksheet>`;
    const holding = (list: string) =>
      listed(list, (pkg) =>
        pkg.setPart(part, utf8Encode(kept), 'application/xml'),
      );
    const outs = [
      await (await holding('')).write(),
      await (await holding('<cols/>')).write({ check: 'fix' }),
    ];
    for (const out of outs)
      expect(await (await OpcPackage.open(out)).readText(part)).toBe(kept);
  });
});

describe('putting a formula right', () => {
  it.each([
    ['#REF!A1+SUM(B2:B4)', '#REF!+SUM(B2:B4)'],
    ['#REF<!--x-->!A1+1', '#REF<!--x-->!+1'],
    ['#REF!<!--keep-->A1+1', '#REF!<!--keep-->+1'],
    ['#REF!$A<!--A1-->$1<?A1?>+1', '#REF!<!--A1--><?A1?>+1'],
    ['#REF<?probe note?>!A1+1', '#REF<?probe note?>!+1'],
    // Characters read as one, or as two, before the place that is cut.
    ['"&#x1F600;&#66;"&amp;\r\n#REF!A1', '"&#x1F600;&#66;"&amp;\r\n#REF!'],
    [
      '<![CDATA[1+\r\n#REF!A]]>1<![CDATA[+1&2]]>',
      '<![CDATA[1+\r\n#REF!]]><![CDATA[+1&2]]>',
    ],
    ['<![CDATA[#REF!A1]]>+1', '<![CDATA[#REF!]]>+1'],
    ['&#35;REF!A1&amp;"&lt;a&gt;"', '&#35;REF!&amp;"&lt;a&gt;"'],
  ])('writes %s as %s', async (from, to) => {
    const pkg = await fixed(
      await bent({
        [SHEET]: holding(from),
        // The fixture asks already, which would make this say nothing.
        '/xl/workbook.xml': (held) => held.replace(' fullCalcOnLoad="1"', ''),
      }),
    );
    const plain = await (await OpcPackage.open(FIXTURE)).readText(SHEET);
    expect(await pkg.readText(SHEET)).toBe(holding(to)(plain));
    expect(await pkg.readText('/xl/workbook.xml')).toContain(
      'fullCalcOnLoad="1"',
    );
  });

  it('keeps the attributes of a shared formula', async () => {
    const pkg = await fixed(
      await bent({
        [SHEET]: (held) =>
          held.replace(
            '<f>SUM(B2:B4)</f>',
            '<f t="shared" ref="B5:C5" si="0">#REF!A1+1</f>',
          ),
      }),
    );
    expect(await pkg.readText(SHEET)).toContain(
      '<f t="shared" ref="B5:C5" si="0">#REF!+1</f>',
    );
  });

  it('leaves a request to recalculate that is there already', async () => {
    const part = '/xl/workbook.xml';
    const said = await (await OpcPackage.open(FIXTURE)).readText(part);
    expect(said).toContain('fullCalcOnLoad="1"');
    const pkg = await fixed(await bent({ [SHEET]: holding('#REF!A1') }));
    expect(await pkg.readText(part)).toBe(said);
  });

  const inTable =
    (name: string, formula: string): Change =>
    (held) =>
      held.replace(
        '<tableColumn id="2" name="Q1"/>',
        `<tableColumn id="2" name="Q1"><${name}>${formula}</${name}></tableColumn>`,
      );

  it.each(['calculatedColumnFormula', 'totalsRowFormula'])(
    "puts right a table's own %s",
    async (name) => {
      // Lost by itself, with the cell reading well (Excel 16.118, macOS,
      // 2026-12-22), so it is a finding wherever the cell stands.
      const bytes = await bent({ [TABLE]: inTable(name, '#REF!A1+1') });
      expect(await validate(bytes)).toMatchObject([
        {
          rule: 'ref-error-keeps-address',
          part: TABLE,
          where: `tableColumn[@name="Q1"]/${name}`,
        },
      ]);
      const wb = await Workbook.read(bytes);
      await expect(wb.write()).rejects.toThrow('puts it right');
      const pkg = await fixed(bytes);
      expect(await pkg.readText(TABLE)).toContain(`<${name}>#REF!+1</${name}>`);
    },
  );

  it('refuses a cell that is well over a table that is not', async () => {
    const wb = await Workbook.read(
      await bent({
        [SHEET]: holding('#REF!A1+1'),
        [TABLE]: inTable('totalsRowFormula', '#REF!A1#'),
      }),
    );
    await expect(wb.write()).rejects.not.toThrow('puts it right');
    await expect(wb.write({ check: 'fix' })).rejects.toThrow(
      'tableColumn[@name="Q1"]/totalsRowFormula',
    );
  });
});

describe('a file with very many of them', () => {
  it('is put right all the same, one to a cell or all in one', async () => {
    const count = 150_000;
    const rows = Array.from(
      { length: count },
      (_, i) =>
        `<row r="${i + 100}"><c r="A${i + 100}"><f>#REF!A1</f></c></row>`,
    ).join('');
    const began = cpuMillis();
    for (const change of [
      (held: string) => held.replace('</sheetData>', `${rows}</sheetData>`),
      holding(`${'#REF!A1+'.repeat(count / 3)}1`),
    ]) {
      const wb = await Workbook.read(await bent({ [SHEET]: change }));
      await expect(wb.write()).rejects.toThrow('puts it right');
      const pkg = await OpcPackage.open(await wb.write({ check: 'fix' }));
      expect(await pkg.readText(SHEET)).not.toContain('#REF!A1');
    }
    expect(cpuMillis() - began).toBeLessThan(15_000);
  });
});

describe('what a repair leaves alone', () => {
  it('goes around no element inside a formula', async () => {
    const wb = await Workbook.read(
      await bent({ [SHEET]: holding('#REF!A1<b/>') }),
    );
    await expect(wb.write({ check: 'fix' })).rejects.toThrow(
      'ref-error-keeps-address',
    );
  });

  it("leaves somebody else's attribute as it is", async () => {
    const vendor = `<vendor:settings xmlns:vendor="urn:example:vendor" copy=" true " flipH=" 1 "/>`;
    const bytes = await bent({
      [DRAWING]: (held) =>
        held.replace(
          '<xdr:cNvPr id="3" name="Chart 2"/>',
          `<xdr:cNvPr id="3" name="Chart 2"><a:extLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ext uri="{5B1F0C1E-7D7C-4B51-9B0E-0C6E3A6F1234}">${vendor}</a:ext></a:extLst></xdr:cNvPr>`,
        ),
    });
    expect(await validate(bytes)).toEqual([]);
    const pkg = await fixed(bytes);
    expect(await pkg.readText(DRAWING)).toContain(vendor);
  });
});

describe('a save that puts things right', () => {
  const flag: Change = (held) => held.replace('<a:xfrm', '<a:xfrm flipH=" 1 "');

  it('says which findings it put right, and refuses over the rest', async () => {
    const told: (true | undefined)[] = [];
    const wb = await Workbook.read(
      await bent({
        [DRAWING]: flag,
        [TABLE]: (held) => held.replace('ref="A6:D9"', 'ref="A2:B1"'),
      }),
    );
    const saving = wb.write({
      check: 'fix',
      onFindings: (found) => told.push(...found.map((one) => one.fixed)),
    });
    await expect(saving).rejects.toThrow('table-range-backwards');
    await expect(saving).rejects.not.toThrow("check: 'fix'");
    expect(told.sort()).toEqual([true, undefined]);
  });

  it('is offered by a refusal only where it would do', async () => {
    const offered = 'puts it right';
    const all = await Workbook.read(await bent({ [DRAWING]: flag }));
    await expect(all.write()).rejects.toThrow(offered);
    const some = await Workbook.read(
      await bent({
        [DRAWING]: flag,
        [TABLE]: (held) => held.replace('ref="A6:D9"', 'ref="A2:B1"'),
      }),
    );
    await expect(some.write()).rejects.not.toThrow(offered);
  });

  it('leaves a skipped rule and the open workbook as they were', async () => {
    const wb = await Workbook.read(
      await bent({ [DRAWING]: flag, [SHEET]: holding('#REF!A1') }),
    );
    const out = await wb.write({ check: 'fix', skip: ['flag-with-space'] });
    expect((await validate(out)).map((one) => one.rule)).toEqual([
      'flag-with-space',
    ]);
    expect(wb.sheets[0]!.cell('B5').formula).toBe('#REF!A1');
    await expect(wb.write()).rejects.toThrow('ref-error-keeps-address');
  });

  it('writes a file with nothing wrong as any save does', async () => {
    const wb = await Workbook.read(FIXTURE);
    expect(await wb.write({ check: 'fix' })).toEqual(await wb.write());
  });

  it('drops a signature the repair makes false', async () => {
    const origin = '/_xmlsignatures/origin.sigs';
    const bytes = await bent({ [DRAWING]: flag }, async (pkg) => {
      pkg.setPart(
        origin,
        new Uint8Array(),
        'application/vnd.openxmlformats-package.digital-signature-origin',
      );
      await pkg.setRelationships('/', [
        ...(await pkg.relationships()),
        {
          id: 'sig',
          type: RelationshipType.digitalSignatureOrigin,
          target: '_xmlsignatures/origin.sigs',
        },
      ]);
    });
    const kept = await (await Workbook.read(bytes)).write({ check: 'off' });
    expect((await OpcPackage.open(kept)).has(origin)).toBe(true);
    expect((await fixed(bytes)).has(origin)).toBe(false);
  });
});

describe('putting rows and cells in order', () => {
  const rows =
    '<row r="900"><c r="C900"><f>#REF!A1</f></c><c r="A900"><v>1</v></c></row><row r="800"/>';
  const after =
    (added: string): Change =>
    (held) =>
      held.replace('</sheetData>', `${added}</sheetData>`);

  it('moves them, after what else there is to put right in them', async () => {
    const pkg = await fixed(await bent({ [SHEET]: after(rows) }));
    const plain = await (await OpcPackage.open(FIXTURE)).readText(SHEET);
    expect(await pkg.readText(SHEET)).toBe(
      after(
        '<row r="800"/><row r="900"><c r="A900"><v>1</v></c><c r="C900"><f>#REF!</f></c></row>',
      )(plain),
    );
  });

  it.each([
    ['a cell written twice', '<row r="900"><c r="A900"/><c r="A900"/></row>'],
    ['a row that says no number', '<row r="900"/><row r="800"/><row/>'],
    [
      'a shared formula',
      '<row r="900"/><row r="800"><c r="A800"><f t="shared" ref="A800" si="9">1</f></c></row>',
    ],
  ])('refuses a sheet with %s', async (_, added) => {
    const wb = await Workbook.read(await bent({ [SHEET]: after(added) }));
    await expect(wb.write({ check: 'fix' })).rejects.toThrow(
      'cells-out-of-order',
    );
    // An edit writes the sheet anew, and in order.
    wb.sheets[0]!.cell('A901').value = 1;
    expect(await validate(await wb.write())).toEqual([]);
  });
});

describe('giving a table an id of its own', () => {
  /** Three sheets with a table each, all of them with the id 1. */
  async function twice(
    also?: (pkg: OpcPackage) => void | Promise<void>,
  ): Promise<Uint8Array> {
    const wb = new Workbook();
    for (const name of ['One', 'Two', 'Three']) {
      const ws = wb.addSheet(name);
      ws.cell('A1').value = 'h';
      ws.cell('A2').value = 1;
      ws.addTable({ name: `T${name}`, ref: 'A1:A2' });
    }
    const pkg = await OpcPackage.open(await wb.write());
    for (const n of [1, 2, 3]) {
      const part = `/xl/tables/table${n}.xml`;
      const held = await pkg.readText(part);
      pkg.setPart(part, utf8Encode(held.replace(/ id="\d+"/u, ' id="1"')));
    }
    await also?.(pkg);
    return pkg.write();
  }

  it('takes the next no table has', async () => {
    const pkg = await fixed(await twice());
    expect(await idsIn(pkg)).toEqual(['1', '2', '3']);
  });

  const idsIn = async (pkg: OpcPackage) => {
    const ids = [];
    for (const n of [1, 2, 3])
      ids.push(
        / id="(\d+)"/u.exec(await pkg.readText(`/xl/tables/table${n}.xml`))![1],
      );
    return ids;
  };

  it('names the one before it', async () => {
    expect(await validate(await twice())).toEqual(
      [2, 3].map((n) => ({
        rule: 'table-id-repeated',
        part: `/xl/tables/table${n}.xml`,
        where: 'table/@id',
        message: "the table's id `1` is that of /xl/tables/table1.xml too",
      })),
    );
  });

  it('takes `01` for 1, and what is no number for nothing', async () => {
    const spelled = (...ids: string[]) =>
      twice(async (pkg) => {
        for (const [i, id] of ids.entries()) {
          const part = `/xl/tables/table${i + 1}.xml`;
          const held = await pkg.readText(part);
          pkg.setPart(part, utf8Encode(held.replace(' id="1"', ` id="${id}"`)));
        }
      });
    expect(await validate(await spelled('1', '01', '2'))).toHaveLength(1);
    expect(await validate(await spelled('x', 'x', '1'))).toEqual([]);
    expect(await validate(await spelled('x', '1', '1'))).toHaveLength(1);
  });

  it('leaves alone a table its sheet no longer names', async () => {
    const wb = await Workbook.read(
      await twice(async (pkg) => {
        for (const n of [2, 3]) {
          const part = `/xl/worksheets/sheet${n}.xml`;
          const held = await pkg.readText(part);
          const made = held.replace(/<tableParts.*<\/tableParts>/su, '');
          expect(made).not.toBe(held);
          pkg.setPart(part, utf8Encode(made));
        }
      }),
    );
    expect(wb.sheets.map((ws) => ws.tables.length)).toEqual([1, 0, 0]);
    expect(await validate(await wb.write())).toEqual([]);
    const out = await OpcPackage.open(await wb.write({ check: 'fix' }));
    expect(await idsIn(out)).toEqual(['1', '1', '1']);
  });

  it('is not stopped by the relationships of a sheet with no tab', async () => {
    const wb = await Workbook.read(
      await twice(async (pkg) => {
        const sheet = '/xl/worksheets/sheet1.xml';
        pkg.setPart(
          '/xl/worksheets/left.xml',
          await pkg.read(sheet),
          pkg.contentTypeOf(sheet),
        );
        pkg.setPart(
          '/xl/worksheets/_rels/left.xml.rels',
          new Uint8Array([0xff, 0xfe, 0x3c, 0]),
        );
      }),
    );
    await expect(wb.write()).rejects.toThrow('table-id-repeated');
    const out = await OpcPackage.open(await wb.write({ check: 'fix' }));
    expect(await idsIn(out)).toEqual(['1', '2', '3']);
  });

  it('says nothing of one when told to leave the rule out', async () => {
    const skip = ['table-id-repeated'] as const;
    expect(await validate(await twice(), { skip })).toEqual([]);
  });

  it('leaves it to its owner where a slicer may go by it', async () => {
    const wb = await Workbook.read(
      await twice((pkg) =>
        pkg.setPart(
          '/xl/slicerCaches/slicerCache1.xml',
          utf8Encode('<x/>'),
          'application/vnd.ms-excel.slicerCache+xml',
        ),
      ),
    );
    await expect(wb.write({ check: 'fix' })).rejects.toThrow(
      'table-id-repeated',
    );
  });
});

describe('a part the workbook does not lead to', () => {
  /** A file with one table, and one column too many in it. */
  async function wide(
    also: (pkg: OpcPackage) => Promise<void>,
  ): Promise<Uint8Array> {
    const wb = new Workbook();
    const ws = wb.addSheet('One');
    ws.cell('A1').value = 'h';
    ws.cell('A2').value = 1;
    ws.addTable({ name: 'T', ref: 'A1:A2' });
    const pkg = await OpcPackage.open(await wb.write());
    const part = '/xl/tables/table1.xml';
    const held = await pkg.readText(part);
    const made = held.replace(
      '</tableColumns>',
      '<tableColumn id="9" name="z"/></tableColumns>',
    );
    expect(made).not.toBe(held);
    pkg.setPart(part, utf8Encode(made));
    await also(pkg);
    return pkg.write();
  }

  it('says nothing of a table no sheet names', async () => {
    const rules = async (bytes: Uint8Array) =>
      (await validate(bytes)).map((one) => one.rule);
    expect(await rules(await wide(async () => {}))).toEqual([
      'table-columns-mismatch',
    ]);
    const left = await wide(async (pkg) => {
      const sheet = '/xl/worksheets/sheet1.xml';
      const held = await pkg.readText(sheet);
      pkg.setPart(
        sheet,
        utf8Encode(held.replace(/<tableParts.*<\/tableParts>/su, '')),
      );
    });
    expect(await rules(left)).toEqual([]);
    await expect((await Workbook.read(left)).write()).resolves.toBeDefined();
  });

  it.each([
    ['names no relationship', / Id="[^"]*"([^>]*sheet1\.xml)/u, ' Id="gone"$1'],
    ['leads to no part', /sheet1\.xml/u, 'gone.xml'],
  ])('is not told where a tab %s', async (_, from, to) => {
    const bytes = await wide(async (pkg) => {
      const sheet = '/xl/worksheets/sheet1.xml';
      const rels = '/xl/_rels/workbook.xml.rels';
      for (const [part, a, b] of [
        [sheet, '<sheetData', '<cols/><sheetData'],
        [rels, from, to],
      ] as const) {
        const held = await pkg.readText(part);
        const made = held.replace(a, b);
        expect(made).not.toBe(held);
        pkg.setPart(part, utf8Encode(made));
      }
    });
    expect((await validate(bytes)).map((one) => one.rule).sort()).toEqual([
      'empty-list',
      'table-columns-mismatch',
    ]);
  });

  it('counts every table where it cannot be told', async () => {
    const pkg = OpcPackage.create();
    for (const n of [1, 2])
      pkg.setPart(
        `/xl/tables/table${n}.xml`,
        utf8Encode(
          '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1"/>',
        ),
        'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
      );
    expect(
      (await validate(await pkg.write())).map(
        (one) => `${one.rule} ${one.part}`,
      ),
    ).toEqual(['table-id-repeated /xl/tables/table2.xml']);
  });

  it('says nothing of a sheet with no tab, and all of one with', async () => {
    const wb = new Workbook();
    wb.addSheet('One').cell('A1').value = 1;
    const pkg = await OpcPackage.open(await wb.write());
    const sheet = '/xl/worksheets/sheet1.xml';
    const type = pkg.contentTypeOf(sheet);
    const bad = utf8Encode(
      (await pkg.readText(sheet)).replace('<sheetData', '<cols/><sheetData'),
    );
    pkg.setPart('/xl/worksheets/left.xml', bad, type);
    expect(await validate(await pkg.write())).toEqual([]);
    pkg.setPart(sheet, bad);
    expect((await validate(await pkg.write())).map((one) => one.part)).toEqual([
      sheet,
    ]);
  });
});
