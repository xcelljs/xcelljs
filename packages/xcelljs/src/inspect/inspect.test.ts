import { describe, expect, it } from 'vitest';

import { OpcPackage } from '../opc';
import { ZipReader, zipToBytes } from '../zip';
import { inspect } from './inspect';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const XML = 'application/xml';
const SHEET_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';
const CHART_TYPE =
  'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';

interface Tab {
  readonly name: string;
  readonly body: string;
  readonly state?: 'hidden' | 'veryHidden';
  readonly chart?: boolean;
}

/**
 * A package holding a workbook and the tabs a case names, with the
 * relationships that tie them together.
 */
async function book(
  tabs: readonly Tab[],
  styles?: string,
): Promise<Uint8Array> {
  const pkg = OpcPackage.create();
  const put = (name: string, body: string, type = XML): void => {
    pkg.setPart(name, new TextEncoder().encode(body), type);
  };
  put(
    '/_rels/.rels',
    `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  const entries = tabs
    .map(
      (tab, n) =>
        `<sheet name="${tab.name}" sheetId="${String(n + 1)}" r:id="r${String(n + 1)}"${tab.state === undefined ? '' : ` state="${tab.state}"`}/>`,
    )
    .join('');
  put(
    '/xl/workbook.xml',
    `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets>${entries}</sheets></workbook>`,
  );
  put(
    '/xl/_rels/workbook.xml.rels',
    `<Relationships xmlns="${PKG_RELS}">${tabs
      .map(
        (tab, n) =>
          `<Relationship Id="r${String(n + 1)}" Type="${DOC_RELS}/${tab.chart === true ? 'chartsheet' : 'worksheet'}" Target="${tab.chart === true ? 'chartsheets' : 'worksheets'}/sheet${String(n + 1)}.xml"/>`,
      )
      .join(
        '',
      )}${styles === undefined ? '' : `<Relationship Id="rS" Type="${DOC_RELS}/styles" Target="styles.xml"/>`}</Relationships>`,
  );
  for (const [n, tab] of tabs.entries())
    put(
      `/xl/${tab.chart === true ? 'chartsheets' : 'worksheets'}/sheet${String(n + 1)}.xml`,
      tab.body,
      tab.chart === true ? CHART_TYPE : SHEET_TYPE,
    );
  if (styles !== undefined) put('/xl/styles.xml', styles);
  return pkg.write();
}

const SHEET_OVERRIDE = `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="${SHEET_TYPE}"/>`;
const XML_DEFAULT = `<Default Extension="xml" ContentType="${XML}"/>`;

/** A worksheet holding the given `<sheetData>` and nothing else. */
function sheet(rows: string, declared?: string): string {
  return (
    `<worksheet xmlns="${MAIN}">` +
    (declared === undefined ? '' : `<dimension ref="${declared}"/>`) +
    `<sheetData>${rows}</sheetData></worksheet>`
  );
}

describe('saying what a file holds', () => {
  it('names each tab, its kind and where it is', async () => {
    const got = await inspect(
      await book([
        { name: 'One', body: sheet('') },
        {
          name: 'Pictures',
          body: `<chartsheet xmlns="${MAIN}"/>`,
          chart: true,
        },
        { name: 'Away', body: sheet(''), state: 'veryHidden' },
      ]),
    );
    expect(
      got.sheets.map(
        (one) => `${one.name} ${one.kind} ${one.state} ${one.part}`,
      ),
    ).toEqual([
      'One worksheet visible /xl/worksheets/sheet1.xml',
      'Pictures chartsheet visible /xl/chartsheets/sheet2.xml',
      'Away worksheet veryHidden /xl/worksheets/sheet3.xml',
    ]);
  });

  it('counts the range the cells cover', async () => {
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(
            `<row r="2"><c r="B2"><v>1</v></c><c r="D2"><v>2</v></c></row>` +
              `<row r="7"><c r="C7"><v>3</v></c></row>`,
          ),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('B2:D7');
    expect(got.sheets[0]!.rows).toBe(2);
  });

  it('places a cell the file does not say the place of', async () => {
    // `<row>` and `<c>` may both leave out `r`. The decoder that reads
    // a sheet already knows where such a cell sits, so this does not
    // work it out a second way.
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(`<row><c><v>1</v></c><c><v>2</v></c></row>`),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('A1:B1');
  });

  it('keeps what the file claims apart from what it holds', async () => {
    // A `<dimension>` wider than the cells is not a fault: Excel reads
    // the cells. Both are reported and neither is called wrong.
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(`<row r="1"><c r="A1"><v>1</v></c></row>`, 'A1:H21'),
        },
      ]),
    );
    expect(got.sheets[0]!.declared).toBe('A1:H21');
    expect(got.sheets[0]!.used).toBe('A1');
    expect(got.findings).toEqual([]);
  });

  it('refuses a worksheet that holds no `<sheetData>`', async () => {
    // The decoder that reads the rows will not have one without it,
    // and inspect does not paper over that.
    await expect(
      inspect(
        await book([
          {
            name: 'S',
            body: `<worksheet xmlns="${MAIN}"><sheetPr/></worksheet>`,
          },
        ]),
      ),
    ).rejects.toThrow('<sheetData>');
  });

  it('says nothing of a range for a sheet with no cell in it', async () => {
    const got = await inspect(await book([{ name: 'S', body: sheet('') }]));
    expect(got.sheets[0]!.used).toBeUndefined();
    expect(got.sheets[0]!.rows).toBe(0);
  });

  it('says nothing of a range for a tab that has no cells at all', async () => {
    const got = await inspect(
      await book([
        { name: 'P', body: `<chartsheet xmlns="${MAIN}"/>`, chart: true },
      ]),
    );
    expect(got.sheets[0]!.used).toBeUndefined();
    expect(got.sheets[0]!.declared).toBeUndefined();
    expect(got.sheets[0]!.rows).toBe(0);
  });

  it('takes the corners from the cells wherever they come', async () => {
    // Files list rows and cells in order, but nothing says they must.
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(
            `<row r="5"><c r="D5"><v>1</v></c><c r="B5"><v>2</v></c></row>` +
              `<row r="2"><c r="F2"><v>3</v></c></row>`,
          ),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('B2:F5');
  });

  it('falls back to the relationship where the content type is not one it knows', async () => {
    const bytes = await book([{ name: 'S', body: sheet('') }]);
    const pkg = await OpcPackage.open(bytes);
    pkg.setPart(
      '/xl/worksheets/sheet1.xml',
      new TextEncoder().encode(sheet('')),
      XML,
    );
    const got = await inspect(await pkg.write());
    expect(got.sheets[0]!.kind).toBe('worksheet');
  });

  it('says `other` for a tab it can place by neither', async () => {
    const bytes = await book([
      { name: 'P', body: `<chartsheet xmlns="${MAIN}"/>`, chart: true },
    ]);
    const pkg = await OpcPackage.open(bytes);
    pkg.setPart(
      '/xl/chartsheets/sheet1.xml',
      new TextEncoder().encode(`<chartsheet xmlns="${MAIN}"/>`),
      XML,
    );
    const got = await inspect(await pkg.write());
    expect(got.sheets[0]!.kind).toBe('other');
  });

  it('reads a range spelled with another prefix for the same namespace', async () => {
    // A file may bind SpreadsheetML to more than one prefix. What
    // places an element is the namespace its prefix resolves to, never
    // the prefix the root happened to pick.
    const got = await inspect(
      await book([
        {
          name: 'S',
          body:
            `<worksheet xmlns="${MAIN}" xmlns:x="${MAIN}">` +
            `<x:dimension ref="A1:H21"/>` +
            `<sheetData><row r="2"><c r="D2"><v>2</v></c></row></sheetData>` +
            `</worksheet>`,
        },
      ]),
    );
    expect(got.sheets[0]!.declared).toBe('A1:H21');
  });

  it('counts a cell format spelled with another prefix for the same namespace', async () => {
    const got = await inspect(
      await book(
        [{ name: 'S', body: sheet('') }],
        `<styleSheet xmlns="${MAIN}" xmlns:x="${MAIN}"><cellXfs count="2"><xf/><x:xf/></cellXfs></styleSheet>`,
      ),
    );
    expect(got.cellFormats).toBe(2);
  });

  it('does not take an `<xf>` of another namespace for a cell format', async () => {
    const got = await inspect(
      await book(
        [{ name: 'S', body: sheet('') }],
        `<styleSheet xmlns="${MAIN}" xmlns:z="urn:z"><cellXfs count="2"><xf/><z:xf/></cellXfs></styleSheet>`,
      ),
    );
    expect(got.cellFormats).toBe(1);
  });

  it('names a tab spelled with another prefix for the same namespace', async () => {
    // One level up from the cells, and the same rule: a tab dropped
    // for its prefix would be a whole sheet gone without a word.
    const bytes = await book([
      { name: 'A', body: sheet('') },
      { name: 'B', body: sheet('') },
    ]);
    const pkg = await OpcPackage.open(bytes);
    const book2 = (await pkg.readText('/xl/workbook.xml'))
      .replace(`xmlns="${MAIN}"`, `xmlns="${MAIN}" xmlns:x="${MAIN}"`)
      .replace('<sheet name="B"', '<x:sheet name="B"');
    pkg.setPart('/xl/workbook.xml', new TextEncoder().encode(book2), XML);
    const got = await inspect(await pkg.write());
    expect(got.sheets.map((one) => one.name)).toEqual(['A', 'B']);
  });

  it('counts a cell spelled with another prefix for the same namespace', async () => {
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(
            `<row r="2"><x:c r="B2"><v>1</v></x:c><c r="D2"><v>2</v></c></row>`,
          ).replace(`xmlns="${MAIN}"`, `xmlns="${MAIN}" xmlns:x="${MAIN}"`),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('B2:D2');
  });

  it('counts a row spelled with another prefix for the same namespace', async () => {
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(
            `<x:row r="1"><x:c r="A1"/></x:row><row r="3"><c r="C3"/></row>`,
          ).replace(`xmlns="${MAIN}"`, `xmlns="${MAIN}" xmlns:x="${MAIN}"`),
        },
      ]),
    );
    expect(got.sheets[0]!.rows).toBe(2);
    expect(got.sheets[0]!.used).toBe('A1:C3');
  });

  it('does not take a cell of another namespace for one of the sheet', async () => {
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(`<row r="2"><z:c r="B2"/><c r="D2"/></row>`).replace(
            `xmlns="${MAIN}"`,
            `xmlns="${MAIN}" xmlns:z="urn:z"`,
          ),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('D2');
  });

  it('does not take a cell of a row of another namespace for one', async () => {
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(
            `<z:row><c r="A1"/></z:row><row r="4"><c r="B4"/></row>`,
          ).replace(`xmlns="${MAIN}"`, `xmlns="${MAIN}" xmlns:z="urn:z"`),
        },
      ]),
    );
    expect(got.sheets[0]!.rows).toBe(1);
    expect(got.sheets[0]!.used).toBe('B4');
  });

  it('puts a cell on the row its `<row>` says, not the one its own `r` does', async () => {
    // The codec reads it this way too: only the column comes from the
    // cell, so a later row with no number follows the `<row>` before.
    const got = await inspect(
      await book([
        {
          name: 'S',
          body: sheet(`<row r="2"><c r="B5"/></row><row><c/></row>`),
        },
      ]),
    );
    expect(got.sheets[0]!.used).toBe('A2:B3');
  });

  it('refuses a cell whose reference is not an address', async () => {
    await expect(
      inspect(
        await book([
          { name: 'S', body: sheet(`<row r="1"><c r="zz"/></row>`) },
        ]),
      ),
    ).rejects.toThrow('invalid cell reference: zz');
  });

  it('refuses a row whose number is not one', async () => {
    await expect(
      inspect(
        await book([{ name: 'S', body: sheet(`<row r="0"><c/></row>`) }]),
      ),
    ).rejects.toThrow('invalid row number: 0');
  });

  it('refuses a part that is not a worksheet at all', async () => {
    await expect(
      inspect(
        await book([{ name: 'S', body: `<styleSheet xmlns="${MAIN}"/>` }]),
      ),
    ).rejects.toThrow('is not a worksheet');
  });

  it('counts the cell formats the file lists, not the number it claims', async () => {
    const got = await inspect(
      await book(
        [{ name: 'S', body: sheet('') }],
        `<styleSheet xmlns="${MAIN}"><cellStyleXfs><xf/></cellStyleXfs><cellXfs count="9"><xf/><xf/><xf/></cellXfs></styleSheet>`,
      ),
    );
    expect(got.cellFormats).toBe(3);
  });

  it('counts none where the file has no styles part', async () => {
    const got = await inspect(await book([{ name: 'S', body: sheet('') }]));
    expect(got.cellFormats).toBe(0);
  });

  it('places a tab whose part names no type by its relationship', async () => {
    // `[Content_Types].xml` may leave a part out. The relationship
    // still says what the tab is, so the tab is still read.
    const entries = new Map<string, Uint8Array>();
    const reader = await ZipReader.open(
      await book([{ name: 'S', body: sheet('<row r="1"><c r="A1"/></row>') }]),
    );
    for (const entry of reader.entries) {
      const bytes = await entry.bytes();
      entries.set(
        entry.name,
        entry.name === '[Content_Types].xml'
          ? new TextEncoder().encode(
              new TextDecoder()
                .decode(bytes)
                .replace(SHEET_OVERRIDE, '')
                .replace(XML_DEFAULT, ''),
            )
          : bytes,
      );
    }
    const got = await inspect(await zipToBytes(entries));
    expect(got.sheets[0]!.kind).toBe('worksheet');
    expect(got.sheets[0]!.used).toBe('A1');
  });

  it('lists a part whose type the package does not name', async () => {
    // `[Content_Types].xml` need not name every part a file carries.
    // Such a part is carried through like any other (P2), so leaving
    // it off the list would be a lie about what the file holds.
    const entries = new Map<string, Uint8Array>();
    const reader = await ZipReader.open(
      await book([{ name: 'S', body: sheet('') }]),
    );
    for (const entry of reader.entries)
      entries.set(entry.name, await entry.bytes());
    entries.set('xl/odd.weird', new Uint8Array([1, 2, 3]));
    const got = await inspect(await zipToBytes(entries));
    expect(got.parts.find((one) => one.name === '/xl/odd.weird')).toEqual({
      name: '/xl/odd.weird',
      contentType: undefined,
    });
  });

  it('lists every part by name, in an order that does not move', async () => {
    const got = await inspect(await book([{ name: 'S', body: sheet('') }]));
    expect(got.parts.map((one) => one.name)).toEqual([
      '/_rels/.rels',
      '/xl/_rels/workbook.xml.rels',
      '/xl/workbook.xml',
      '/xl/worksheets/sheet1.xml',
    ]);
    expect(
      got.parts.find((one) => one.name === '/xl/worksheets/sheet1.xml')
        ?.contentType,
    ).toBe(SHEET_TYPE);
  });

  it('hands back what validate says about the same file', async () => {
    const body = `<worksheet xmlns="${MAIN}"><cols/><sheetData/></worksheet>`;
    const got = await inspect(await book([{ name: 'S', body }]));
    expect(got.findings.map((one) => one.rule)).toEqual(['empty-list']);
  });
});
