import { describe, expect, it } from 'vitest';

import { NS_MAIN, NS_RELATIONSHIPS } from '../codec/namespace';
import { OpcPackage, REL } from '../opc';
import { utf8Encode } from '../util/bytes';
import { linked } from './linked';

const S = 'application/vnd.openxmlformats-officedocument.spreadsheetml.';

/** A workbook whose tabs are `sheets`, each with two tables beside it. */
async function book(sheets: readonly string[]): Promise<OpcPackage> {
  const pkg = OpcPackage.create();
  pkg.setPart(
    '/xl/workbook.xml',
    utf8Encode(
      `<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheets>${sheets
        .map((_, i) => `<sheet name="S${i}" sheetId="${i + 1}" r:id="r${i}"/>`)
        .join('')}</sheets></workbook>`,
    ),
    `${S}sheet.main+xml`,
  );
  await pkg.setRelationships('/', [
    { id: 'r', type: `${REL}officeDocument`, target: 'xl/workbook.xml' },
  ]);
  // Listed the other way round, so that the order is seen to be the tabs'.
  await pkg.setRelationships(
    '/xl/workbook.xml',
    sheets
      .map((_, i) => ({
        id: `r${i}`,
        type: `${REL}worksheet`,
        target: `s${i}.xml`,
      }))
      .reverse(),
  );
  for (const [i, text] of sheets.entries()) {
    pkg.setPart(`/xl/s${i}.xml`, utf8Encode(text), `${S}worksheet+xml`);
    for (const name of [`a${i}`, `b${i}`])
      pkg.setPart(`/xl/${name}.xml`, utf8Encode('<x/>'), `${S}table+xml`);
    pkg.setPart('/xl/p.xml', utf8Encode('<x/>'), 'application/xml');
    await pkg.setRelationships(`/xl/s${i}.xml`, [
      { id: 'a', type: `${REL}table`, target: `a${i}.xml` },
      { id: 'b', type: `${REL}table`, target: `/xl/b${i}.xml` },
      { id: 'p', type: `${REL}drawing`, target: 'p.xml' },
      { id: 'gone', type: `${REL}table`, target: 'gone.xml' },
      {
        id: 'x',
        type: `${REL}table`,
        target: 'http://example.com/',
        targetMode: 'External',
      },
    ]);
  }
  return pkg;
}

const linkedTables = async (pkg: OpcPackage) => (await linked(pkg))?.tables;

const sheet = (rest: string) =>
  `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_RELATIONSHIPS}"><sheetData/>${rest}</worksheet>`;
const part = (id: string) => `<tablePart r:id="${id}"/>`;

describe('linked', () => {
  it('gives those the sheets name, tab after tab', async () => {
    expect(
      await linkedTables(
        await book([
          sheet(`<tableParts>${part('b')}${part('a')}</tableParts>`),
          sheet(''),
          `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData/><x:tableParts xmlns:q="${NS_RELATIONSHIPS}"><x:tablePart q:id="a"/></x:tableParts></x:worksheet>`,
        ]),
      ),
    ).toEqual(['/xl/b0.xml', '/xl/a0.xml', '/xl/a2.xml']);
  });

  it('takes nothing else for a table', async () => {
    expect(
      await linkedTables(
        await book([
          sheet(
            `<tableParts><o:tablePart xmlns:o="urn:o" r:id="a"/></tableParts>` +
              `<extLst><tableParts>${part('a')}</tableParts></extLst>`,
          ),
        ]),
      ),
    ).toEqual([]);
  });

  it.each([
    ['no relationship', part('none')],
    ['what is no table', part('p')],
    ['somewhere outside', part('x')],
    ['a part that is not there', part('gone')],
    ['nothing at all', '<tablePart/>'],
  ])('can tell nothing where a sheet names %s', async (_, one) => {
    const good = sheet(`<tableParts>${part('a')}</tableParts>`);
    const pkg = await book([good, sheet(`<tableParts>${one}</tableParts>`)]);
    expect(await linked(pkg)).toBeUndefined();
  });

  it('can tell nothing where a sheet cannot be read', async () => {
    const good = sheet(`<tableParts>${part('a')}</tableParts>`);
    expect(await linked(await book([good, '<worksheet']))).toBeUndefined();
    const pkg = await book([good, sheet('')]);
    const bytes = new Uint8Array([0xff, 0xfe, 0x3c, 0]);
    // This one names no table, so what it relates to does not matter.
    pkg.setPart('/xl/_rels/s1.xml.rels', bytes);
    expect(await linkedTables(pkg)).toEqual(['/xl/a0.xml']);
    pkg.setPart('/xl/_rels/s0.xml.rels', bytes);
    expect(await linked(pkg)).toBeUndefined();
  });

  it('goes by a tab that holds no cells', async () => {
    const pkg = await book([sheet(''), sheet('')]);
    const [one, two] = await pkg.relationships('/xl/workbook.xml');
    await pkg.setRelationships('/xl/workbook.xml', [
      { ...one!, type: `${REL}chartsheet` },
      two!,
    ]);
    expect((await linked(pkg))?.sheets).toEqual(['/xl/s0.xml']);
  });

  it('gives the sheets that have a tab', async () => {
    const pkg = await book([sheet(''), sheet('')]);
    pkg.setPart('/xl/left.xml', utf8Encode(sheet('')), `${S}worksheet+xml`);
    expect((await linked(pkg))?.sheets).toEqual(['/xl/s0.xml', '/xl/s1.xml']);
  });

  it('can tell nothing without a workbook that names a sheet', async () => {
    expect(await linked(OpcPackage.create())).toBeUndefined();
    const pkg = await book([]);
    expect(await linked(pkg)).toBeUndefined();
    pkg.setPart('/xl/workbook.xml', utf8Encode('<workbook'));
    expect(await linked(pkg)).toBeUndefined();
  });
});
