import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { inspect } from '../inspect';
import { OpcPackage } from '../opc';
import { utf8Encode } from '../util/bytes';
import { validate } from '../validate';
import { WorkbookReader } from './stream-reader';
import { Workbook } from './workbook';

const FIXTURE = resolve(
  import.meta.dirname,
  '../../../../fixtures/xlsx/xlsxwriter-features.xlsx',
);
const HOST = 'http://169.254.169.254/';

/** The fixture, with every relationship of its sheet's parts and more pointing at an address. */
async function hostile(): Promise<Uint8Array> {
  const pkg = await OpcPackage.open(readFileSync(FIXTURE));
  for (const source of [
    '/',
    '/xl/workbook.xml',
    '/xl/worksheets/sheet1.xml',
    '/xl/drawings/drawing1.xml',
    '/xl/charts/chart1.xml',
  ]) {
    const held = await pkg.relationships(source);
    await pkg.setRelationships(source, [
      ...held.map((one) =>
        one.type.endsWith('/image')
          ? { ...one, target: `${HOST}held`, targetMode: 'External' as const }
          : one,
      ),
      ...[
        'image',
        'hyperlink',
        'externalLink',
        'package',
        'attachedTemplate',
      ].map((type, i) => ({
        id: `far${i}`,
        type: `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${type}`,
        target: HOST + type,
        targetMode: 'External' as const,
      })),
    ]);
  }
  const sheet = '/xl/worksheets/sheet1.xml';
  const text = await pkg.readText(sheet);
  pkg.setPart(
    sheet,
    utf8Encode(
      text.replace(
        '</sheetData>',
        `<row r="900"><c r="A900"><f>WEBSERVICE("${HOST}")</f></c></row></sheetData>`,
      ),
    ),
  );
  return pkg.write();
}

describe('the addresses a workbook holds', () => {
  afterEach(() => vi.unstubAllGlobals());

  it('are never fetched, whatever is done with it', async () => {
    const bytes = await hostile();
    const reached = vi.fn(() => {
      throw new Error('an address was fetched');
    });
    for (const name of ['fetch', 'XMLHttpRequest', 'WebSocket', 'EventSource'])
      vi.stubGlobal(name, reached);

    const wb = await Workbook.read(bytes);
    const [sheet] = wb.sheets;
    expect(sheet!.cell('A900').value).toMatchObject({
      formula: expect.stringContaining(HOST),
    });
    for (const { id } of sheet!.images)
      expect(await sheet!.imageData(id)).toBeUndefined();
    void sheet!.hyperlinks;
    sheet!.cell('A1').value = 'edited';
    wb.copySheet(wb.sheets[1]!.name, 'Copy');
    await Workbook.read(await wb.write());
    const reader = await WorkbookReader.open(bytes);
    for (const one of reader.sheets) {
      for await (const _ of one.rows());
      await one.info();
    }
    await validate(bytes);
    await inspect(bytes);
    expect(reached).not.toHaveBeenCalled();
  });
});
