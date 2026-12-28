import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';

import { hasOpenpyxl } from '../testing/external';
import { utf8Encode } from '../util/bytes';
import { ZipReader, zipToBytes } from '../zip';
import { OpcPackage, PACKAGE_ROOT, RelationshipType } from './index';

/**
 * With nothing modelled, every
 * fixture reads and writes back with every part preserved.
 */
const FIXTURES = resolve(import.meta.dirname, '../../../../fixtures');
const manifest = JSON.parse(
  readFileSync(join(FIXTURES, 'manifest.json'), 'utf8'),
) as {
  files: { file: string; excelOpenable: boolean }[];
};

const tmp = mkdtempSync(join(tmpdir(), 'xcelljs-opc-'));
afterAll(() => rmSync(tmp, { recursive: true, force: true }));

describe.each(manifest.files)('$file', ({ file, excelOpenable }) => {
  const bytes = readFileSync(join(FIXTURES, file));

  it('round-trips unmodified with identical parts, order and compressed bytes', async () => {
    const original = await OpcPackage.open(bytes);
    expect(original.isModified).toBe(false);
    const written = await original.write();
    const reread = await OpcPackage.open(written);

    expect(reread.partNames).toEqual(original.partNames);
    for (const part of original.partNames) {
      expect(reread.contentTypeOf(part), part).toBe(
        original.contentTypeOf(part),
      );
      expect(await reread.read(part), part).toEqual(await original.read(part));
    }
    expect(await reread.check()).toEqual(await original.check());

    // Unmodified parts are copied, not recompressed.
    const [a, b] = await Promise.all([
      ZipReader.open(bytes),
      ZipReader.open(written),
    ]);
    for (const entry of a.entries) {
      const copied = b.get(entry.name);
      expect(copied, entry.name).toBeDefined();
      expect((await copied!.raw()).data, entry.name).toEqual(
        (await entry.raw()).data,
      );
    }
    // [Content_Types].xml always comes first, whatever the source order.
    expect(b.entries[0]!.name).toBe('[Content_Types].xml');
  });

  it('writes the same bytes twice (deterministic)', async () => {
    const pkg = await OpcPackage.open(bytes);
    expect(await pkg.write()).toEqual(await pkg.write());
  });

  it('keeps every part when a part is added', async () => {
    const original = await OpcPackage.open(bytes);
    const pkg = await OpcPackage.open(bytes);
    pkg.setPart('/custom/added.xml', utf8Encode('<added/>'), 'application/xml');
    const reread = await OpcPackage.open(await pkg.write());

    const expected = [...original.partNames, '/custom/added.xml'].filter(
      (p) => p !== '/xl/calcChain.xml',
    );
    expect(reread.partNames).toEqual(expected);
    expect(reread.contentTypeOf('/custom/added.xml')).toBe('application/xml');
    for (const part of expected.slice(0, -1)) {
      if (part === '/xl/_rels/workbook.xml.rels') continue; // rewritten when calcChain is dropped
      expect(await reread.read(part), part).toEqual(await original.read(part));
    }
  });

  it.skipIf(!hasOpenpyxl || !excelOpenable)(
    'stays readable by openpyxl after a modified write',
    async () => {
      const pkg = await OpcPackage.open(bytes);
      pkg.setPart(
        '/custom/added.xml',
        utf8Encode('<added/>'),
        'application/xml',
      );
      const path = join(tmp, file.replaceAll('/', '_'));
      writeFileSync(path, await pkg.write());
      const out = execFileSync(
        'python3',
        [
          '-I',
          '-c',
          'import sys, openpyxl; print(len(openpyxl.load_workbook(sys.argv[1]).sheetnames))',
          path,
        ],
        { encoding: 'utf8' },
      );
      expect(Number(out.trim())).toBeGreaterThan(0);
    },
  );
});

describe('preservation policy', () => {
  const xlsm = readFileSync(join(FIXTURES, 'xlsx/synthetic-preservation.xlsm'));

  it('keeps the VBA project, custom XML, orphan parts and directory entries', async () => {
    const reread = await OpcPackage.open(
      await (await OpcPackage.open(xlsm)).write(),
    );
    expect(reread.partNames).toEqual(
      expect.arrayContaining([
        '/xl/vbaProject.bin',
        '/customXml/item1.xml',
        '/customXml/itemProps1.xml',
        '/docProps/custom.xml',
        '/xl/media/이미지.png',
        '/xl/calcChain.xml',
      ]),
    );
    const zip = await ZipReader.open(
      await (await OpcPackage.open(xlsm)).write(),
    );
    expect(zip.get('customXml/')).toBeDefined();
    expect(reread.contentTypeOf('/xl/workbook.xml')).toBe(
      'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
    );
  });

  it('drops the calculation chain only after a modification, and cleans up references to it', async () => {
    const pkg = await OpcPackage.open(xlsm);
    pkg.setPart('/custom/x.xml', utf8Encode('<x/>'), 'application/xml');
    const reread = await OpcPackage.open(await pkg.write());
    expect(reread.has('/xl/calcChain.xml')).toBe(false);
    // The override is gone; only the generic `xml` default would apply now.
    expect(reread.contentTypeOf('/xl/calcChain.xml')).toBe('application/xml');
    const workbookRels = await reread.relationships('/xl/workbook.xml');
    expect(
      workbookRels.some((r) => r.type === RelationshipType.calcChain),
    ).toBe(false);
    expect(workbookRels.some((r) => r.id === 'rIdVba')).toBe(true);
    expect(await reread.check()).toEqual([]);
    // The in-memory package itself is not changed by writing.
    expect(pkg.has('/xl/calcChain.xml')).toBe(true);
  });

  it('can be told to keep stale parts', async () => {
    const pkg = await OpcPackage.open(xlsm);
    pkg.setPart('/custom/x.xml', utf8Encode('<x/>'), 'application/xml');
    const reread = await OpcPackage.open(
      await pkg.write({ dropStaleParts: false }),
    );
    expect(reread.has('/xl/calcChain.xml')).toBe(true);
  });

  it('resolves relationships to parts', async () => {
    const pkg = await OpcPackage.open(xlsm);
    const workbook = await pkg.findTarget(
      PACKAGE_ROOT,
      RelationshipType.officeDocument,
    );
    expect(workbook).toBe('/xl/workbook.xml');
    expect(
      await pkg.findTarget(
        workbook!,
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml',
      ),
    ).toBe('/customXml/item1.xml');
  });
});

describe('defective source packages', () => {
  it('round-trips a part with no content type, reporting it as a warning', async () => {
    const source = await zipToBytes([
      [
        '[Content_Types].xml',
        utf8Encode(
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
            '<Default Extension="xml" ContentType="application/xml"/></Types>',
        ),
      ],
      ['a.xml', utf8Encode('<a/>')],
      ['mystery.bin', new Uint8Array([1, 2, 3])],
    ]);
    const pkg = await OpcPackage.open(source);
    expect(await pkg.check()).toEqual([
      { severity: 'warning', message: '/mystery.bin: no content type' },
    ]);
    const reread = await OpcPackage.open(await pkg.write());
    expect(await reread.read('/mystery.bin')).toEqual(
      new Uint8Array([1, 2, 3]),
    );
  });
});

describe('OpcPackage editing', () => {
  it('creates a package from scratch', async () => {
    const pkg = OpcPackage.create();
    pkg.setPart('/data/a.xml', utf8Encode('<a/>'));
    await pkg.setRelationships(PACKAGE_ROOT, [
      { id: 'rId1', type: 'urn:test', target: 'data/a.xml' },
    ]);
    const reread = await OpcPackage.open(await pkg.write());
    expect(reread.partNames).toEqual(['/data/a.xml', '/_rels/.rels']);
    expect(await reread.findTarget(PACKAGE_ROOT, 'urn:test')).toBe(
      '/data/a.xml',
    );
  });

  it('refuses parts without a content type', () => {
    const pkg = OpcPackage.create();
    expect(() => pkg.setPart('/a.unknown', new Uint8Array(1))).toThrow(
      /no content type/,
    );
  });

  it('removes a part with its relationships part and inbound relationships', async () => {
    const pkg = OpcPackage.create();
    pkg.setPart('/a.xml', utf8Encode('<a/>'));
    pkg.setPart('/b.xml', utf8Encode('<b/>'));
    await pkg.setRelationships(PACKAGE_ROOT, [
      { id: 'rId1', type: 'urn:a', target: 'a.xml' },
      { id: 'rId2', type: 'urn:b', target: 'b.xml' },
      {
        id: 'rId3',
        type: 'urn:web',
        target: 'https://example.com/a.xml',
        targetMode: 'External',
      },
    ]);
    await pkg.setRelationships('/a.xml', [
      { id: 'rId1', type: 'urn:self', target: 'b.xml' },
    ]);
    await pkg.removePart('/a.xml');
    expect(pkg.partNames).toEqual(['/b.xml', '/_rels/.rels']);
    expect((await pkg.relationships()).map((r) => r.id)).toEqual([
      'rId2',
      'rId3',
    ]);
  });
});
