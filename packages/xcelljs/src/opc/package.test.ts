import type { RandomAccessSource } from '../zip';

import { describe, expect, it } from 'vitest';

import { collectStream, utf8Decode, utf8Encode } from '../util/bytes';
import { OpcError, XmlError, ZipError } from '../util/errors';
import { ZipReader, zipToBytes } from '../zip';
import { OpcPackage } from './package';
import { PACKAGE_ROOT } from './part-name';
import { RelationshipType, serializeRelationships } from './relationships';

const RELS_TYPE = 'application/vnd.openxmlformats-package.relationships+xml';
const NS_CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WORKBOOK_TYPE = 'application/test.workbook+xml';
const CALC_CHAIN_TYPE = 'application/test.calcChain+xml';

function contentTypes(body: string): string {
  return `<Types xmlns="${NS_CT}">${body}</Types>`;
}

function rels(
  ...items: [id: string, type: string, target: string, mode?: string][]
): string {
  return `<Relationships xmlns="${NS_RELS}">${items
    .map(
      ([id, type, target, mode]) =>
        `<Relationship Id="${id}" Type="${type}" Target="${target}"${mode ? ` TargetMode="${mode}"` : ''}/>`,
    )
    .join('')}</Relationships>`;
}

const DEFAULTS =
  `<Default Extension="rels" ContentType="${RELS_TYPE}"/>` +
  '<Default Extension="xml" ContentType="application/xml"/>';

function zip(
  entries: Record<string, string | Uint8Array>,
): Promise<Uint8Array> {
  return zipToBytes(
    Object.entries(entries).map(
      ([name, data]) =>
        [name, typeof data === 'string' ? utf8Encode(data) : data] as const,
    ),
  );
}

/** A minimal workbook-shaped package with a calculation chain. */
function workbookEntries(): Record<string, string> {
  return {
    '[Content_Types].xml': contentTypes(
      DEFAULTS +
        `<Override PartName="/xl/workbook.xml" ContentType="${WORKBOOK_TYPE}"/>` +
        `<Override PartName="/xl/calcChain.xml" ContentType="${CALC_CHAIN_TYPE}"/>`,
    ),
    '_rels/.rels': rels([
      'rId1',
      RelationshipType.officeDocument,
      'xl/workbook.xml',
    ]),
    'xl/workbook.xml': '<workbook/>',
    'xl/_rels/workbook.xml.rels': rels(
      ['rId1', 'urn:sheet', 'worksheets/sheet1.xml'],
      ['rId2', RelationshipType.calcChain, 'calcChain.xml'],
      ['rId3', 'urn:link', 'https://example.test/', 'External'],
    ),
    'xl/worksheets/sheet1.xml': '<worksheet/>',
    'xl/calcChain.xml': '<calcChain/>',
  };
}

async function openEntries(
  entries: Record<string, string | Uint8Array>,
): Promise<OpcPackage> {
  return OpcPackage.open(await zip(entries));
}

async function zipNames(bytes: Uint8Array): Promise<string[]> {
  return (await ZipReader.open(bytes)).entries.map((e) => e.name);
}

async function rejection(promise: Promise<unknown>): Promise<unknown> {
  try {
    await promise;
  } catch (error) {
    return error;
  }
  throw new Error('expected a rejection');
}

describe('OpcPackage.create', () => {
  it('starts empty and modified, with rels and xml defaults', async () => {
    const pkg = OpcPackage.create();
    expect(pkg.isModified).toBe(true);
    expect(pkg.partNames).toEqual([]);
    expect(pkg.contentTypeOf('/a.xml')).toBe('application/xml');
    expect(pkg.contentTypeOf('/_rels/.rels')).toBe(RELS_TYPE);
    expect(pkg.contentTypeOf('/a.bin')).toBeUndefined();
    expect(await pkg.relationships()).toEqual([]);
    expect(await pkg.check()).toEqual([]);

    const written = await pkg.write();
    expect(await zipNames(written)).toEqual(['[Content_Types].xml']);
    const reread = await OpcPackage.open(written);
    expect(reread.partNames).toEqual([]);
    expect(reread.contentTypeOf('/a.xml')).toBe('application/xml');
  });

  it('writes parts and relationships that read back', async () => {
    const pkg = OpcPackage.create();
    pkg.setPart('/xl/workbook.xml', utf8Encode('<workbook/>'), WORKBOOK_TYPE);
    pkg.setPart(
      '/xl/media/a.bin',
      new Uint8Array([1, 2, 3]),
      'application/octet-stream',
    );
    await pkg.setRelationships(PACKAGE_ROOT, [
      {
        id: 'rId1',
        type: RelationshipType.officeDocument,
        target: 'xl/workbook.xml',
      },
    ]);
    const reread = await OpcPackage.open(await pkg.write());
    expect(reread.partNames).toEqual([
      '/xl/workbook.xml',
      '/xl/media/a.bin',
      '/_rels/.rels',
    ]);
    expect(reread.isModified).toBe(false);
    expect(await reread.readText('/xl/workbook.xml')).toBe('<workbook/>');
    expect(await reread.read('/xl/media/a.bin')).toEqual(
      new Uint8Array([1, 2, 3]),
    );
    expect(reread.contentTypeOf('/xl/workbook.xml')).toBe(WORKBOOK_TYPE);
    expect(reread.contentTypeOf('/_rels/.rels')).toBe(RELS_TYPE);
    expect(
      await reread.findTarget(PACKAGE_ROOT, RelationshipType.officeDocument),
    ).toBe('/xl/workbook.xml');
  });
});

describe('OpcPackage.open', () => {
  it('reads parts in package order, unmodified', async () => {
    const pkg = await openEntries(workbookEntries());
    expect(pkg.isModified).toBe(false);
    expect(pkg.partNames).toEqual([
      '/_rels/.rels',
      '/xl/workbook.xml',
      '/xl/_rels/workbook.xml.rels',
      '/xl/worksheets/sheet1.xml',
      '/xl/calcChain.xml',
    ]);
    expect(pkg.contentTypeOf('/xl/workbook.xml')).toBe(WORKBOOK_TYPE);
    expect(pkg.contentTypeOf('/XL/CALCCHAIN.XML')).toBe(CALC_CHAIN_TYPE);
    expect(pkg.contentTypeOf('/xl/worksheets/sheet1.xml')).toBe(
      'application/xml',
    );
  });

  it('refuses a ZIP without [Content_Types].xml', async () => {
    const error = await rejection(openEntries({ 'a.xml': '<a/>' }));
    expect(error).toBeInstanceOf(OpcError);
    expect((error as Error).message).toBe(
      'not an OPC package: [Content_Types].xml is missing',
    );
  });

  it('finds [Content_Types].xml case-insensitively and copies it as written', async () => {
    const pkg = await openEntries({
      '[content_types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
    });
    expect(pkg.partNames).toEqual(['/a.xml']);
    expect(pkg.contentTypeOf('/a.xml')).toBe('application/xml');
    expect(await zipNames(await pkg.write())).toEqual([
      '[content_types].xml',
      'a.xml',
    ]);

    // Once modified, the stream is regenerated under its canonical name.
    pkg.setPart('/b.xml', utf8Encode('<b/>'));
    expect(await zipNames(await pkg.write())).toEqual([
      '[Content_Types].xml',
      'a.xml',
      'b.xml',
    ]);
  });

  it('refuses part names that differ only by case', async () => {
    const error = await rejection(
      openEntries({
        '[Content_Types].xml': contentTypes(DEFAULTS),
        'a.xml': '<a/>',
        'A.xml': '<a/>',
      }),
    );
    expect(error).toBeInstanceOf(OpcError);
    expect((error as Error).message).toBe(
      'part names differ only by case: /A.xml',
    );
  });

  it('propagates malformed [Content_Types].xml', async () => {
    await expect(
      openEntries({ '[Content_Types].xml': '<Types>' }),
    ).rejects.toThrow(XmlError);
    await expect(
      openEntries({ '[Content_Types].xml': '<Relationships/>' }),
    ).rejects.toThrow(OpcError);
  });

  it('passes ZIP read limits through', async () => {
    const bytes = await zip(workbookEntries());
    await expect(
      OpcPackage.open(bytes, { limits: { maxEntries: 2 } }),
    ).rejects.toThrow(ZipError);
  });

  it('carries directory entries without treating them as parts', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'xl/': new Uint8Array(0),
      'xl/a.xml': '<a/>',
      'xl/b.xml': '<b/>',
    });
    expect(pkg.partNames).toEqual(['/xl/a.xml', '/xl/b.xml']);
    expect(pkg.has('/xl/')).toBe(false);
    expect(await pkg.check()).toEqual([]);
    expect(await zipNames(await pkg.write())).toEqual([
      '[Content_Types].xml',
      'xl/',
      'xl/a.xml',
      'xl/b.xml',
    ]);

    await pkg.removePart('/xl/a.xml');
    expect(await zipNames(await pkg.write())).toEqual([
      '[Content_Types].xml',
      'xl/',
      'xl/b.xml',
    ]);
  });
});

describe('an item whose name leads out of the package', () => {
  it('is kept in the file and is no part', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
      '../../evil.xml': '<b/>',
      '/etc/evil.xml': '<c/>',
    });
    expect(pkg.partNames).toEqual(['/a.xml']);
    expect(pkg.has('/../../evil.xml')).toBe(false);
    pkg.setPart('/a.xml', utf8Encode('<a>1</a>'));
    expect(await zipNames(await pkg.write())).toEqual(
      expect.arrayContaining(['../../evil.xml', '/etc/evil.xml']),
    );
  });
});

describe('reading parts', () => {
  it('looks parts up case-insensitively', async () => {
    const pkg = await openEntries(workbookEntries());
    expect(pkg.has('/XL/Workbook.XML')).toBe(true);
    expect(pkg.has('/xl/missing.xml')).toBe(false);
    expect(await pkg.readText('/XL/WORKBOOK.XML')).toBe('<workbook/>');
    expect(utf8Decode(await pkg.read('/xl/workbook.xml'))).toBe('<workbook/>');
  });

  it('refuses to read a missing part', async () => {
    const pkg = OpcPackage.create();
    await expect(pkg.read('/missing.xml')).rejects.toThrow(OpcError);
    await expect(pkg.readText('/missing.xml')).rejects.toThrow(
      'no such part: /missing.xml',
    );
  });
});

describe('relationships', () => {
  it('reads and caches relationships of the package and of parts', async () => {
    const pkg = await openEntries(workbookEntries());
    const root = await pkg.relationships();
    expect(root).toEqual([
      {
        id: 'rId1',
        type: RelationshipType.officeDocument,
        target: 'xl/workbook.xml',
      },
    ]);
    expect(await pkg.relationships(PACKAGE_ROOT)).toBe(root);
    expect(await pkg.relationships('/XL/workbook.xml')).toHaveLength(3);
    expect(await pkg.relationships('/xl/worksheets/sheet1.xml')).toEqual([]);
  });

  it('resolves targets, returning undefined for external ones', async () => {
    const pkg = await openEntries(workbookEntries());
    const [sheet, calc, link] = await pkg.relationships('/xl/workbook.xml');
    expect(pkg.targetOf('/xl/workbook.xml', sheet!)).toBe(
      '/xl/worksheets/sheet1.xml',
    );
    expect(pkg.targetOf('/xl/workbook.xml', calc!)).toBe('/xl/calcChain.xml');
    expect(pkg.targetOf('/xl/workbook.xml', link!)).toBeUndefined();
    expect(await pkg.findTarget('/xl/workbook.xml', 'urn:sheet')).toBe(
      '/xl/worksheets/sheet1.xml',
    );
    expect(
      await pkg.findTarget('/xl/workbook.xml', 'urn:link'),
    ).toBeUndefined();
    expect(
      await pkg.findTarget('/xl/workbook.xml', 'urn:none'),
    ).toBeUndefined();
  });

  it('reports malformed relationships parts with their name', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': '<Types/>',
    });
    await expect(pkg.relationships()).rejects.toThrow(
      '/_rels/.rels: root element is not <Relationships>',
    );
  });

  it('invalidates the cache when a relationships part is replaced', async () => {
    const pkg = await openEntries(workbookEntries());
    expect(await pkg.relationships()).toHaveLength(1);
    pkg.setPart('/_RELS/.RELS', utf8Encode(rels()));
    expect(await pkg.relationships()).toEqual([]);
  });

  it('replaces relationships, writing the part with the relationships content type', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(''),
      'a.bin': 'x',
    });
    const list = [{ id: 'r1', type: 't', target: 'a.bin' }];
    await pkg.setRelationships(PACKAGE_ROOT, list);
    list.push({ id: 'r2', type: 't', target: 'b.bin' });
    expect(pkg.isModified).toBe(true);
    expect(await pkg.relationships()).toEqual([
      { id: 'r1', type: 't', target: 'a.bin' },
    ]);
    // No "rels" Default in the source, so an Override is recorded.
    expect(pkg.contentTypeOf('/_rels/.rels')).toBe(RELS_TYPE);
    expect(await pkg.readText('/_rels/.rels')).toBe(
      serializeRelationships([{ id: 'r1', type: 't', target: 'a.bin' }]),
    );
  });

  it('keeps a custom content type of an existing relationships part', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(
        DEFAULTS + '<Override PartName="/_rels/.rels" ContentType="custom"/>',
      ),
      '_rels/.rels': rels(),
    });
    await pkg.setRelationships(PACKAGE_ROOT, [
      { id: 'r1', type: 't', target: 'x' },
    ]);
    expect(pkg.contentTypeOf('/_rels/.rels')).toBe('custom');
  });

  it('changes a relationships part where it stands', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels':
        `<Relationships xmlns="${NS_RELS}"><!-- ours -->` +
        '<Relationship Id="r1" Type="t" Target="a.bin"/></Relationships>',
      'a.bin': 'x',
    });
    await pkg.setRelationships(PACKAGE_ROOT, [
      { id: 'r1', type: 't', target: 'a.bin' },
      { id: 'r2', type: 't', target: 'b.bin' },
    ]);
    // What the part carries besides the relationships stays (P2).
    expect(await pkg.readText('/_rels/.rels')).toBe(
      `<Relationships xmlns="${NS_RELS}"><!-- ours -->` +
        '<Relationship Id="r1" Type="t" Target="a.bin"/>' +
        '<Relationship Id="r2" Type="t" Target="b.bin"/></Relationships>',
    );
  });

  it('writes a fresh part where the one it has cannot be read', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      // Bytes that are not text at all, so there is nothing to edit.
      '_rels/.rels': new Uint8Array([0xff, 0xfe, 0xff]),
      'a.bin': 'x',
    });
    const list = [{ id: 'r1', type: 't', target: 'a.bin' }];
    await pkg.setRelationships(PACKAGE_ROOT, list);
    expect(await pkg.readText('/_rels/.rels')).toBe(
      serializeRelationships(list),
    );

    // Text, but not relationships markup: there is nothing to keep.
    const other = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': '<NotRelationships/>',
      'a.bin': 'x',
    });
    await other.setRelationships(PACKAGE_ROOT, list);
    expect(await other.readText('/_rels/.rels')).toBe(
      serializeRelationships(list),
    );
  });

  it('removes the relationships part when no relationships remain', async () => {
    const pkg = await openEntries(workbookEntries());
    await pkg.setRelationships('/xl/workbook.xml', []);
    expect(pkg.has('/xl/_rels/workbook.xml.rels')).toBe(false);
    expect(await pkg.relationships('/xl/workbook.xml')).toEqual([]);

    const empty = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
    });
    await empty.setRelationships(PACKAGE_ROOT, []);
    expect(empty.partNames).toEqual([]);
    expect(empty.isModified).toBe(true);
  });
});

describe('setPart', () => {
  it('adds a part, using the Default content type when none is given', async () => {
    const pkg = await openEntries(workbookEntries());
    pkg.setPart('/xl/styles.xml', utf8Encode('<styleSheet/>'));
    expect(pkg.isModified).toBe(true);
    expect(pkg.partNames.at(-1)).toBe('/xl/styles.xml');
    expect(pkg.contentTypeOf('/xl/styles.xml')).toBe('application/xml');
    expect(await pkg.readText('/xl/styles.xml')).toBe('<styleSheet/>');
  });

  it('replaces an existing part in place, case-insensitively', async () => {
    const pkg = await openEntries(workbookEntries());
    const before = pkg.partNames;
    pkg.setPart('/XL/WORKBOOK.XML', utf8Encode('<workbook a="1"/>'), 'other');
    expect(pkg.partNames).toEqual(before);
    expect(await pkg.readText('/xl/workbook.xml')).toBe('<workbook a="1"/>');
    expect(pkg.contentTypeOf('/xl/workbook.xml')).toBe('other');

    const reread = await OpcPackage.open(
      await pkg.write({ dropStaleParts: false }),
    );
    expect(reread.partNames).toEqual(before);
    expect(await reread.readText('/xl/workbook.xml')).toBe('<workbook a="1"/>');
  });

  it('refuses a part without a content type and leaves the package unchanged', async () => {
    const pkg = await openEntries(workbookEntries());
    expect(() => pkg.setPart('/a.bin', new Uint8Array(1))).toThrow(OpcError);
    expect(() => pkg.setPart('/a.bin', new Uint8Array(1))).toThrow(
      '/a.bin: no content type; pass one to setPart()',
    );
    expect(pkg.has('/a.bin')).toBe(false);
    expect(pkg.isModified).toBe(false);
  });

  it.each(['/[Content_Types].xml', '/[content_types].XML'])(
    'refuses %s, which the package manages',
    async (name) => {
      const pkg = await openEntries(workbookEntries());
      expect(() =>
        pkg.setPart(name, utf8Encode('<Types/>'), 'application/xml'),
      ).toThrow('[Content_Types].xml is managed by the package');
      expect(pkg.has(name)).toBe(false);
      expect(pkg.isModified).toBe(false);
    },
  );

  it.each(['x.bin', '/', '/xl/', '/xl//x.bin', '/xl/../x.bin'])(
    'refuses the invalid part name %s without recording a content type',
    async (name) => {
      const pkg = OpcPackage.create();
      expect(() => pkg.setPart(name, new Uint8Array(1), 'text/plain')).toThrow(
        OpcError,
      );
      expect(pkg.contentTypeOf(name)).toBeUndefined();
      expect(pkg.partNames).toEqual([]);
      const reread = await OpcPackage.open(await pkg.write());
      expect(reread.contentTypeOf(name)).toBeUndefined();
      const types = await (
        await ZipReader.open(await pkg.write())
      )
        .get('[Content_Types].xml')!
        .bytes();
      expect(utf8Decode(types)).not.toContain('Override');
    },
  );
});

describe('removePart', () => {
  it('removes the part, its relationships, its Override and relationships to it', async () => {
    const pkg = await openEntries({
      ...workbookEntries(),
      'xl/worksheets/_rels/sheet1.xml.rels': rels([
        'rId1',
        'urn:x',
        '../calcChain.xml',
      ]),
      'docProps/_rels/app.xml.rels': rels([
        'rId1',
        'urn:x',
        '/XL/CALCCHAIN.XML',
      ]),
    });
    await pkg.removePart('/xl/CalcChain.xml');
    expect(pkg.isModified).toBe(true);
    expect(pkg.has('/xl/calcChain.xml')).toBe(false);
    expect(pkg.contentTypeOf('/xl/calcChain.xml')).toBe('application/xml');
    expect(
      (await pkg.relationships('/xl/workbook.xml')).map((r) => r.id),
    ).toEqual(['rId1', 'rId3']);
    // Relationships parts left empty are removed, even for a missing source.
    expect(pkg.has('/xl/worksheets/_rels/sheet1.xml.rels')).toBe(false);
    expect(pkg.has('/docProps/_rels/app.xml.rels')).toBe(false);
    expect(await pkg.readText('/xl/_rels/workbook.xml.rels')).not.toContain(
      'calcChain',
    );
  });

  it("removes the part's own relationships part", async () => {
    const pkg = await openEntries(workbookEntries());
    await pkg.removePart('/xl/workbook.xml');
    expect(pkg.partNames).toEqual([
      '/xl/worksheets/sheet1.xml',
      '/xl/calcChain.xml',
    ]);
    expect(await pkg.relationships('/xl/workbook.xml')).toEqual([]);
    expect(await pkg.relationships()).toEqual([]);
    expect(await pkg.check()).toEqual([]);
  });

  it('keeps external relationships whose target looks like the part', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
      '_rels/.rels': rels(
        ['r1', 't', 'a.xml', 'External'],
        ['r2', 't', 'a.xml'],
      ),
    });
    await pkg.removePart('/a.xml');
    expect(await pkg.relationships()).toEqual([
      { id: 'r1', type: 't', target: 'a.xml', targetMode: 'External' },
    ]);
  });

  it('refuses to remove a missing part', async () => {
    const pkg = OpcPackage.create();
    await expect(pkg.removePart('/missing.xml')).rejects.toThrow(OpcError);
    await expect(pkg.removePart('/missing.xml')).rejects.toThrow(
      'no such part: /missing.xml',
    );
  });
});

describe('check', () => {
  it('finds nothing wrong with a consistent package', async () => {
    expect(await (await openEntries(workbookEntries())).check()).toEqual([]);
  });

  it('warns about source parts without a content type', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.bin': 'x',
    });
    expect(await pkg.check()).toEqual([
      { severity: 'warning', message: '/a.bin: no content type' },
    ]);
    // Such a source defect is carried through unchanged.
    const reread = await OpcPackage.open(await pkg.write());
    expect(await reread.read('/a.bin')).toEqual(utf8Encode('x'));
  });

  it('warns about relationships parts without a source and dangling targets', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': rels(
        ['r1', 't', 'missing.xml'],
        ['r2', 't', 'http://x.test/', 'External'],
      ),
      'xl/_rels/gone.xml.rels': rels(['r1', 't', '/_rels/.rels']),
      'xl/_rels/.rels': rels(['r9', 't', 'other.xml']),
    });
    expect(await pkg.check()).toEqual([
      {
        severity: 'warning',
        message: '/_rels/.rels: r1 targets missing part /missing.xml',
      },
      {
        severity: 'warning',
        message:
          '/xl/_rels/gone.xml.rels: source part /xl/gone.xml does not exist',
      },
      {
        severity: 'warning',
        message: '/xl/_rels/.rels: source part /xl/ does not exist',
      },
      {
        severity: 'warning',
        message: '/xl/_rels/.rels: r9 targets missing part /xl/other.xml',
      },
    ]);
  });
});

describe('write', () => {
  it('copies an unmodified package verbatim, keeping stale parts', async () => {
    const bytes = await zip(workbookEntries());
    const pkg = await OpcPackage.open(bytes);
    const written = await pkg.write();
    const [a, b] = await Promise.all([
      ZipReader.open(bytes),
      ZipReader.open(written),
    ]);
    expect(b.entries.map((e) => e.name)).toEqual(a.entries.map((e) => e.name));
    for (const entry of a.entries) {
      expect((await b.get(entry.name)!.raw()).data).toEqual(
        (await entry.raw()).data,
      );
    }
  });

  it('writes an unmodified package even if a relationships part is malformed', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
      'xl/_rels/a.xml.rels': '<not-rels/>',
    });
    await expect(pkg.check()).rejects.toThrow(OpcError);
    const reread = await OpcPackage.open(await pkg.write());
    expect(await reread.readText('/xl/_rels/a.xml.rels')).toBe('<not-rels/>');
  });

  it('drops the calculation chain of a modified package, leaving the original intact', async () => {
    const pkg = await openEntries(workbookEntries());
    pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode('<worksheet a="1"/>'));
    const reread = await OpcPackage.open(await pkg.write());
    expect(reread.has('/xl/calcChain.xml')).toBe(false);
    expect(reread.contentTypeOf('/xl/calcChain.xml')).toBe('application/xml');
    expect(
      await reread.findTarget('/xl/workbook.xml', RelationshipType.calcChain),
    ).toBeUndefined();
    expect(await reread.relationships('/xl/workbook.xml')).toHaveLength(2);
    expect(await reread.check()).toEqual([]);

    expect(pkg.has('/xl/calcChain.xml')).toBe(true);
    expect(pkg.contentTypeOf('/xl/calcChain.xml')).toBe(CALC_CHAIN_TYPE);
    expect(await pkg.relationships('/xl/workbook.xml')).toHaveLength(3);
  });

  it('keeps the calculation chain with dropStaleParts: false', async () => {
    const pkg = await openEntries(workbookEntries());
    pkg.setPart('/xl/worksheets/sheet1.xml', utf8Encode('<worksheet a="1"/>'));
    const reread = await OpcPackage.open(
      await pkg.write({ dropStaleParts: false }),
    );
    expect(reread.has('/xl/calcChain.xml')).toBe(true);
  });

  it('tolerates stale-part relationships that point nowhere', async () => {
    const entries = workbookEntries();
    delete entries['xl/calcChain.xml'];
    const pkg = await openEntries(entries);
    pkg.setPart('/new.xml', utf8Encode('<n/>'));
    expect(await zipNames(await pkg.write())).not.toContain('xl/calcChain.xml');

    const noWorkbook = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': rels(
        ['r1', RelationshipType.officeDocument, 'xl/workbook.xml'],
        [
          'r2',
          RelationshipType.digitalSignatureOrigin,
          '_xmlsignatures/origin.sigs',
        ],
      ),
      'xl/_rels/workbook.xml.rels': rels([
        'r1',
        RelationshipType.calcChain,
        'calcChain.xml',
      ]),
      'xl/calcChain.xml': '<calcChain/>',
    });
    noWorkbook.setPart('/new.xml', utf8Encode('<n/>'));
    const reread = await OpcPackage.open(await noWorkbook.write());
    expect(reread.has('/xl/calcChain.xml')).toBe(true);

    const noCalcChain = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': rels([
        'r1',
        RelationshipType.officeDocument,
        'xl/workbook.xml',
      ]),
      'xl/workbook.xml': '<workbook/>',
    });
    noCalcChain.setPart('/new.xml', utf8Encode('<n/>'));
    expect(
      (await OpcPackage.open(await noCalcChain.write())).partNames,
    ).toHaveLength(3);
  });

  it('drops digital signatures of a modified package', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(
        DEFAULTS +
          '<Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/>',
      ),
      '_rels/.rels': rels(
        [
          'r1',
          RelationshipType.digitalSignatureOrigin,
          '_xmlsignatures/origin.sigs',
        ],
        ['r2', 'urn:other', 'keep.xml'],
      ),
      '_xmlsignatures/origin.sigs': '',
      '_xmlsignatures/_rels/origin.sigs.rels': rels(
        ['s1', RelationshipType.digitalSignature, 'sig1.xml'],
        ['s2', RelationshipType.digitalSignature, 'missing.xml'],
        [
          's3',
          RelationshipType.digitalSignature,
          'https://x.test/sig',
          'External',
        ],
        ['s4', 'urn:other', 'notes.xml'],
      ),
      '_xmlsignatures/sig1.xml': '<Signature/>',
      '_xmlsignatures/notes.xml': '<notes/>',
      'keep.xml': '<keep/>',
    });
    pkg.setPart('/keep.xml', utf8Encode('<keep a="1"/>'));
    const reread = await OpcPackage.open(await pkg.write());
    expect(reread.partNames).toEqual([
      '/_rels/.rels',
      '/_xmlsignatures/notes.xml',
      '/keep.xml',
    ]);
    expect(await reread.relationships()).toEqual([
      { id: 'r2', type: 'urn:other', target: 'keep.xml' },
    ]);
  });

  it('ignores a signature origin relationship to a missing part', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': rels([
        'r1',
        RelationshipType.digitalSignatureOrigin,
        'origin.sigs',
      ]),
    });
    pkg.setPart('/a.xml', utf8Encode('<a/>'));
    const reread = await OpcPackage.open(await pkg.write());
    expect(await reread.relationships()).toHaveLength(1);
  });

  it('passes ZIP writer options through', async () => {
    const pkg = OpcPackage.create();
    pkg.setPart('/a.xml', utf8Encode('<a/>'));
    const lastModified = new Date(2020, 5, 15, 10, 30, 0);
    const zipFile = await ZipReader.open(await pkg.write({ lastModified }));
    expect(zipFile.get('a.xml')!.lastModified).toEqual(lastModified);
  });

  it('errors the stream when copying a source part fails', async () => {
    const bytes = await zip(workbookEntries());
    let failing = false;
    const source: RandomAccessSource = {
      size: bytes.byteLength,
      read: async (offset, length) => {
        if (failing) throw new Error('disk gone');
        return bytes.subarray(offset, offset + length);
      },
    };
    const pkg = await OpcPackage.open(source);
    failing = true;
    const stream = await pkg.writeStream();
    await expect(collectStream(stream)).rejects.toThrow('disk gone');
    await expect(pkg.write()).rejects.toThrow('disk gone');
  });

  it('rejects writeStream before streaming when stale-part dropping fails', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      '_rels/.rels': '<Types/>',
    });
    pkg.setPart('/a.xml', utf8Encode('<a/>'));
    await expect(pkg.writeStream()).rejects.toThrow(
      '/_rels/.rels: root element is not <Relationships>',
    );
    // Without stale-part dropping the package is written as is.
    const reread = await OpcPackage.open(
      await pkg.write({ dropStaleParts: false }),
    );
    expect(await reread.readText('/_rels/.rels')).toBe('<Types/>');
  });
});

describe('streaming parts', () => {
  it('streams a part set in memory as well as one read from the file', async () => {
    const pkg = OpcPackage.create();
    pkg.setPart('/a.xml', new TextEncoder().encode('<a/>'), 'application/xml');
    const reopened = await OpcPackage.open(await pkg.write());
    const text = async (stream: ReadableStream<Uint8Array>) =>
      new TextDecoder().decode(await collectStream(stream));
    expect(await text(await pkg.stream('/a.xml'))).toBe('<a/>');
    expect(await text(await reopened.stream('/a.xml'))).toBe('<a/>');
  });
});

describe('forWriting', () => {
  it('gives a copy that the live package can no longer change', async () => {
    // Writing is three steps — commit, look the package over, emit it
    // — and for a package nobody had edited this used to hand back the
    // live object, so a part written between the look and the emit went
    // out behind the check.
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
    });
    const target = await pkg.forWriting();
    pkg.setPart('/b.xml', utf8Encode('<b/>'));
    const names = await zipNames(await target.write());
    expect(names).toContain('a.xml');
    expect(names).not.toContain('b.xml');
  });

  it('copies the parts themselves, not their bytes', async () => {
    const pkg = await openEntries({
      '[Content_Types].xml': contentTypes(DEFAULTS),
      'a.xml': '<a/>',
    });
    const target = await pkg.forWriting();
    expect(utf8Decode(await target.read('/a.xml'))).toBe('<a/>');
  });
});
