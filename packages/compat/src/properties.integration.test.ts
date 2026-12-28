/**
 * What a workbook says about itself through the compat surface, against
 * what ExcelJS 4.4.0 gave for the same code (measured 2026-11-30).
 */
import { describe, expect, it } from 'vitest';

import { Workbook } from './index';
import { partOf, repack } from './testing/package';

async function reread(wb: Workbook): Promise<Workbook> {
  const read = new Workbook();
  await read.xlsx.load(await wb.xlsx.writeBuffer());
  return read;
}

describe('workbook properties', () => {
  it('says what ExcelJS says before anything is set', () => {
    const wb = new Workbook();
    // The boxes Excel shows are empty text; nobody wrote it, nobody
    // changed it last, and it has not been printed.
    expect([
      wb.title,
      wb.subject,
      wb.keywords,
      wb.category,
      wb.description,
    ]).toEqual(['', '', '', '', '']);
    expect([wb.creator, wb.lastModifiedBy, wb.lastPrinted]).toEqual([
      undefined,
      undefined,
      undefined,
    ]);
    // ExcelJS says nothing of these three either, until it is told.
    expect([wb.language, wb.revision, wb.contentStatus]).toEqual([
      undefined,
      undefined,
      undefined,
    ]);
    // ExcelJS stamps a new workbook with the moment it was made, both
    // dates alike.
    expect(wb.created).toBeInstanceOf(Date);
    expect(wb.modified).toEqual(wb.created);
  });

  it('carries every field to the file and back', async () => {
    const wb = new Workbook();
    wb.creator = 'Me';
    wb.lastModifiedBy = 'Her';
    wb.created = new Date(Date.UTC(1985, 8, 30));
    wb.modified = new Date(Date.UTC(2020, 0, 2, 3, 4, 5, 678));
    wb.lastPrinted = new Date(Date.UTC(2016, 8, 27));
    wb.title = 'T';
    wb.subject = 'Sub';
    wb.keywords = 'k1 k2';
    wb.category = 'Cat';
    wb.description = 'D';
    wb.language = 'ko-KR';
    wb.revision = 7;
    wb.contentStatus = 'Draft';
    wb.addWorksheet('S').getCell('A1').value = 1;
    // What was set reads back as it was given, to the millisecond.
    expect(wb.modified).toEqual(new Date(Date.UTC(2020, 0, 2, 3, 4, 5, 678)));

    const back = await reread(wb);
    expect([
      back.creator,
      back.lastModifiedBy,
      back.title,
      back.subject,
    ]).toEqual(['Me', 'Her', 'T', 'Sub']);
    expect([back.keywords, back.category, back.description]).toEqual([
      'k1 k2',
      'Cat',
      'D',
    ]);
    expect(back.created).toEqual(new Date(Date.UTC(1985, 8, 30)));
    expect(back.lastPrinted).toEqual(new Date(Date.UTC(2016, 8, 27)));
    // A file holds the time to the second, as Excel and ExcelJS write it.
    expect(back.modified).toEqual(new Date(Date.UTC(2020, 0, 2, 3, 4, 5)));
    // `cp:revision` is text in the file and a number here, as ExcelJS
    // reads one (4.4.0 measured, 2026-12-08).
    expect([back.language, back.revision, back.contentStatus]).toEqual([
      'ko-KR',
      7,
      'Draft',
    ]);
    const core = partOf(
      new Uint8Array(await wb.xlsx.writeBuffer()),
      'docProps/core.xml',
    )!;
    expect(core).toContain('<dc:language>ko-KR</dc:language>');
    expect(core).toContain('<cp:revision>7</cp:revision>');
    expect(core).toContain('<cp:contentStatus>Draft</cp:contentStatus>');
  });

  it('reads a revision the file does not spell as a number', async () => {
    // `cp:revision` is text in the file, and ExcelJS reads it with
    // `parseInt(text || '0', 10)`. compat reads it the same way, so
    // every text below gives the same number in both (4.4.0 measured,
    // 2026-12-08): an element written empty says 0, where a missing
    // one says nothing at all.
    const table: readonly (readonly [string, number])[] = [
      ['7', 7],
      [' 7 ', 7],
      ['1.5', 1],
      ['3abc', 3],
      ['.5', Number.NaN],
      ['-1.5', -1],
      ['0x10', 0],
      ['1e3', 1],
      ['abc', Number.NaN],
      ['   ', Number.NaN],
      ['Infinity', Number.NaN],
      ['', 0],
    ];
    const wb = new Workbook();
    wb.revision = 1;
    wb.addWorksheet('S').getCell('A1').value = 1;
    const written = await wb.xlsx.writeBuffer();
    const spelt = (text: string) =>
      repack(new Uint8Array(written), {
        'docProps/core.xml': (bytes) =>
          new TextEncoder().encode(
            new TextDecoder()
              .decode(bytes)
              .replace(
                '<cp:revision>1</cp:revision>',
                `<cp:revision>${text}</cp:revision>`,
              ),
          ),
      });
    const read1 = async (text: string) => {
      const read = new Workbook();
      await read.xlsx.load(spelt(text));
      return [text, read.revision] as const;
    };
    // Every row at once, so a change shows every text it moved.
    expect(await Promise.all(table.map(([text]) => read1(text)))).toEqual(
      table.map(([text, number]) => [text, number]),
    );
    // Nobody said anything, so the file keeps its own text.
    const read = new Workbook();
    await read.xlsx.load(spelt('abc'));
    expect(
      partOf(
        new Uint8Array(await read.xlsx.writeBuffer()),
        'docProps/core.xml',
      ),
    ).toContain('<cp:revision>abc</cp:revision>');
  });

  it('takes the revision off again', async () => {
    const wb = new Workbook();
    wb.creator = 'Me';
    wb.revision = 4;
    wb.addWorksheet('S').getCell('A1').value = 1;
    wb.revision = undefined;
    expect(wb.revision).toBeUndefined();
    const core = partOf(
      new Uint8Array(await wb.xlsx.writeBuffer()),
      'docProps/core.xml',
    )!;
    expect(core).toContain('<dc:creator>Me</dc:creator>');
    expect(core).not.toContain('<cp:revision>');
  });

  it('refuses a revision that is not a whole number', () => {
    const wb = new Workbook();
    expect(() => {
      (wb as unknown as { revision: unknown }).revision = '7';
    }).toThrow(/revision is a whole number/);
    // ExcelJS drops a `NaN` as it writes and puts `Infinity` into the
    // file, where it reads back as `NaN` (4.4.0 measured, 2026-12-08).
    // Writing a word no reader can read is worse than saying so here.
    expect(() => {
      wb.revision = Number.NaN;
    }).toThrow(/revision is a whole number/);
    expect(() => {
      wb.revision = Number.POSITIVE_INFINITY;
    }).toThrow(/revision is a whole number/);
    // ExcelJS writes `1.5` and then reads 1 back out of its own file;
    // a number that does not come back is not written here.
    expect(() => {
      wb.revision = 1.5;
    }).toThrow(/revision is a whole number/);
    // `String(1e21)` is `1e+21`, and ExcelJS writes that and reads 1
    // back out of its own file (4.4.0 measured, 2026-12-08).
    expect(() => {
      wb.revision = 1e21;
    }).toThrow(/revision is a whole number/);
    // A revision of 0 is a number somebody said, so it is written —
    // ExcelJS drops it, since its writer passes over anything falsy.
    wb.revision = 0;
    expect(wb.revision).toBe(0);
  });

  it('writes nothing about itself unless it is told something', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const quiet = await wb.xlsx.writeBuffer();
    // ExcelJS writes a creator of "Unknown" and the moment of writing
    // into every file; compat writes what it was told and no more
    // (apps/docs/migration.md).
    expect(partOf(quiet, 'docProps/core.xml')).toBeUndefined();
    wb.creator = 'Me';
    const told = partOf(await wb.xlsx.writeBuffer(), 'docProps/core.xml');
    expect(told).toContain('<dc:creator>Me</dc:creator>');
    expect(told).not.toContain('dcterms:created');
  });

  it('says only what the file says once one is loaded', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    const back = await reread(wb);
    // ExcelJS reads the file over its own constructor's values, so a
    // file that says nothing leaves nothing (4.4.0 measured).
    expect([back.creator, back.title, back.created, back.modified]).toEqual([
      undefined,
      undefined,
      undefined,
      undefined,
    ]);
    // The same for the two in docProps/app.xml, which such a file does
    // not have at all (ExcelJS reading one: both undefined, 4.4.0
    // measured).
    expect([back.company, back.manager]).toEqual([undefined, undefined]);
  });

  it('takes a field off again', async () => {
    const wb = new Workbook();
    wb.addWorksheet('S').getCell('A1').value = 1;
    wb.creator = 'Me';
    wb.title = 'T';
    wb.lastPrinted = new Date(Date.UTC(2016, 8, 27));
    const back = await reread(wb);
    back.creator = undefined;
    back.lastPrinted = undefined;
    expect([back.creator, back.lastPrinted]).toEqual([undefined, undefined]);
    const written = await reread(back);
    expect([written.creator, written.lastPrinted]).toEqual([
      undefined,
      undefined,
    ]);
    expect(written.title).toBe('T');
  });

  it('refuses what cannot be written', () => {
    const wb = new Workbook();
    expect(() => {
      wb.created = new Date('nope');
    }).toThrow(/created must be a valid Date/);
    expect(() => {
      wb.creator = 'a\u0000b';
    }).toThrow(/U\+0000/);
    expect(wb.creator).toBeUndefined();
  });

  it('counts dates the other way, and says so when it is too late', async () => {
    const wb = new Workbook();
    expect(wb.properties.date1904).toBe(false);
    wb.properties.date1904 = true;
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = new Date(Date.UTC(2020, 0, 1));
    const back = await reread(wb);
    expect(back.properties.date1904).toBe(true);
    expect(back.getWorksheet('S')!.getCell('A1').value).toEqual(
      new Date(Date.UTC(2020, 0, 1)),
    );
    // ExcelJS holds the dates themselves and can change the system at any
    // time; a file holds the days since the start it names, so compat
    // says so rather than moving every date by four years.
    expect(() => {
      back.properties.date1904 = false;
    }).toThrow(/holds a date/);
  });

  it('puts the date system back without moving the dates', async () => {
    const made = new Workbook();
    made.addWorksheet('S').getCell('A1').value = 1;
    // A file that says nothing about the date system at all, as a writer
    // that leaves `workbookPr` out writes one.
    const part = 'xl/workbook.xml';
    const bare = repack(await made.xlsx.writeBuffer(), {
      [part]: (held) =>
        new TextEncoder().encode(
          new TextDecoder().decode(held).replace(/<workbookPr[^>]*\/>/, ''),
        ),
    });
    expect(partOf(bare, part)).not.toContain('workbookPr');

    const wb = new Workbook();
    await wb.xlsx.load(bare);
    wb.properties.date1904 = true;
    wb.properties.date1904 = false;
    expect(wb.properties.date1904).toBe(false);
    const ws = wb.getWorksheet('S')!;
    ws.getCell('A2').value = new Date(Date.UTC(2020, 0, 1));
    const back = await reread(wb);
    expect(back.properties.date1904).toBe(false);
    expect(back.getWorksheet('S')!.getCell('A2').value).toEqual(
      new Date(Date.UTC(2020, 0, 1)),
    );
  });

  it('says who the company and the manager are', async () => {
    const wb = new Workbook();
    // ExcelJS's own constructor leaves both as empty text, and writes
    // `<Company></Company><Manager></Manager>` into every file it saves
    // (4.4.0 measured); compat writes what it was told and no more.
    expect([wb.company, wb.manager]).toEqual(['', '']);
    wb.addWorksheet('S').getCell('A1').value = 1;
    expect(partOf(await wb.xlsx.writeBuffer(), 'docProps/app.xml')).toBe(
      undefined,
    );
    wb.company = 'Acme';
    wb.manager = 'Boss';
    // These two are the only fields of docProps/app.xml the workbook
    // says; what a file already holds there is kept as it is.
    const told = partOf(await wb.xlsx.writeBuffer(), 'docProps/app.xml');
    expect(told).toContain('<Company>Acme</Company>');
    expect(told).toContain('<Manager>Boss</Manager>');
    expect(told).not.toContain('TitlesOfParts');

    const back = await reread(wb);
    expect([back.company, back.manager]).toEqual(['Acme', 'Boss']);
    back.manager = undefined;
    expect(back.manager).toBeUndefined();
    const written = await reread(back);
    expect([written.company, written.manager]).toEqual(['Acme', undefined]);
  });

  it('asks Excel to recalculate as it opens the file', async () => {
    const wb = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = 1;
    expect(wb.calcProperties.fullCalcOnLoad).toBe(false);
    wb.calcProperties.fullCalcOnLoad = true;
    const back = await reread(wb);
    // ExcelJS writes this and does not read it back ({} on load, 4.4.0
    // measured); compat reads it from the file it is in.
    expect(back.calcProperties.fullCalcOnLoad).toBe(true);
    back.calcProperties.fullCalcOnLoad = false;
    expect((await reread(back)).calcProperties.fullCalcOnLoad).toBe(false);
  });
});
