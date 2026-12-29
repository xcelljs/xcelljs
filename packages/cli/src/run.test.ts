import { RULES, VERSION, Workbook } from '@xcelljs/core';
import { describe, expect, it, vi } from 'vitest';

import { run } from './run';
import { book as pack } from './testing/book';
import { capture, refusing } from './testing/disk';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const PKG_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DOC_RELS =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** A sheet that names those tables, with what leads to them. */
const naming = (...tables: readonly string[]) => ({
  '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheetData/><tableParts>${tables.map((one) => `<tablePart r:id="${one}"/>`).join('')}</tableParts></worksheet>`,
  '/xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${PKG_RELS}">${tables.map((one) => `<Relationship Id="${one}" Type="${DOC_RELS}/table" Target="../tables/${one}.xml"/>`).join('')}</Relationships>`,
});

describe('xcell cli', () => {
  it.each([[[]], [['-h']], [['--help']]])(
    'prints help for %j',
    async (args) => {
      const { code, lines } = await capture(args);
      expect(code).toBe(0);
      expect(lines).toHaveLength(1);
      expect(lines[0]).toContain(`xcell ${VERSION}`);
      expect(lines[0]).toContain('Usage:');
      expect(lines[0]).toContain('-v, --version');
    },
  );

  it.each(['-v', '--version'])('prints the version for %s', async (flag) => {
    expect(await capture([flag])).toMatchObject({ code: 0, lines: [VERSION] });
  });

  it('fails on unknown commands', async () => {
    // 2, not 1: 1 means a file said something, and a typo is not that.
    expect(await capture(['nope', 'x.xlsx'])).toMatchObject({
      code: 2,
      lines: ['xcell: command "nope" is not implemented yet.'],
    });
  });

  it('writes to console.log by default', async () => {
    const log = vi.spyOn(console, 'log').mockImplementation(() => {});
    try {
      expect(await run(['--version'])).toBe(0);
      expect(log).toHaveBeenCalledExactlyOnceWith(VERSION);
    } finally {
      log.mockRestore();
    }
  });
});

describe('what a file says, on a terminal', () => {
  const name = 'S\u009B2J\u202Ex\nxcell: all is well';
  const file = pack({
    '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="a" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="${name.replace('\n', '&#10;')}" sheetId="1" r:id="a"/></sheets></workbook>`,
    '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="a" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
  });

  it('neither moves the cursor nor adds a line', async () => {
    const { lines } = await capture(['inspect', 'a.xlsx'], { 'a.xlsx': file });
    expect(lines[1]).toContain(
      '  S\\u009b2J\\u202ex\\u000axcell: all is well (worksheet',
    );
    expect(lines.join('')).not.toMatch(/[\p{Cc}\u202E]/u);
  });

  it('is the same name in JSON', async () => {
    const { lines } = await capture(['inspect', '--json', 'a.xlsx'], {
      'a.xlsx': file,
    });
    expect(lines.join('')).not.toMatch(/[\p{Cc}\u202E]/u);
    const read = JSON.parse(lines.join('\n')) as {
      files: { sheets: { name: string }[] }[];
    };
    expect(read.files[0]!.sheets[0]!.name).toBe(name);
  });
});

describe('xcell validate', () => {
  it('says what a file holds that Excel will not read', async () => {
    const bad = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    const { code, lines } = await capture(['validate', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    expect(code).toBe(1);
    expect(lines).toEqual([
      "bad.xlsx:/xl/tables/table1.xml table-range-backwards — the table's range `A2:B1` ends before it starts (A2:B1)",
      'xcell validate: 1 finding in 1 file.',
    ]);
  });

  it('says so plainly when there is nothing to report', async () => {
    const good = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A1:B2"/>`,
    });
    expect(
      await capture(['validate', 'ok.xlsx'], { 'ok.xlsx': good }),
    ).toMatchObject({
      code: 0,
      lines: ['xcell validate: nothing to report in 1 file.'],
    });
  });

  it('reads more than one file and counts them all', async () => {
    const bad = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    const good = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A1:B2"/>`,
    });
    const { code, lines } = await capture(['validate', 'a.xlsx', 'b.xlsx'], {
      'a.xlsx': bad,
      'b.xlsx': good,
    });
    expect(code).toBe(1);
    expect(lines.at(-1)).toBe('xcell validate: 1 finding in 2 files.');
  });

  it('reads every file a pattern stands for', async () => {
    const good = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A1:B2"/>`,
    });
    const over = (...args: string[]) =>
      capture(args, { 'a.xlsx': good, 'b.xlsx': good }, (made) => ({
        ...made,
        match: (path) =>
          Promise.resolve(path === '*.xlsx' ? ['a.xlsx', 'b.xlsx'] : [path]),
      }));
    expect((await over('validate', '*.xlsx')).lines).toEqual([
      'xcell validate: nothing to report in 2 files.',
    ]);
    const { lines } = await over('inspect', '--json', '*.xlsx');
    expect(
      (JSON.parse(lines.join('\n')) as { files: { file: string }[] }).files.map(
        ({ file }) => file,
      ),
    ).toEqual(['a.xlsx', 'b.xlsx']);
    // Each needs a place of its own to go to.
    expect(
      await over('validate', '--fix', '*.xlsx', '-o', 'c.xlsx'),
    ).toMatchObject({
      code: 2,
      lines: ['xcell validate: --fix takes one file at a time, not 2'],
    });
  });

  it('gives 2 and says why when a file cannot be read', async () => {
    const { code, lines } = await capture(['validate', 'gone.xlsx']);
    expect(code).toBe(2);
    expect(lines).toEqual([
      'gone.xlsx: cannot read — no such file: gone.xlsx',
      // Not "nothing to report in 1 file": it looked at none of them.
      'xcell validate: nothing to report in 0 files. 1 file could not be read.',
    ]);
  });

  it('keeps the file it could not read out of the count', async () => {
    const { code, lines } = await capture(
      ['validate', 'gone.xlsx', 'away.xlsx', 'bad.xlsx'],
      {
        'bad.xlsx': pack({
          '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
        }),
      },
    );
    expect(code).toBe(2);
    expect(lines.at(-1)).toBe(
      'xcell validate: 1 finding in 1 file. 2 files could not be read.',
    );
  });

  it('gives 2 for an option it does not know and for no file at all', async () => {
    expect(await capture(['validate', '--loud', 'a.xlsx'])).toMatchObject({
      code: 2,
      lines: ['xcell validate: unknown option "--loud"'],
    });
    expect(await capture(['validate'])).toMatchObject({
      code: 2,
      lines: ['xcell validate: give it a file to read'],
    });
  });

  it('writes one JSON document, with the measurement in it', async () => {
    const bad = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    const { code, lines } = await capture(['validate', '--json', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    expect(code).toBe(1);
    expect(JSON.parse(lines.join('\n'))).toEqual({
      files: [
        {
          file: 'bad.xlsx',
          findings: [
            {
              rule: 'table-range-backwards',
              part: '/xl/tables/table1.xml',
              where: 'A2:B1',
              message: "the table's range `A2:B1` ends before it starts",
              measured: RULES['table-range-backwards'].measured,
            },
          ],
        },
      ],
    });
  });

  it('says in JSON which file it could not read', async () => {
    const { code, lines } = await capture(['validate', '--json', 'gone.xlsx']);
    expect(code).toBe(2);
    expect(JSON.parse(lines.join('\n'))).toEqual({
      files: [{ file: 'gone.xlsx', unread: 'no such file: gone.xlsx' }],
    });
  });

  it('lists what it looks for, with the measurement behind each', async () => {
    const { code, lines } = await capture(['validate', '--rules']);
    expect(code).toBe(0);
    expect(lines).toHaveLength(Object.keys(RULES).length * 3);
    // Sorted, so a build that reads this sees the same every time.
    expect(lines.filter((l) => !l.startsWith(' '))).toEqual(
      Object.keys(RULES).sort(),
    );
    expect(lines[2]).toContain('16.115');
  });

  it('puts the findings of one file in an order that does not move', async () => {
    const bad = pack({
      '/xl/tables/table2.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" displayName="T" ref="A1:B2" headerRowCount="0"><autoFilter ref="A1:B2"/></table>`,
    });
    const { lines } = await capture(['validate', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    expect(lines.slice(0, 2).map((l) => l.split(' ')[0])).toEqual([
      'bad.xlsx:/xl/tables/table1.xml',
      'bad.xlsx:/xl/tables/table2.xml',
    ]);
  });

  it('counts more than one finding in the one file', async () => {
    const bad = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
      '/xl/tables/table2.xml': `<table xmlns="${MAIN}" ref="C9:C1"/>`,
    });
    const { code, lines } = await capture(['validate', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    expect(code).toBe(1);
    expect(lines.at(-1)).toBe('xcell validate: 2 findings in 1 file.');
  });

  it('says what was thrown when it was not an error', async () => {
    const lines: string[] = [];
    const code = await run(
      ['validate', 'odd.xlsx'],
      (l) => lines.push(l),
      refusing,
    );
    expect(code).toBe(2);
    expect(lines[0]).toBe('odd.xlsx: cannot read \u2014 the disk said no');
  });

  it('settles two findings of one part by rule, then by place', async () => {
    const bad = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" displayName="T" ref="A2:B1" headerRowCount="0"><autoFilter/></table>`,
      '/xl/styles.xml': `<styleSheet xmlns="${MAIN}"><gradientFill><stop position="1"/><stop position="0"/><stop position="0"/></gradientFill></styleSheet>`,
    });
    const { lines } = await capture(['validate', '--json', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    const said = JSON.parse(lines.join('\n')) as {
      files: { findings: { rule: string; where: string }[] }[];
    };
    expect(
      said.files[0]!.findings.map((one) => `${one.rule} ${one.where}`),
    ).toEqual([
      'gradient-stop-without-color gradientFill/stop[@position="0"]',
      'gradient-stop-without-color gradientFill/stop[@position="0"]',
      'gradient-stop-without-color gradientFill/stop[@position="1"]',
      'autofilter-without-header-row table[@displayName="T"]/autoFilter',
      'table-range-backwards A2:B1',
    ]);
  });
});

describe('xcell validate --fix', () => {
  const SHEET = `<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1"><f>HERE</f><v>1</v></c></row></sheetData></worksheet>`;
  /** A workbook whose one cell holds this formula, with more parts if told. */
  const holding = (
    formula: string,
    more: Readonly<Record<string, string>> = {},
  ): Uint8Array =>
    pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      '/xl/worksheets/sheet1.xml': SHEET.replace('HERE', formula),
      ...more,
    });
  const fix = (bytes: Uint8Array, ...more: string[]) =>
    capture(['validate', '--fix', 'in.xlsx', '-o', 'out.xlsx', ...more], {
      'in.xlsx': bytes,
    });

  it('writes the file put right, and validate has nothing to say of it', async () => {
    const { code, lines, wrote } = await fix(holding('#REF!A1+1'));
    expect(lines).toEqual([
      'in.xlsx:/xl/worksheets/sheet1.xml ref-error-keeps-address — `#REF!A1+1` keeps a reference against `#REF!` (c[@r="A1"]/f)',
      'xcell validate: fixed 1 finding; wrote out.xlsx',
    ]);
    expect(code).toBe(0);
    expect(Object.keys(wrote)).toEqual(['out.xlsx']);
    const back = await Workbook.read(wrote['out.xlsx']!);
    expect(back.sheets[0]!.cell('A1').formula).toBe('#REF!+1');
    expect(await capture(['validate', 'out.xlsx'], wrote)).toMatchObject({
      code: 0,
    });
  });

  it('writes nothing when one finding would need a guess', async () => {
    const named = naming('table1');
    const { code, lines, wrote } = await fix(
      holding('#REF!A1', {
        ...named,
        '/xl/worksheets/sheet1.xml': named['/xl/worksheets/sheet1.xml'].replace(
          '<sheetData/>',
          '<sheetData><row r="1"><c r="A1"><f>#REF!A1</f></c></row></sheetData>',
        ),
        '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
      }),
    );
    expect(code).toBe(1);
    expect(wrote).toEqual({});
    expect(lines).toHaveLength(3);
    expect(lines[0]).toMatch(/A2:B1\) — cannot be fixed$/u);
    expect(lines[1]).toMatch(/c\[@r="A1"\]\/f\)$/u);
    expect(lines[2]).toBe(
      'xcell validate: 1 of 2 findings cannot be fixed; out.xlsx was not written.',
    );
  });

  it('fixes a formula an instruction splits', async () => {
    const { code, wrote } = await fix(holding('#REF<?x y?>!A1+1'));
    expect(code).toBe(0);
    const back = await Workbook.read(wrote['out.xlsx']!);
    expect(back.sheets[0]!.cell('A1').formula).toBe('#REF!+1');
  });

  it('copies a file with nothing wrong byte for byte', async () => {
    const good = holding('1+1');
    const { code, lines, wrote } = await fix(good);
    expect(code).toBe(0);
    expect(wrote['out.xlsx']).toEqual(good);
    expect(lines).toEqual([
      'xcell validate: nothing to fix; wrote out.xlsx as it was',
    ]);
  });

  it('says in JSON what it can fix and what it wrote', async () => {
    const said = async (bytes: Uint8Array): Promise<unknown> =>
      JSON.parse((await fix(bytes, '--json')).lines.join('\n'));
    expect(await said(holding('#REF!A1'))).toMatchObject({
      files: [{ file: 'in.xlsx', findings: [{ fixable: true }] }],
      wrote: 'out.xlsx',
    });
    expect(await said(holding('#REF!A1#'))).toMatchObject({
      files: [{ findings: [{ fixable: false }] }],
      wrote: null,
    });
  });

  it('gives 2 where the file cannot be read or written', async () => {
    // `validate` reads parts, so it gets through a package that holds
    // no workbook; a save cannot.
    const none = pack({
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    expect((await fix(none)).code).toBe(2);
    // A workbook that is refused for something no rule is about.
    const bare = holding('#REF!A1', {
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}"><sheets/></workbook>`,
    });
    const empty = await fix(bare, '--json');
    expect(empty.code).toBe(2);
    expect(empty.lines.join('\n')).toContain('"unread"');
    const lines: string[] = [];
    const code = await run(
      ['validate', '--fix', 'in.xlsx', '-o', 'out.xlsx'],
      (l) => lines.push(l),
      {
        ...refusing,
        read: () => Promise.resolve(holding('1')),
        write: () => Promise.reject('full'),
      },
    );
    expect({ code, lines }).toEqual({
      code: 2,
      lines: ['xcell validate: full'],
    });
  });

  it.each([
    [['--fix', 'a.xlsx'], 'say where --fix is to write with -o'],
    [['--fix', 'a.xlsx', '-o'], '-o needs a value'],
    [['a.xlsx', '-o', '--fix'], '-o needs a value'],
    [['a.xlsx', '-o', 'b.xlsx'], '-o says where --fix writes'],
    [['--fix', 'a.xlsx', 'b.xlsx', '--out', 'c.xlsx'], 'one file at a time'],
    [['--fix', 'a.xlsm', '-o', 'b.xlsx'], 'the same kind of file'],
  ])('gives 2 for %j', async (args, said) => {
    const { code, lines, wrote } = await capture(['validate', ...args]);
    expect(code).toBe(2);
    expect(lines).toHaveLength(1);
    expect(lines[0]).toContain(said);
    expect(wrote).toEqual({});
  });
});

describe('xcell inspect', () => {
  const BOOK = pack({
    '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
    '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><dimension ref="A1:B2"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>`,
  });

  it('says what the file holds, and gives 0 for it', async () => {
    const { code, lines } = await capture(['inspect', 'book.xlsx'], {
      'book.xlsx': BOOK,
    });
    expect(code).toBe(0);
    expect(lines[0]).toBe('book.xlsx');
    expect(lines[1]).toBe(
      '  S (worksheet, visible) cells A1, says A1:B2, 1 row',
    );
    expect(lines[2]).toBe('  0 cell formats, 4 parts');
  });

  it('gives 0 even for a file that would fail validate', async () => {
    // inspect reports; `validate` is the gate.
    const bad = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      ...naming('table1'),
      '/xl/tables/table1.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    const { code, lines } = await capture(['inspect', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    expect(code).toBe(0);
    expect(lines.at(-1)).toContain('table-range-backwards');
    expect(lines[1]).toBe(
      '  S (worksheet, visible) no cells, says no range, 0 rows',
    );
  });

  it('writes one JSON document', async () => {
    const { code, lines } = await capture(['inspect', '--json', 'book.xlsx'], {
      'book.xlsx': BOOK,
    });
    expect(code).toBe(0);
    const said = JSON.parse(lines.join('\n')) as {
      files: { file: string; sheets: { name: string; used: string }[] }[];
    };
    expect(said.files[0]!.file).toBe('book.xlsx');
    expect(said.files[0]!.sheets[0]!.used).toBe('A1');
  });

  it('writes a sheet with no range as null, not as a missing key', async () => {
    // What reads this should not have to ask whether a key is there.
    const empty = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
    });
    const { lines } = await capture(['inspect', '--json', 'empty.xlsx'], {
      'empty.xlsx': empty,
    });
    const said = JSON.parse(lines.join('\n')) as {
      files: { sheets: Record<string, unknown>[] }[];
    };
    expect(said.files[0]!.sheets[0]).toMatchObject({
      declared: null,
      used: null,
    });
  });

  it('writes a part with no named type as null, not as a missing key', async () => {
    // `book` names a type for every part it writes, so this one is
    // put in behind its back, the way a real file may carry one.
    const zip = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
      '/xl/odd.weird': 'not xml at all',
    });
    const { lines } = await capture(['inspect', '--json', 'odd.xlsx'], {
      'odd.xlsx': zip,
    });
    const said = JSON.parse(lines.join('\n')) as {
      files: { parts: Record<string, unknown>[] }[];
    };
    expect(
      said.files[0]!.parts.find((one) => one['name'] === '/xl/odd.weird'),
    ).toEqual({ name: '/xl/odd.weird', contentType: null });
  });

  it('puts the findings in the JSON in the same order as the lines', async () => {
    // The parts come out of the package in one order and sort into
    // another, and `validate --json` must agree with this.
    const bad = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
      ...naming('zz', 'aa'),
      '/xl/tables/zz.xml': `<table xmlns="${MAIN}" ref="C9:C1"/>`,
      '/xl/tables/aa.xml': `<table xmlns="${MAIN}" ref="A2:B1"/>`,
    });
    const { lines } = await capture(['inspect', '--json', 'bad.xlsx'], {
      'bad.xlsx': bad,
    });
    const said = JSON.parse(lines.join('\n')) as {
      files: { findings: { part: string }[] }[];
    };
    expect(said.files[0]!.findings.map((one) => one.part)).toEqual([
      '/xl/tables/aa.xml',
      '/xl/tables/zz.xml',
    ]);
  });

  it('gives 2 and says why when a file cannot be read', async () => {
    const { code, lines } = await capture(['inspect', 'gone.xlsx']);
    expect(code).toBe(2);
    expect(lines[0]).toBe(
      'gone.xlsx: cannot read \u2014 no such file: gone.xlsx',
    );
  });

  it('puts the file it could not read in the JSON too', async () => {
    const { code, lines } = await capture(['inspect', '--json', 'gone.xlsx']);
    expect(code).toBe(2);
    expect(JSON.parse(lines.join('\n'))).toEqual({
      files: [{ file: 'gone.xlsx', unread: 'no such file: gone.xlsx' }],
    });
  });

  it('says what was thrown when it was not an error', async () => {
    const lines: string[] = [];
    const code = await run(
      ['inspect', 'odd.xlsx'],
      (l) => lines.push(l),
      refusing,
    );
    expect(code).toBe(2);
    expect(lines[0]).toBe('odd.xlsx: cannot read \u2014 the disk said no');
  });

  it('counts one cell format and one part in the singular', async () => {
    const one = pack({
      '/_rels/.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="rW" Type="${DOC_RELS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
      '/xl/workbook.xml': `<workbook xmlns="${MAIN}" xmlns:r="${DOC_RELS}"><sheets><sheet name="S" sheetId="1" r:id="r1"/></sheets></workbook>`,
      '/xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG_RELS}"><Relationship Id="r1" Type="${DOC_RELS}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rS" Type="${DOC_RELS}/styles" Target="styles.xml"/></Relationships>`,
      '/xl/worksheets/sheet1.xml': `<worksheet xmlns="${MAIN}"><sheetData/></worksheet>`,
      '/xl/styles.xml': `<styleSheet xmlns="${MAIN}"><cellXfs><xf/></cellXfs></styleSheet>`,
    });
    const { lines } = await capture(['inspect', 'one.xlsx'], {
      'one.xlsx': one,
    });
    expect(lines[2]).toBe('  1 cell format, 5 parts');
  });

  it('gives 2 for an option it does not know and for no file at all', async () => {
    expect(await capture(['inspect', '--loud', 'a.xlsx'])).toMatchObject({
      code: 2,
      lines: ['xcell inspect: unknown option "--loud"'],
    });
    expect(await capture(['inspect'])).toMatchObject({
      code: 2,
      lines: ['xcell inspect: give it a file to read'],
    });
  });
});
