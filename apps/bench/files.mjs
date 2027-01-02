// Edits every workbook of a folder and says what came of it: for each file,
// one cell changed, one row put in and one sheet renamed, each from the file
// as it was. The result is validated, and what it carries is counted against
// the original: parts such as charts and macros, and elements such as merges
// and validations.
//
//   pnpm --filter @xcelljs/core --filter @xcelljs/compat build
//   pnpm --filter @xcelljs/bench files ~/workbooks
//   pnpm --filter @xcelljs/bench files ~/workbooks --library compat   # or exceljs
//   pnpm --filter @xcelljs/bench files ~/workbooks --json report.json
//   pnpm --filter @xcelljs/bench files ~/workbooks --list   # which number is which file
//
// Nothing is written to the folder. The report holds no file names and
// nothing out of a cell: files are numbered, parts and elements are named
// from the lists here, and of an error's message only the words the
// libraries themselves use are kept. `--list` prints names, on the screen
// only. That a result opens in Excel without a repair is not checked here.
import { Workbook as CoreWorkbook, XcellError, inspect } from '@xcelljs/core';
import { execFile } from 'node:child_process';
import { readFileSync, readdirSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import { availableParallelism } from 'node:os';
import { dirname, extname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { inflateRawSync } from 'node:zlib';

import { answer, table } from './measure.mjs';

const here = fileURLToPath(import.meta.url);
const LIBRARIES = ['core', 'compat', 'exceljs'];
const JOBS = {
  cell: 'Change a cell',
  row: 'Insert a row',
  rename: 'Rename a sheet',
};
/** As long as one file may take; past it, it counts as an error. */
const TIME_LIMIT = 120_000;

/** What a part is, by what its content type holds. The first that fits. */
const PARTS = [
  ['calcChain', undefined], // Excel builds it again
  ['vbaProject', 'macros'],
  ['pivotCache', 'pivot caches'],
  ['pivotTable', 'pivot tables'],
  ['chartsheet', 'chart sheets'],
  ['chartstyle', 'chart styles'],
  ['chartcolorstyle', 'chart styles'],
  ['chart', 'charts'],
  ['threadedcomments', 'threaded comments'],
  ['comments', 'notes'],
  ['vmlDrawing', 'note and control shapes'],
  ['drawing', undefined], // what is on it is counted; Google writes empty ones
  ['image/', 'pictures'],
  ['table+xml', 'tables'],
  ['slicer', 'slicers'],
  ['timeline', 'timelines'],
  ['printerSettings', 'printer settings'],
  ['externalLink', 'links to workbooks'],
  ['connections', 'connections'],
  ['queryTable', 'query tables'],
  ['customXml', 'custom XML'],
  ['ctrlProp', 'form controls'],
  ['controlproperties', 'form controls'],
  ['activeX', 'ActiveX controls'],
  ['oleObject', 'embedded objects'],
  ['theme', 'themes'],
  ['sheetMetadata', 'array metadata'],
  ['worksheet', 'sheets'],
  ['sharedStrings', undefined], // text may move into the cells
];

/** Elements whose number says whether something in a part was lost. */
const ELEMENTS = {
  f: 'formulas',
  mergeCell: 'merges',
  hyperlink: 'hyperlinks',
  dataValidation: 'validations',
  cfRule: 'conditional rules',
  definedName: 'defined names',
  sparkline: 'sparklines',
  tableColumn: 'table columns',
  sheetProtection: 'sheet protection',
  autoFilter: 'filters',
  brk: 'page breaks',
  pageSetup: 'page setups',
  headerFooter: 'headers and footers',
  comment: 'notes, one by one',
  pic: 'pictures placed',
  sp: 'shapes',
  graphicFrame: 'frames placed',
  ser: 'chart series',
  control: 'controls placed',
  oleObject: 'objects placed',
};

// --- one file, in a process of its own -------------------------------------

/** The parts of a package with their bytes; nothing for ZIP64. */
function unzip(bytes) {
  const view = Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const end = view.lastIndexOf(Buffer.from([0x50, 0x4b, 5, 6]));
  const parts = new Map();
  if (end < 0) return parts;
  let at = view.readUInt32LE(end + 16);
  for (let left = view.readUInt16LE(end + 10); left > 0; left--) {
    if (at + 46 > view.length || view.readUInt32LE(at) !== 0x02014b50) break;
    const [name, extra, comment] = [28, 30, 32].map((o) =>
      view.readUInt16LE(at + o),
    );
    const size = view.readUInt32LE(at + 20);
    const local = view.readUInt32LE(at + 42);
    const path = view.toString('utf8', at + 46, at + 46 + name);
    if (local + 30 <= view.length) {
      const start =
        local +
        30 +
        view.readUInt16LE(local + 26) +
        view.readUInt16LE(local + 28);
      const raw = view.subarray(start, start + size);
      parts.set(path, () =>
        view.readUInt16LE(local + 8) === 8 ? inflateRawSync(raw) : raw,
      );
    }
    at += 46 + name + extra + comment;
  }
  return parts;
}

/** What a file carries: how many of each part and element, and its faults. */
async function facts(bytes) {
  const { parts, findings } = await inspect(bytes);
  const counts = {};
  const add = (name, by = 1) => (counts[name] = (counts[name] ?? 0) + by);
  const held = unzip(bytes);
  for (const { name, contentType = '' } of parts) {
    const type = contentType.toLowerCase();
    const kind = PARTS.find(([holds]) => type.includes(holds.toLowerCase()));
    if (kind?.[1] !== undefined) add(kind[1]);
    if (!type.endsWith('xml') || type.includes('customxml')) continue;
    const read = held.get(name.replace(/^\//, ''));
    if (read === undefined) continue;
    for (const [, local] of read()
      .toString('latin1')
      .matchAll(/<(?:[\w.-]+:)?(\w+)[\s/>]/g))
      if (Object.hasOwn(ELEMENTS, local)) add(ELEMENTS[local]);
  }
  const faults = {};
  for (const { rule } of findings) faults[rule] = (faults[rule] ?? 0) + 1;
  return { counts, faults };
}

/** A number to change, or else the last text: the first may be a header. */
const toChange = (cells, kindOf) =>
  cells.find((cell) => kindOf(cell) === 'number') ??
  cells.findLast((cell) => kindOf(cell) === 'string');

/** What each library does for a job: gives the bytes, or nothing to do. */
const EDITS = {
  async core(bytes, job) {
    const wb = await CoreWorkbook.read(bytes);
    const names = wb.sheets.map((ws) => ws.name);
    const done = await naming(names, async () => {
      for (const ws of wb.sheets) {
        const cells = [...ws.cells()];
        if (cells.length === 0) continue;
        if (job === 'cell') {
          const cell = toChange(cells, (one) => one.value.kind);
          if (cell === undefined) continue;
          const { kind, value } = cell.value;
          cell.value = { kind, value: kind === 'number' ? value + 1 : 'text' };
        }
        if (job === 'row') ws.insertRows(2);
        if (job === 'rename') ws.name = 'Renamed here';
        return true;
      }
      return false;
    });
    return done ? naming(names, () => wb.write()) : undefined;
  },
  async compat(bytes, job) {
    return likeExcelJS(await import('@xcelljs/compat'), bytes, job);
  },
  async exceljs(bytes, job) {
    return likeExcelJS((await import('exceljs')).default, bytes, job);
  },
};

async function likeExcelJS({ Workbook }, bytes, job) {
  const wb = new Workbook();
  await wb.xlsx.load(bytes);
  const names = wb.worksheets.map((ws) => ws.name);
  const done = await naming(names, async () => {
    for (const ws of wb.worksheets) {
      const cells = [];
      ws.eachRow((row) => row.eachCell((cell) => cells.push(cell)));
      if (cells.length === 0) continue;
      if (job === 'cell') {
        const cell = toChange(cells, (one) => typeof one.value);
        if (cell === undefined) continue;
        cell.value = typeof cell.value === 'number' ? cell.value + 1 : 'text';
      }
      if (job === 'row') ws.insertRow(2, []);
      if (job === 'rename') ws.name = 'Renamed here';
      return true;
    }
    return false;
  });
  if (!done) return undefined;
  return naming(names, async () => new Uint8Array(await wb.xlsx.writeBuffer()));
}

/** Passes on what is thrown along with the sheet names it may speak of. */
async function naming(names, work) {
  try {
    return await work();
  } catch (error) {
    throw Object.assign(new Error('', { cause: error }), { names });
  }
}

/** Words the libraries use, and those the JavaScript engine does. */
function vocabulary() {
  const require = createRequire(here);
  const text = [
    'Cannot read properties of undefined null reading set is not a function iterable defined Invalid array length Maximum call stack size exceeded',
  ];
  for (const name of ['@xcelljs/core', '@xcelljs/compat'])
    text.push(readFileSync(fileURLToPath(import.meta.resolve(name)), 'utf8'));
  const exceljs = join(dirname(require.resolve('exceljs')), 'dist');
  text.push(readFileSync(join(exceljs, 'exceljs.js'), 'utf8'));
  return new Set(text.join(' ').match(/[A-Za-z_]+/g));
}

/** An error's message with everything a file may have put in it taken out. */
function reason(error, names) {
  const words = vocabulary();
  let message = String(error?.message ?? error).split('\n')[0];
  for (const name of names.toSorted((a, b) => b.length - a.length))
    if (name !== '') message = message.replaceAll(name, '…');
  return `${error?.name ?? 'Error'}: ${message
    .replaceAll(/"[^"]*"|“[^”]*”/g, '"…"')
    .replaceAll(/\$?\b[A-Z]{1,3}\$?\d+\b/g, '#')
    .replaceAll(/\d+(?:[.,]\d+)*/g, '#')
    .replaceAll(/[\p{L}\p{M}_]+/gu, (word) => (words.has(word) ? word : '…'))
    .slice(0, 200)}`;
}

/** What is there fewer of than before, and faults there are more of. */
const fewer = (before, after) =>
  Object.keys(before).filter((key) => (after[key] ?? 0) < before[key]);

async function check(path, library) {
  const bytes = new Uint8Array(readFileSync(path));
  const result = { kind: extname(path).toLowerCase(), jobs: {} };
  const failed = (error) => {
    const thrown = error.names ? error.cause : error;
    return {
      outcome: thrown instanceof XcellError ? 'refused' : 'error',
      reason: reason(thrown, error.names ?? []),
    };
  };
  let before;
  try {
    before = await facts(bytes);
  } catch (error) {
    // No workbook at all, or one in a password's keeping.
    return { ...result, unread: failed(error).reason };
  }
  result.faults = Object.keys(before.faults);
  for (const job of Object.keys(JOBS)) {
    try {
      const made = await EDITS[library](bytes, job);
      if (made === undefined) {
        result.jobs[job] = { outcome: 'nothing to edit' };
        continue;
      }
      const after = await facts(made);
      const lost = fewer(before.counts, after.counts);
      const faults = fewer(after.faults, before.faults);
      result.jobs[job] = {
        outcome:
          faults.length > 0 ? 'new faults' : lost.length > 0 ? 'lost' : 'whole',
        ...(lost.length > 0 && { lost }),
        ...(faults.length > 0 && { faults }),
      };
    } catch (error) {
      result.jobs[job] = failed(error);
    }
  }
  return result;
}

// --- the folder ------------------------------------------------------------

function workbooks(folder) {
  return readdirSync(folder, { recursive: true, withFileTypes: true })
    .filter(
      (entry) =>
        entry.isFile() &&
        /\.(?:xlsx|xlsm|xltx|xltm)$/i.test(entry.name) &&
        !entry.name.startsWith('~$'),
    )
    .map((entry) => join(entry.parentPath, entry.name))
    .toSorted();
}

const run = (path, library) =>
  new Promise((done) => {
    execFile(
      process.execPath,
      [here, '--child', path, library],
      { encoding: 'utf8', maxBuffer: 1 << 24, timeout: TIME_LIMIT },
      (error, out) => {
        // Of a process that ended otherwise, its message may hold anything.
        if (error)
          done({
            kind: extname(path).toLowerCase(),
            jobs: {},
            unread: error.killed
              ? `took over ${TIME_LIMIT / 1000} s`
              : 'the process ended, out of memory perhaps',
          });
        else done(JSON.parse(out));
      },
    );
  });

const tally = (items) => {
  const counts = new Map();
  for (const item of items) counts.set(item, (counts.get(item) ?? 0) + 1);
  return [...counts].toSorted((a, b) => b[1] - a[1]);
};

const args = process.argv.slice(2);
const option = (name) =>
  args.includes(name) ? args[args.indexOf(name) + 1] : undefined;

if (args[0] === '--child') {
  answer(await check(args[1], args[2]));
} else {
  // pnpm runs a script in its package; a path is meant from where it was asked.
  const from = process.env.INIT_CWD ?? process.cwd();
  const library = option('--library') ?? 'core';
  const folder = args[0];
  if (folder === undefined || !LIBRARIES.includes(library)) {
    console.error(
      `files <folder> [--library ${LIBRARIES.join('|')}] [--json file] [--list]`,
    );
    process.exit(2);
  }
  const paths = workbooks(resolve(from, folder));
  if (args.includes('--list')) {
    paths.forEach((path, at) => console.log(`${at + 1}\t${path}`));
    process.exit();
  }
  const files = [];
  let next = 0;
  await Promise.all(
    Array.from({ length: Math.min(4, availableParallelism()) }, async () => {
      while (next < paths.length) {
        const at = next++;
        files[at] = { file: at + 1, ...(await run(paths[at], library)) };
      }
    }),
  );
  const read = files.filter((file) => file.unread === undefined);
  const outcomes = [
    'whole',
    'refused',
    'lost',
    'new faults',
    'error',
    'nothing to edit',
  ];
  const all = (job, key) =>
    read.flatMap((file) => file.jobs[job][key] ?? []).flat();
  const jobs = Object.fromEntries(
    Object.keys(JOBS).map((job) => [
      job,
      Object.fromEntries(
        outcomes.map((outcome) => [
          outcome,
          read.filter((file) => file.jobs[job].outcome === outcome).length,
        ]),
      ),
    ]),
  );
  console.log(
    `\n${library}: ${paths.length} files, ${paths.length - read.length} not read, ${read.filter((file) => file.faults.length > 0).length} with faults before any edit\n`,
  );
  console.log(
    table(
      ['', ...outcomes],
      Object.entries(JOBS).map(([job, title]) => [
        title,
        ...outcomes.map((outcome) => jobs[job][outcome]),
      ]),
    ),
  );
  const list = (title, rows) => {
    if (rows.length > 0) console.log(`\n${title}\n\n${table(['', ''], rows)}`);
  };
  list(
    'Not read',
    tally(files.flatMap((file) => file.unread ?? [])).map(([a, n]) => [n, a]),
  );
  for (const [job, title] of Object.entries(JOBS)) {
    const rows = (key) => tally(all(job, key)).map(([what, n]) => [n, what]);
    list(`${title}: refused or failed`, rows('reason'));
    list(`${title}: files that lost some`, rows('lost'));
    list(`${title}: files with a new fault`, rows('faults'));
  }
  const json = option('--json');
  if (json !== undefined)
    writeFileSync(
      resolve(from, json),
      `${JSON.stringify({ library, jobs, files }, null, 2)}\n`,
    );
}
