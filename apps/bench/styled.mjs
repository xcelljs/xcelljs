// Small workbooks with many styles, whole in memory (exceljs#1842 and #2041): 2,000 rows x 20 columns in which every cell has a
// font, a fill, a border and a number format, in 200 combinations.
//
//   pnpm --filter @xcelljs/core build
//   pnpm --filter @xcelljs/bench styled          # 5 processes for each
//   pnpm --filter @xcelljs/bench styled 1        # quicker, and rougher
//
// "First" is the first time a new process does the work, imports left out;
// "warm" is the median of the ten that follow three more.
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  LIBRARIES,
  answer,
  machine,
  median,
  spawn,
  spread,
  table,
} from './measure.mjs';

const here = fileURLToPath(import.meta.url);
const ROWS = 2_000;
const COLUMNS = 20;
const STYLES = 200;
const COLORS = ['FFC00000', 'FF00B050', 'FF0070C0', 'FF7030A0', 'FFFFC000'];
const FORMATS = ['0.00', '#,##0', '0.0%', '0.000'];
const EDGES = ['medium', 'thin', 'dashed'];

/** The facts of style `k`, in neither library's words. */
const style = (k) => ({
  // Left out where it is not bold: exceljs reads `<b val="0"/>` as bold.
  bold: k % 2 === 0 ? { bold: true } : {},
  size: 9 + (k % 5),
  color: COLORS[k % 5],
  fill: COLORS[(k >> 2) % 5],
  edge: EDGES[k % 3],
  format: FORMATS[Math.floor(k / 50)],
});
const distinct = new Set(
  Array.from({ length: STYLES }, (_, k) => JSON.stringify(style(k))),
);
if (distinct.size !== STYLES)
  throw new Error(`${distinct.size} styles differ, not ${STYLES}`);
const styleOf = (row, col) => (row * 7 + col) % STYLES;
const valueOf = (row, col) => (col === 1 ? `row ${row}` : row * col);

// Each library is given its styles the fast way: ready made, and shared.
const libraries = {
  async xcelljs() {
    const { Workbook } = await import('@xcelljs/core');
    const styles = Array.from({ length: STYLES }, (_, k) => {
      const s = style(k);
      const edge = { style: s.edge, color: { rgb: 'FF000000' } };
      return {
        numberFormat: s.format,
        font: { ...s.bold, size: s.size, color: { rgb: s.color } },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { rgb: s.fill } },
        border: { top: edge, bottom: edge, left: edge, right: edge },
      };
    });
    return {
      async write() {
        const wb = new Workbook();
        const ws = wb.addSheet('Data');
        for (let r = 1; r <= ROWS; r++)
          for (let c = 1; c <= COLUMNS; c++) {
            const cell = ws.cell(r, c);
            cell.value = valueOf(r, c);
            cell.style = styles[styleOf(r, c)];
          }
        return await wb.write();
      },
      async read(bytes) {
        const ws = (await Workbook.read(bytes)).sheets[0];
        let bold = 0;
        for (const r of ws.rowNumbers())
          for (const c of ws.rowCells(r)) {
            const cell = ws.cell(r, c);
            if (cell.value.kind !== 'empty' && cell.style.font?.bold) bold++;
          }
        return bold;
      },
      async edit(bytes) {
        const wb = await Workbook.read(bytes);
        const ws = wb.sheets[0];
        for (let r = 1; r <= ROWS; r += 100) ws.cell(r, 2).value = -r;
        return await wb.write();
      },
    };
  },

  async exceljs() {
    const { default: ExcelJS } = await import('exceljs');
    const styles = Array.from({ length: STYLES }, (_, k) => {
      const s = style(k);
      const edge = { style: s.edge, color: { argb: 'FF000000' } };
      return {
        numFmt: s.format,
        font: { ...s.bold, size: s.size, color: { argb: s.color } },
        fill: { type: 'pattern', pattern: 'solid', fgColor: { argb: s.fill } },
        border: { top: edge, bottom: edge, left: edge, right: edge },
      };
    });
    return {
      async write() {
        const wb = new ExcelJS.Workbook();
        const ws = wb.addWorksheet('Data');
        for (let r = 1; r <= ROWS; r++)
          for (let c = 1; c <= COLUMNS; c++) {
            const cell = ws.getCell(r, c);
            cell.value = valueOf(r, c);
            cell.style = styles[styleOf(r, c)];
          }
        return await wb.xlsx.writeBuffer();
      },
      async read(bytes) {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(bytes);
        let bold = 0;
        wb.worksheets[0].eachRow((row) =>
          row.eachCell((cell) => {
            if (cell.value !== null && cell.style.font?.bold) bold++;
          }),
        );
        return bold;
      },
      async edit(bytes) {
        const wb = new ExcelJS.Workbook();
        await wb.xlsx.load(bytes);
        const ws = wb.worksheets[0];
        for (let r = 1; r <= ROWS; r += 100) ws.getCell(r, 2).value = -r;
        return await wb.xlsx.writeBuffer();
      },
    };
  },
};

const BOLD = (ROWS * COLUMNS) / 2;

async function child([lib, job, path]) {
  const work = (await libraries[lib]())[job];
  const bytes = path && readFileSync(path);
  const times = [];
  let result;
  for (let i = 0; i < 14; i++) {
    const start = performance.now();
    result = await work(bytes);
    times.push(performance.now() - start);
  }
  if (job === 'read' && result !== BOLD)
    throw new Error(`${lib} found ${result} bold cells, not ${BOLD}`);
  return { first: times[0], warm: median(times.slice(4)) };
}

const [arg, ...rest] = process.argv.slice(2);
if (arg === '--child') {
  answer(await child(rest));
} else {
  const repeats = Number(arg ?? 5);
  const dir = mkdtempSync(join(tmpdir(), 'xcelljs-styled-'));
  try {
    const jobs = [['write', '—']];
    for (const lib of LIBRARIES) {
      const path = join(dir, `${lib}.xlsx`);
      writeFileSync(path, await (await libraries[lib]()).write());
      jobs.push(['read', lib, path], ['edit', lib, path]);
    }
    console.log(`${machine()}, median of ${repeats}\n`);
    const rows = [];
    for (const [job, file, path] of jobs) {
      const runs = { xcelljs: [], exceljs: [] };
      for (let i = 0; i < repeats; i++)
        for (const lib of LIBRARIES)
          runs[lib].push(spawn(here, lib, job, ...(path ? [path] : [])));
      for (const when of ['first', 'warm']) {
        const [ours, theirs] = LIBRARIES.map((lib) =>
          runs[lib].map((run) => run[when]),
        );
        rows.push([
          job,
          file,
          when,
          `${median(ours).toFixed(0)} ms`,
          `${median(theirs).toFixed(0)} ms`,
          `${(median(theirs) / median(ours)).toFixed(1)}x`,
          `${(100 * Math.max(spread(ours), spread(theirs))).toFixed(0)}%`,
        ]);
      }
    }
    console.log(
      table(
        ['job', 'file by', 'run', 'xcelljs', 'exceljs', 'faster', 'spread'],
        rows,
      ),
    );
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}
