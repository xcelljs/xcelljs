// xcelljs vs exceljs streaming benchmark. Both libraries
// write the same N rows x 10 columns with their streaming writers, then each
// streaming reader reads both files (which also checks that each library reads
// the other's output). Reports time, peak RSS and live heap after GC.
//
//   pnpm --filter @xcelljs/core build
//   pnpm --filter @xcelljs/bench compare               # 100k, 500k, 1M
//   pnpm --filter @xcelljs/bench compare 200000        # one size
//   pnpm --filter @xcelljs/bench compare 200000 1      # once, not 3 times
//   pnpm --filter @xcelljs/bench compare 100000 --plain  # no dates, no formats
//
// Every measurement runs in its own process, so peak RSS (the OS high-water
// mark) belongs to that one run. Time and peak RSS are medians of the
// repeats, the libraries taking turns. The live heap takes a forced GC every
// 100k rows, which costs time, so it comes from one more run of its own.
import {
  createWriteStream,
  mkdtempSync,
  openAsBlob,
  rmSync,
  statSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Writable } from 'node:stream';
import { fileURLToPath } from 'node:url';

import {
  LIBRARIES,
  answer,
  machine,
  mb,
  median,
  spawn,
  spread,
  table,
} from './measure.mjs';

const here = fileURLToPath(import.meta.url);
const COLUMNS = 10;

/** With `--plain`, no dates and no formats: a number stands for the date. */
let plain = process.argv.includes('--plain');

/** Row i as plain values; each writer adapts dates to its own API. */
function values(i) {
  return [
    `row ${i}`,
    i,
    i * 1.5,
    i % 2 === 0,
    `name ${i % 1000}`,
    i * 3,
    plain
      ? 1 + (i % 366)
      : { year: 2026, month: 1 + (i % 12), day: 1 + (i % 28) },
    `category ${i % 7}`,
    i / 7,
    `note ${i}`,
  ];
}

let watching = false;

/** Live heap after a forced GC, sampled every 100k rows: what is retained. */
function liveHeap() {
  if (!watching) return { sample() {}, max: 0 };
  globalThis.gc();
  const base = process.memoryUsage().heapUsed;
  let max = 0;
  return {
    sample(i) {
      if (i % 100_000 !== 0) return;
      globalThis.gc();
      max = Math.max(max, process.memoryUsage().heapUsed - base);
    },
    get max() {
      return max;
    },
  };
}

const writers = {
  async xcelljs(rows, sharedStrings, path) {
    const { WorkbookWriter } = await import('@xcelljs/core');
    const live = liveHeap();
    const writer = new WorkbookWriter({ sharedStrings });
    const done = writer.readable.pipeTo(
      Writable.toWeb(createWriteStream(path)),
    );
    const ws = writer.addSheet('Data');
    const bold = { font: { bold: true } };
    for (let i = 1; i <= rows; i++) {
      const row = values(i);
      if (!plain) {
        row[0] = { value: row[0], style: i === 1 ? bold : undefined };
        const d = row[6];
        row[6] = {
          kind: 'date',
          value: { ...d, hour: 0, minute: 0, second: 0, millisecond: 0 },
        };
      }
      await ws.addRow(row);
      live.sample(i);
    }
    await writer.close();
    await done;
    return live.max;
  },

  async exceljs(rows, sharedStrings, path) {
    const { default: ExcelJS } = await import('exceljs');
    const live = liveHeap();
    const wb = new ExcelJS.stream.xlsx.WorkbookWriter({
      filename: path,
      // What ExcelJS does unless it is asked, and much the faster way.
      useStyles: !plain,
      useSharedStrings: sharedStrings,
    });
    const ws = wb.addWorksheet('Data');
    for (let i = 1; i <= rows; i++) {
      const row = values(i);
      if (plain) ws.addRow(row).commit();
      else {
        const d = row[6];
        row[6] = new Date(Date.UTC(d.year, d.month - 1, d.day));
        const added = ws.addRow(row);
        added.getCell(7).numFmt = 'yyyy-mm-dd';
        if (i === 1) added.getCell(1).font = { bold: true };
        added.commit();
      }
      live.sample(i);
    }
    ws.commit();
    await wb.commit();
    return live.max;
  },
};

const readers = {
  async xcelljs(path) {
    const { WorkbookReader } = await import('@xcelljs/core');
    const live = liveHeap();
    const reader = await WorkbookReader.open(await openAsBlob(path));
    let count = 0;
    let first;
    for await (const row of reader.sheets[0].rows()) {
      const cells = row.cells.map((c) => c.value);
      if (cells.length === 0) continue;
      count++;
      first = row.cells[0].text;
      live.sample(count);
    }
    return { count, last: first, live: live.max };
  },

  async exceljs(path) {
    const { default: ExcelJS } = await import('exceljs');
    const live = liveHeap();
    const reader = new ExcelJS.stream.xlsx.WorkbookReader(path, {
      sharedStrings: 'cache',
      styles: plain ? 'ignore' : 'cache',
      hyperlinks: 'ignore',
      worksheets: 'emit',
    });
    let count = 0;
    let first;
    for await (const ws of reader) {
      for await (const row of ws) {
        const cells = row.values;
        if (cells.length === 0) continue;
        count++;
        first = cells[1];
        live.sample(count);
      }
    }
    return { count, last: first, live: live.max };
  },
};

async function child([lib, phase, rows, mode, path, kind, watch]) {
  plain = kind === 'plain';
  watching = watch === 'heap';
  const start = performance.now();
  let result;
  if (phase === 'write') {
    result = {
      live: await writers[lib](Number(rows), mode === 'shared', path),
    };
  } else {
    result = await readers[lib](path);
    const expected = `row ${rows}`;
    if (result.count !== Number(rows) || result.last !== expected)
      throw new Error(
        `${lib} read ${result.count} rows ending in ${JSON.stringify(result.last)}, expected ${rows} ending in "${expected}"`,
      );
  }
  return {
    ms: performance.now() - start,
    // resourceUsage reports kilobytes: the OS peak for this process.
    peak: process.resourceUsage().maxRSS * 1024,
    live: result.live,
  };
}

const seconds = (ms) => `${(ms / 1000).toFixed(plain ? 2 : 1)} s`;

/** One job by both libraries: the medians, and the heap run after them. */
function measure(repeats, phase, rows, mode, pathOf) {
  const runs = { xcelljs: [], exceljs: [] };
  const kind = plain ? 'plain' : 'mixed';
  for (let i = 0; i < repeats; i++)
    for (const lib of LIBRARIES)
      runs[lib].push(spawn(here, lib, phase, rows, mode, pathOf(lib), kind));
  return LIBRARIES.map((lib) => {
    const { live } = spawn(
      here,
      lib,
      phase,
      rows,
      mode,
      pathOf(lib),
      kind,
      'heap',
    );
    const times = runs[lib].map((run) => run.ms);
    return {
      lib,
      cells: [
        seconds(median(times)),
        `${(100 * spread(times)).toFixed(0)}%`,
        mb(median(runs[lib].map((run) => run.peak))),
        mb(live),
      ],
    };
  });
}

const [arg, ...rest] = process.argv
  .slice(2)
  .filter((given) => given !== '--plain');
if (arg === '--child') {
  answer(await child(rest));
} else {
  const sizes = arg ? [Number(arg)] : [100_000, 500_000, 1_000_000];
  const repeats = Number(rest[0] ?? 3);
  const writes = [];
  const reads = [];
  // Shared strings keep every distinct string in memory in both libraries, so
  // that mode is measured at the smaller sizes only.
  for (const mode of ['inline', 'shared']) {
    for (const rows of sizes.filter((n) => mode === 'inline' || n <= 500_000)) {
      const dir = mkdtempSync(join(tmpdir(), 'xcelljs-compare-'));
      try {
        const file = (lib) => join(dir, `${lib}.xlsx`);
        for (const { lib, cells } of measure(
          repeats,
          'write',
          rows,
          mode,
          file,
        ))
          writes.push([
            rows,
            mode,
            lib,
            mb(statSync(file(lib)).size),
            ...cells,
          ]);
        for (const source of LIBRARIES)
          for (const { lib, cells } of measure(
            repeats,
            'read',
            rows,
            mode,
            () => file(source),
          ))
            reads.push([rows, mode, source, lib, ...cells]);
        process.stderr.write(`${rows} ${mode} done\n`);
      } finally {
        rmSync(dir, { recursive: true, force: true });
      }
    }
  }
  const measured = ['time', 'spread', 'peak RSS', 'live heap'];
  console.log(`${machine()}, median of ${repeats}`);
  console.log(
    `\nStreaming write (${COLUMNS} columns${plain ? ', no dates or formats' : ''})\n`,
  );
  console.log(
    table(['rows', 'strings', 'library', 'file', ...measured], writes),
  );
  console.log(`\nStreaming read\n`);
  console.log(
    table(['rows', 'strings', 'file by', 'library', ...measured], reads),
  );
}
