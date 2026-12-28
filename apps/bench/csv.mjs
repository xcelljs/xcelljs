// CSV benchmark: writes N rows x 10 columns with
// CsvWriter, streams them back with readCsvStream, then reads the same file
// whole with Workbook.readCsv, and reports time and memory. Streaming must
// stay flat as N grows.
//
//   pnpm --filter @xcelljs/core build
//   pnpm --filter @xcelljs/bench csv            # 100k, 500k, 1M
//   pnpm --filter @xcelljs/bench csv 200000     # one size
//
// Each measurement runs in its own process so memory is not carried over.
import { execFileSync } from 'node:child_process';
import {
  createReadStream,
  createWriteStream,
  mkdtempSync,
  readFileSync,
  rmSync,
  statSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Writable } from 'node:stream';
import { fileURLToPath } from 'node:url';

const here = fileURLToPath(import.meta.url);
const mb = (bytes) => `${(bytes / 1024 / 1024).toFixed(1)} MB`;

const jobs = {
  async write(path, rows, { CsvWriter }, measure) {
    const writer = new CsvWriter();
    const done = writer.readable.pipeTo(
      Writable.toWeb(createWriteStream(path)),
    );
    for (let i = 1; i <= rows; i++) {
      await writer.addRow([
        `row ${i}`,
        i,
        i * 1.5,
        i % 2 === 0,
        `이름 ${i % 1000}`,
        i * 3,
        `2026-01-${10 + (i % 18)}`,
        `a, "quoted" ${i % 7}`,
        i / 7,
        `note ${i}`,
      ]);
      if (i % 100_000 === 0) measure();
    }
    await writer.close();
    await done;
    return rows;
  },
  async stream(path, _, { readCsvStream }, measure) {
    let count = 0;
    for await (const row of readCsvStream(createReadStream(path))) {
      count += row.length === 10 ? 1 : 0;
      if (count % 100_000 === 0) measure();
    }
    return count;
  },
  async whole(path, _, { Workbook }, measure) {
    const book = Workbook.readCsv(readFileSync(path));
    measure();
    return book.sheets[0].rowNumbers().length;
  },
};

async function run(job, path, rows) {
  const xcelljs = await import('@xcelljs/core');
  let peak = 0;
  let live = 0;
  const sample = () => (peak = Math.max(peak, process.memoryUsage().rss));
  globalThis.gc();
  const base = process.memoryUsage().heapUsed;
  // Live heap after a forced GC: what is actually retained.
  const measure = () => {
    sample();
    globalThis.gc();
    live = Math.max(live, process.memoryUsage().heapUsed - base);
  };
  const start = performance.now();
  const count = await jobs[job](path, rows, xcelljs, measure);
  const ms = performance.now() - start;
  sample();
  if (count !== rows) throw new Error(`${job}: ${count} rows, not ${rows}`);
  return { ms, live, peak };
}

const [arg, ...rest] = process.argv.slice(2);
if (arg === '--child') {
  const [job, path, rows] = rest;
  process.stdout.write(JSON.stringify(await run(job, path, Number(rows))));
} else {
  console.log('rows       file       job      time     live heap  peak RSS');
  for (const rows of arg ? [Number(arg)] : [100_000, 500_000, 1_000_000]) {
    const dir = mkdtempSync(join(tmpdir(), 'xcelljs-bench-'));
    try {
      const path = join(dir, 'out.csv');
      for (const job of Object.keys(jobs)) {
        const { ms, live, peak } = JSON.parse(
          execFileSync(
            process.execPath,
            ['--expose-gc', here, '--child', job, path, String(rows)],
            { encoding: 'utf8' },
          ),
        );
        console.log(
          [
            String(rows).padEnd(10),
            mb(statSync(path).size).padEnd(10),
            job.padEnd(8),
            `${(ms / 1000).toFixed(1)} s`.padEnd(8),
            mb(live).padEnd(10),
            mb(peak),
          ].join(' '),
        );
      }
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  }
}
