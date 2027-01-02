// Streaming benchmark: writes N rows x 10 columns with
// WorkbookWriter, then streams them back with WorkbookReader, and reports time
// and peak RSS. Memory must stay roughly flat as N grows.
//
//   pnpm --filter @xcelljs/core build
//   pnpm --filter @xcelljs/bench stream            # 100k, 500k, 1M
//   pnpm --filter @xcelljs/bench stream 200000     # one size
//   pnpm --filter @xcelljs/bench stream 200000 --plain   # no dates, no formats
//
// Each size runs in its own process so RSS is not carried over.
import { execFileSync } from 'node:child_process';
import {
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

async function run(rows, sharedStrings, plain) {
  const { WorkbookReader, WorkbookWriter } = await import('@xcelljs/core');
  const dir = mkdtempSync(join(tmpdir(), 'xcelljs-bench-'));
  const path = join(dir, 'out.xlsx');
  let peak = 0;
  const sample = () => (peak = Math.max(peak, process.memoryUsage().rss));
  // Live heap after a forced GC, every 100k rows: what is actually retained.
  let heapBase = 0;
  let live = 0;
  const measureLive = () => {
    globalThis.gc?.();
    live = Math.max(live, process.memoryUsage().heapUsed - heapBase);
  };
  const timer = setInterval(sample, 20);
  try {
    globalThis.gc?.();
    const base = process.memoryUsage().rss;
    heapBase = process.memoryUsage().heapUsed;
    let start = performance.now();
    const writer = new WorkbookWriter({ sharedStrings });
    const done = writer.readable.pipeTo(
      Writable.toWeb(createWriteStream(path)),
    );
    const ws = writer.addSheet('Data');
    const bold = { font: { bold: true } };
    for (let i = 1; i <= rows; i++) {
      await ws.addRow([
        plain
          ? `row ${i}`
          : { value: `row ${i}`, style: i === 1 ? bold : undefined },
        i,
        i * 1.5,
        i % 2 === 0,
        `name ${i % 1000}`,
        i * 3,
        plain
          ? 1 + (i % 366)
          : {
              kind: 'date',
              value: {
                year: 2026,
                month: 1 + (i % 12),
                day: 1 + (i % 28),
                hour: 0,
                minute: 0,
                second: 0,
                millisecond: 0,
              },
            },
        `category ${i % 7}`,
        i / 7,
        `note ${i}`,
      ]);
      if (i % 100_000 === 0) measureLive();
    }
    await writer.close();
    await done;
    const writeMs = performance.now() - start;
    sample();
    const writePeak = peak;
    const writeLive = live;

    globalThis.gc?.();
    peak = 0;
    live = 0;
    const file = readFileSync(path);
    heapBase = process.memoryUsage().heapUsed;
    start = performance.now();
    const reader = await WorkbookReader.open(new Blob([file]));
    let count = 0;
    for await (const row of reader.sheets[0].rows()) {
      count += row.cells.length > 0 ? 1 : 0;
      if (count % 100_000 === 0) measureLive();
    }
    const readMs = performance.now() - start;
    sample();
    if (count !== rows) throw new Error(`read ${count} rows, expected ${rows}`);
    return {
      rows,
      sharedStrings,
      size: statSync(path).size,
      base,
      writeMs,
      writePeak,
      readMs,
      readPeak: peak,
      writeLive,
      readLive: live,
    };
  } finally {
    clearInterval(timer);
    rmSync(dir, { recursive: true, force: true });
  }
}

const plain = process.argv.includes('--plain');
const [arg, mode] = process.argv
  .slice(2)
  .filter((given) => given !== '--plain');
if (arg === '--child') {
  const result = await run(
    Number(mode.split(':')[0]),
    mode.split(':')[1] === 'sst',
    plain,
  );
  process.stdout.write(JSON.stringify(result));
} else {
  const sizes = arg ? [Number(arg)] : [100_000, 500_000, 1_000_000];
  console.log(
    'rows       strings  file       write    live heap  peak RSS   read     live heap  peak RSS',
  );
  // Shared strings keep every distinct string in memory by design (D4), so that
  // mode is measured at the smaller sizes only.
  for (const sharedStrings of [false, true]) {
    for (const rows of sizes.filter((n) => !sharedStrings || n <= 500_000)) {
      const out = execFileSync(
        process.execPath,
        [
          '--expose-gc',
          here,
          '--child',
          `${rows}:${sharedStrings ? 'sst' : 'inline'}`,
          ...(plain ? ['--plain'] : []),
        ],
        {
          encoding: 'utf8',
          maxBuffer: 1 << 20,
        },
      );
      const r = JSON.parse(out);
      console.log(
        [
          String(r.rows).padEnd(10),
          (r.sharedStrings ? 'shared' : 'inline').padEnd(8),
          mb(r.size).padEnd(10),
          `${(r.writeMs / 1000).toFixed(1)} s`.padEnd(8),
          mb(r.writeLive).padEnd(10),
          mb(r.writePeak).padEnd(10),
          `${(r.readMs / 1000).toFixed(1)} s`.padEnd(8),
          mb(r.readLive).padEnd(10),
          mb(r.readPeak),
        ].join(' '),
      );
    }
  }
}
