// What the comparisons with exceljs share: a process per measurement, the
// libraries taking turns, and the median of the repeats.
import { execFileSync } from 'node:child_process';
import { cpus } from 'node:os';

export const LIBRARIES = ['xcelljs', 'exceljs'];

export const mb = (bytes) => `${(bytes / 1024 / 1024).toFixed(1)} MB`;

export function median(numbers) {
  const sorted = numbers.toSorted((a, b) => a - b);
  const half = sorted.length >> 1;
  return sorted.length % 2
    ? sorted[half]
    : (sorted[half - 1] + sorted[half]) / 2;
}

/** How far the repeats lie apart, as a share of their median. */
export const spread = (numbers) =>
  (Math.max(...numbers) - Math.min(...numbers)) / median(numbers);

/** Runs `script --child ...args` in a process of its own; it answers in JSON. */
export function spawn(script, ...args) {
  const out = execFileSync(
    process.execPath,
    ['--expose-gc', script, '--child', ...args.map(String)],
    { encoding: 'utf8', maxBuffer: 1 << 20 },
  );
  return JSON.parse(out);
}

export const answer = (result) => process.stdout.write(JSON.stringify(result));

export function table(head, rows) {
  const line = (cells) => `| ${cells.join(' | ')} |`;
  return [line(head), line(head.map(() => '---')), ...rows.map(line)].join(
    '\n',
  );
}

export const machine = () =>
  `Node.js ${process.versions.node}, ${process.platform} ${process.arch}, ${cpus()[0].model}`;
