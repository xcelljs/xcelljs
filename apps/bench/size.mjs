// Bundle size in a browser: the same small programs
// bundled and minified by Vite, then gzipped. exceljs's `browser` field names
// a file it has bundled and minified itself, which is what Vite takes.
//
//   pnpm turbo build --filter=@xcelljs/compat
//   pnpm --filter @xcelljs/bench size
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { gzipSync } from 'node:zlib';
import { build } from 'vite';

import { table } from './measure.mjs';

const programs = {
  'xcelljs: read, edit and write a workbook': `
    import { Workbook } from '@xcelljs/core';
    globalThis.run = async (bytes) => {
      const wb = await Workbook.read(bytes);
      wb.sheets[0].cell('A1').value = 1;
      return await wb.write();
    };`,
  'xcelljs: stream rows out': `
    import { WorkbookWriter } from '@xcelljs/core';
    globalThis.run = () => new WorkbookWriter();`,
  'xcelljs: stream rows in': `
    import { WorkbookReader } from '@xcelljs/core';
    globalThis.run = (blob) => WorkbookReader.open(blob);`,
  'xcelljs: stream CSV in and out': `
    import { CsvWriter, readCsvStream } from '@xcelljs/core';
    globalThis.run = [CsvWriter, readCsvStream];`,
  'xcelljs: everything': `
    import * as xcelljs from '@xcelljs/core';
    globalThis.run = xcelljs;`,
  'compat: anything': `
    import ExcelJS from '@xcelljs/compat';
    globalThis.run = async (bytes) => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(bytes);
      wb.worksheets[0].getCell('A1').value = 1;
      return await wb.xlsx.writeBuffer();
    };`,
  'exceljs: anything': `
    import ExcelJS from 'exceljs';
    globalThis.run = async (bytes) => {
      const wb = new ExcelJS.Workbook();
      await wb.xlsx.load(bytes);
      wb.worksheets[0].getCell('A1').value = 1;
      return await wb.xlsx.writeBuffer();
    };`,
};

// Inside this folder, so that the imports resolve as they do for a user.
const dir = mkdtempSync(
  join(fileURLToPath(new URL('.', import.meta.url)), '.size-'),
);
try {
  const rows = [];
  for (const [name, code] of Object.entries(programs)) {
    const entry = join(dir, 'entry.js');
    writeFileSync(entry, code);
    const built = await build({
      configFile: false,
      logLevel: 'error',
      root: dir,
      build: {
        write: false,
        minify: true,
        rollupOptions: { input: entry },
      },
    });
    const text = built.output
      .filter((file) => file.type === 'chunk')
      .map((file) => file.code)
      .join('');
    const kb = (bytes) => `${Math.round(bytes / 1024)} KB`;
    rows.push([
      name,
      kb(Buffer.byteLength(text)),
      kb(gzipSync(text, { level: 9 }).length),
    ]);
  }
  console.log(table(['program', 'minified', 'gzip'], rows));
} finally {
  rmSync(dir, { recursive: true, force: true });
}
