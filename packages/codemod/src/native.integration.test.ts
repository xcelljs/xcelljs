import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';
import { describe, expect, it } from 'vitest';

import { NATIVE, rewriteNative } from './native';
import { FROM, rewriteSource } from './rewrite';

/** Runs a file where both `@xcelljs/compat` and `@xcelljs/core` resolve. */
async function runs(code: string): Promise<Uint8Array> {
  const where = await mkdtemp(
    join(import.meta.dirname, '..', 'node_modules', '.codemod-native-'),
  );
  try {
    const file = join(where, 'run.mjs');
    await writeFile(file, code, 'utf8');
    const made = (await import(pathToFileURL(file).href)) as {
      bytes: Uint8Array;
    };
    // Compat gives a `Buffer` in Node.js, as ExcelJS does, and the core
    // the `Uint8Array` a `Buffer` is: what is in them is compared.
    return Uint8Array.from(made.bytes);
  } finally {
    await rm(where, { recursive: true, force: true });
  }
}

/**
 * What `native` mode is for is that the file goes on writing the very
 * same workbook. These run **what the codemod wrote**, both ways: the
 * file through `@xcelljs/compat` as `compat` mode leaves it, and the
 * same file through `@xcelljs/core` as `native` mode leaves it. A rule that
 * shifted anything at all would show in the bytes.
 */
describe('what a moved file writes', () => {
  it('is the same bytes as the same file on compat', async () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook();\n` +
      `wb.addWorksheet('S');\n` +
      `wb.addWorksheet('T');\n` +
      `const ws = wb.getWorksheet('S');\n` +
      `export const bytes = await wb.xlsx.writeBuffer();\n`;
    const onCompat = rewriteSource(given);
    const onNative = rewriteNative(given);
    expect(onNative.notes).toEqual([]);
    // What the rules cover is what can differ, and nothing more: a
    // cell cannot be in this file because no rule writes one. The two
    // below are the calls that looked like rules and are not.
    expect(await runs(onNative.code)).toEqual(await runs(onCompat.code));
  });

  it('has nothing to say about its own answer', async () => {
    const given =
      `import { Workbook } from '${FROM}';\n` +
      `const wb = new Workbook();\n` +
      `wb.addWorksheet('S');\n` +
      `export const bytes = await wb.xlsx.writeBuffer();\n`;
    const once = rewriteNative(given);
    const again = rewriteNative(once.code);
    expect(again.code).toBe(once.code);
    expect(again.notes).toEqual([]);
    // And going straight there is going by way of compat.
    expect(rewriteNative(rewriteSource(given).code).code).toBe(once.code);
    expect(await runs(once.code)).toEqual(
      await runs(rewriteSource(given).code),
    );
  });

  it.each([
    // Both measured 2026-12-21, and both are why the call is named
    // rather than moved.
    [
      'a merge leaves the cells it covers where compat empties them',
      `ws.mergeCells('A1:B2');`,
      `ws.merge('A1:B2');`,
    ],
    [
      'a sheet that is not there is nothing to compat and a refusal to the core',
      `wb.removeWorksheet('Nope');`,
      `wb.removeSheet('Nope');`,
    ],
  ])('%s', async (_what, onCompat, onNative) => {
    const compat =
      `import { Workbook } from '@xcelljs/compat';\n` +
      `const wb = new Workbook();\n` +
      `const ws = wb.addWorksheet('S');\n` +
      `ws.core.cell('A1').value = 1;\n` +
      `ws.core.cell('B2').value = 2;\n` +
      `${onCompat}\n` +
      `export const bytes = await wb.xlsx.writeBuffer();\n`;
    const native =
      `import { Workbook } from '@xcelljs/core';\n` +
      `const wb = new Workbook();\n` +
      `const ws = wb.addSheet('S');\n` +
      `ws.cell('A1').value = 1;\n` +
      `ws.cell('B2').value = 2;\n` +
      `${onNative}\n` +
      `export const bytes = await wb.write();\n`;
    const was = await runs(compat);
    const now = await runs(native).catch((error: Error) => error.message);
    expect(now).not.toEqual(was);
  });

  it('leaves a workbook made with something in its hands', async () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const wb = new ExcelJS.Workbook({ views: [] });\n` +
      `wb.addWorksheet('S');\n` +
      `export const bytes = await wb.xlsx.writeBuffer();\n`;
    const done = rewriteNative(given);
    // Left on compat, it writes the workbook it always wrote.
    expect(done.code).toBe(rewriteSource(given).code);
    expect((await runs(done.code)).byteLength).toBeGreaterThan(0);
    // Moved, it would not have: the core reads what is in the `new`
    // as the document the workbook is built on, not as options.
    await expect(
      runs(
        `import { Workbook } from '${NATIVE}';\n` +
          `const wb = new Workbook({ views: [] });\n` +
          `wb.addSheet('S');\n` +
          `export const bytes = await wb.write();\n`,
      ),
    ).rejects.toThrow('this.document.addSheet is not a function');
  });

  it('writes the same workbook when a semicolon was never typed', async () => {
    const given =
      `import ExcelJS from '${FROM}';\n` +
      `const a = new ExcelJS.Workbook()\n` +
      `a.addWorksheet('S')\n` +
      `import X from '${FROM}';\n` +
      `(() => 42)()\n` +
      `const b = new X.Workbook()\n` +
      `b.addWorksheet('T')\n` +
      `export const bytes = await a.xlsx.writeBuffer()\n`;
    const onNative = rewriteNative(given);
    expect(onNative.notes).toEqual([]);
    // The second import was all that stood between two statements.
    expect(await runs(onNative.code)).toEqual(
      await runs(rewriteSource(given).code),
    );
  });
});
