import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';

import { FROM, TO } from './rewrite';

describe('xcell-codemod entry point', () => {
  const argv = process.argv;
  let log: ReturnType<typeof vi.spyOn>;

  beforeEach(() => {
    vi.resetModules();
    log = vi.spyOn(console, 'log').mockImplementation(() => {});
  });

  afterEach(() => {
    process.argv = argv;
    process.exitCode = undefined;
    log.mockRestore();
  });

  it('hands the arguments after the script name to the run, with the real disk', async () => {
    // `--help` writes nothing, so the disk underneath is never asked to.
    process.argv = ['node', 'xcell-codemod', '--help'];
    await import('./bin');
    expect(process.exitCode).toBe(0);
    expect(log).toHaveBeenCalledTimes(1);
    expect(String(log.mock.calls[0]?.[0])).toContain('xcell-codemod [path...]');
  });

  it('reads the folder it is pointed at off the real disk', async () => {
    process.argv = ['node', 'xcell-codemod', '--check', import.meta.dirname];
    await import('./bin');
    // Nothing in this package's own source brings ExcelJS in by name, so
    // there is nothing to move — but every file was read to find that out.
    expect(process.exitCode).toBe(0);
    const last = String(log.mock.calls.at(-1)?.[0]);
    expect(last).toMatch(/^xcell-codemod: nothing to move in \d+ files\.$/);
  });

  it('writes the moved file back to the disk', async () => {
    const where = await mkdtemp(
      join(import.meta.dirname, '..', 'node_modules', '.codemod-bin-'),
    );
    try {
      const file = join(where, 'a.ts');
      await writeFile(file, `import a from '${FROM}';\n`, 'utf8');
      process.argv = ['node', 'xcell-codemod', where];
      await import('./bin');
      expect(process.exitCode).toBe(0);
      expect(await readFile(file, 'utf8')).toBe(`import a from '${TO}';\n`);
    } finally {
      await rm(where, { recursive: true, force: true });
    }
  });

  it('gives a file back untouched when its bytes are not UTF-8', async () => {
    const where = await mkdtemp(
      join(import.meta.dirname, '..', 'node_modules', '.codemod-bytes-'),
    );
    try {
      const file = join(where, 'legacy.ts');
      // `// 한글` in CP949, then a path this tool would otherwise move.
      // TypeScript parses it either way — the bad bytes land inside a
      // comment — so nothing but the bytes themselves says to stop.
      const bytes = Buffer.concat([
        Buffer.from([0x2f, 0x2f, 0x20, 0xc7, 0xd1, 0xb1, 0xdb, 0x0a]),
        Buffer.from(`require('${FROM}');\n`, 'utf8'),
      ]);
      await writeFile(file, bytes);
      process.argv = ['node', 'xcell-codemod', where];
      await import('./bin');
      expect(process.exitCode).toBe(0);
      expect(await readFile(file)).toEqual(bytes);
      expect(String(log.mock.calls[0]?.[0])).toContain('are not UTF-8');
    } finally {
      await rm(where, { recursive: true, force: true });
    }
  });

  it('ends with a 2 where there is nothing at the path', async () => {
    process.argv = ['node', 'xcell-codemod', 'no-such-folder-here'];
    await import('./bin');
    expect(process.exitCode).toBe(2);
  });
});
