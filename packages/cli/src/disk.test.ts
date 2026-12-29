import {
  chmod,
  lstat,
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  rm,
  stat,
  symlink,
  truncate,
  writeFile,
} from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';

import { DISK, matching, notReplaced } from './disk';

/**
 * Windows has no permissions to keep, only "read-only", and lets an ordinary
 * user make no links but junctions, whole paths to what should be a folder.
 * Elsewhere a `'junction'` is a link like any other.
 */
const windows = process.platform === 'win32';

const text = (value: string) => new TextEncoder().encode(value);

let where: string;
beforeEach(async () => {
  where = await mkdtemp(join(tmpdir(), 'xcell-disk-'));
});
afterEach(async () => {
  await rm(where, { recursive: true, force: true });
});

describe('DISK.read and DISK.write', () => {
  it('takes a whole file at once', async () => {
    const path = join(where, 'a');
    await DISK.write(path, text('abc'));
    expect(new Uint8Array(await DISK.read(path))).toEqual(text('abc'));
  });
});

describe('DISK.open', () => {
  it('reads any part of a file', async () => {
    const path = join(where, 'a');
    await writeFile(path, 'abcdef');
    const source = await DISK.open(path);
    expect(source.size).toBe(6);
    expect(await source.read(2, 3)).toEqual(text('cde'));
    expect(await source.read(6, 0)).toEqual(text(''));
    for (const [offset, length] of [
      [-1, 2],
      [0, -1],
      [4, 3],
    ] as const)
      await expect(source.read(offset, length)).rejects.toThrow(RangeError);
    // Cut while it is open, as a file still being copied may be.
    await truncate(path, 3);
    await expect(source.read(2, 3)).rejects.toThrow('was cut short');
    await source.close();
  });

  it('refuses what is not a file', async () => {
    await expect(DISK.open(where)).rejects.toThrow('is not a file');
    await expect(DISK.open(join(where, 'none'))).rejects.toThrow('ENOENT');
  });
});

describe('matching', () => {
  it('puts the files in the place of a pattern, as Windows does not', async () => {
    for (const name of [
      'c (1).xlsx',
      'b.xlsx',
      'A.XLSX',
      'd.csv',
      '.hidden.xlsx',
      '~$b.xlsx',
    ])
      await writeFile(join(where, name), '');
    await mkdir(join(where, 'folder.xlsx'));
    const found = async (pattern: string) =>
      (await matching(join(where, pattern), true)).map((path) =>
        path.slice(where.length + 1),
      );
    expect(await found('*.xlsx')).toEqual(['A.XLSX', 'b.xlsx', 'c (1).xlsx']);
    expect(await found('?.xlsx')).toEqual(['A.XLSX', 'b.xlsx']);
    expect(await found('c (*).xlsx')).toEqual(['c (1).xlsx']);
    expect(await found('~*')).toEqual(['~$b.xlsx']);
    // In the folder the command was run in, and named as it was.
    expect(await matching('package.js*', true)).toEqual(['package.json']);
  });

  it('leaves as it is what matches nothing or is no pattern', async () => {
    for (const path of ['*.ods', join('none', '*.xlsx'), 'a.xlsx'])
      expect(await matching(join(where, path), true)).toEqual([
        join(where, path),
      ]);
  });

  it('leaves a pattern alone where the shell has seen to it', async () => {
    await writeFile(join(where, 'a.xlsx'), '');
    const pattern = join(where, '*.xlsx');
    expect(await matching(pattern, false)).toEqual([pattern]);
    expect(await DISK.match('a.xlsx')).toEqual(['a.xlsx']);
  });
});

describe('DISK.create', () => {
  it('puts a file in place only when it is whole', async () => {
    const path = join(where, 'a');
    const target = await DISK.create(path);
    await target.write(text('ab'));
    await target.write(text('cd'));
    await expect(stat(path)).rejects.toThrow('ENOENT');
    await target.commit();
    expect(await readFile(path, 'utf8')).toBe('abcd');
    expect(await readdir(where)).toEqual(['a']);
  });

  it('replaces the file that is there', async () => {
    const path = join(where, 'a');
    await writeFile(path, 'old');
    const target = await DISK.create(path);
    await target.write(text('new'));
    await target.commit();
    expect(await readFile(path, 'utf8')).toBe('new');
    expect(await readdir(where)).toEqual(['a']);
  });

  it('leaves the old file when the new one is given up', async () => {
    const path = join(where, 'a');
    await writeFile(path, 'old');
    const target = await DISK.create(path);
    await target.write(text('new'));
    await target.discard();
    expect(await readFile(path, 'utf8')).toBe('old');
    expect(await readdir(where)).toEqual(['a']);
  });

  it('cleans up after a file that could not be put in place', async () => {
    const path = join(where, 'a');
    const target = await DISK.create(path);
    await mkdir(join(path, 'b'), { recursive: true });
    // By the name that was asked for, not that of the file beside it.
    await expect(target.commit()).rejects.toThrow(`cannot write ${path}: E`);
    await target.discard();
    expect(await readdir(where)).toEqual(['a']);
  });

  it('says that another program may have the file open', () => {
    // What Windows gives for a file Excel holds; elsewhere nothing does.
    for (const code of ['EPERM', 'EBUSY', 'EACCES'])
      expect(notReplaced('a.csv', code)).toBe(
        `cannot write a.csv: ${code}; another program may have it open`,
      );
    expect(notReplaced('a.csv', 'EISDIR')).toBe('cannot write a.csv: EISDIR');
  });

  it.skipIf(windows)(
    'replaces the file a link points at, keeping its permissions',
    async () => {
      const path = join(where, 'a');
      const link = join(where, 'link');
      await writeFile(path, 'old');
      await chmod(path, 0o640);
      await symlink(path, link);
      const target = await DISK.create(link);
      await target.write(text('new'));
      await target.commit();
      expect((await lstat(link)).isSymbolicLink()).toBe(true);
      expect(await readFile(path, 'utf8')).toBe('new');
      expect((await stat(path)).mode & 0o777).toBe(0o640);
    },
  );

  it.skipIf(windows)(
    'lets nobody else read what will replace a private file',
    async () => {
      const path = join(where, 'a');
      await writeFile(path, 'old', { mode: 0o600 });
      const target = await DISK.create(path);
      await target.write(text('secret'));
      const beside = (await readdir(where)).find((name) => name !== 'a')!;
      expect((await stat(join(where, beside))).mode & 0o777).toBe(0o600);
      await target.commit();
      expect((await stat(path)).mode & 0o777).toBe(0o600);
    },
  );

  it('gives a new file the permissions any new file gets', async () => {
    await writeFile(join(where, 'plain'), '');
    const target = await DISK.create(join(where, 'a'));
    await target.commit();
    expect((await stat(join(where, 'a'))).mode).toBe(
      (await stat(join(where, 'plain'))).mode,
    );
  });

  it.skipIf(windows)(
    'makes the file a link points at when it is not there yet',
    async () => {
      await mkdir(join(where, 'real', 'in'), { recursive: true });
      // From where the link really is: `..` is `real`, not `where`.
      await symlink(join('..', 'next'), join(where, 'real', 'in', 'link'));
      await symlink('new.csv', join(where, 'real', 'next'));
      await symlink(join('real', 'in'), join(where, 'short'));
      const target = await DISK.create(join(where, 'short', 'link'));
      await target.write(text('new'));
      await target.commit();
      expect(await readFile(join(where, 'real', 'new.csv'), 'utf8')).toBe(
        'new',
      );
      for (const link of ['in/link', 'next'])
        expect((await lstat(join(where, 'real', link))).isSymbolicLink()).toBe(
          true,
        );
    },
  );

  it('makes the file a junction points at when it is not there yet', async () => {
    const link = join(where, 'link');
    await symlink(join(where, 'new.csv'), link, 'junction');
    const target = await DISK.create(link);
    await target.write(text('new'));
    await target.commit();
    expect(await readFile(join(where, 'new.csv'), 'utf8')).toBe('new');
    expect((await lstat(link)).isSymbolicLink()).toBe(true);
    expect((await readdir(where)).sort()).toEqual(['link', 'new.csv']);
  });

  it('refuses links that lead nowhere', async () => {
    await symlink(join(where, 'b'), join(where, 'a'), 'junction');
    await symlink(join(where, 'a'), join(where, 'b'), 'junction');
    await expect(DISK.create(join(where, 'a'))).rejects.toThrow('ELOOP');
    await symlink(join(where, 'none', 'x'), join(where, 'c'), 'junction');
    await expect(DISK.create(join(where, 'c'))).rejects.toThrow('ENOENT');
    expect((await readdir(where)).sort()).toEqual(['a', 'b', 'c']);
  });

  it('refuses a place it may not write', async () => {
    const path = join(where, 'a');
    await writeFile(path, 'old');
    await chmod(path, 0o440);
    await expect(DISK.create(path)).rejects.toThrow(
      windows ? 'EPERM' : 'EACCES',
    );
    await chmod(path, 0o640); // Windows deletes no read-only file
    await expect(DISK.create(where)).rejects.toThrow('is not a file');
    const missing = join(where, 'none', 'a');
    await expect(DISK.create(missing)).rejects.toThrow(
      `cannot write ${missing}: ENOENT`,
    );
    expect(await readdir(where)).toEqual(['a']);
  });
});
