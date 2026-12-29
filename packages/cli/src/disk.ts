import { randomUUID } from 'node:crypto';
import { constants } from 'node:fs';
import {
  access,
  open,
  readFile,
  readdir,
  readlink,
  realpath,
  rename,
  rm,
  stat,
  writeFile,
} from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';

/** A file open for reading, any part of it at a time. */
export interface Source {
  readonly size: number;
  read(offset: number, length: number): Promise<Uint8Array>;
  close(): Promise<void>;
}

/**
 * A file being written. Nothing is at its path, and what was there stays,
 * until `commit`; one of `commit` and `discard` ends it, and a `commit`
 * that fails is followed by a `discard`.
 */
export interface Target {
  write(bytes: Uint8Array): Promise<void>;
  commit(): Promise<void>;
  discard(): Promise<void>;
}

/** Where the bytes come from and go, so the tests need no file system. */
export interface Disk {
  read(path: string): Promise<Uint8Array>;
  write(path: string, bytes: Uint8Array): Promise<void>;
  open(path: string): Promise<Source>;
  create(path: string): Promise<Target>;
  /** The files a name given to the command stands for. */
  match(path: string): Promise<readonly string[]>;
}

export const DISK: Disk = {
  read: (path) => readFile(path),
  write: (path, bytes) => writeFile(path, bytes),
  open: openSource,
  create: createTarget,
  match: (path) => matching(path),
};

/**
 * The files `path` stands for. The shells of Windows hand `*.xlsx` over as it
 * is, where others put the names in its place, so there it is done here: `*`
 * and `?` in the last part of the path, which no file there has in its name.
 * What matches nothing stays as it was given, to be said to be missing.
 *
 * Left out, unless the pattern begins the same way, are hidden names and the
 * `~$book.xlsx` Excel keeps beside a workbook while it is open.
 */
export async function matching(
  path: string,
  windows = process.platform === 'win32',
): Promise<readonly string[]> {
  const name = /[^\\/:]*$/.exec(path)![0];
  if (!windows || !/[*?]/.test(name)) return [path];
  const folder = path.slice(0, path.length - name.length);
  const like = new RegExp(
    `^${name
      .replace(/[\\^$.|+()[\]{}]/g, '\\$&')
      .replace(/\*+/g, '.*')
      .replaceAll('?', '.')}$`,
    'isu',
  );
  const entries = await readdir(folder || '.', { withFileTypes: true }).catch(
    () => [],
  );
  const found = entries
    .filter((entry) => !entry.isDirectory() && like.test(entry.name))
    .map((entry) => entry.name)
    .filter((one) => !/^(\.|~\$)/.test(one) || one[0] === name[0])
    .sort();
  return found.length > 0 ? found.map((one) => folder + one) : [path];
}

async function openSource(path: string): Promise<Source> {
  const handle = await open(path, 'r');
  const info = await handle.stat();
  if (!info.isFile()) {
    await handle.close();
    throw new Error(`${path} is not a file`);
  }
  const { size } = info;
  return {
    size,
    read: async (offset, length) => {
      // A broken archive may ask for any numbers at all.
      if (offset < 0 || length < 0 || offset + length > size)
        throw new RangeError(
          `bytes ${offset} to ${offset + length} are not in ${path}`,
        );
      const bytes = new Uint8Array(length);
      let at = 0;
      while (at < length) {
        const { bytesRead } = await handle.read(
          bytes,
          at,
          length - at,
          offset + at,
        );
        if (bytesRead === 0)
          throw new Error(`${path} was cut short while it was read`);
        at += bytesRead;
      }
      return bytes;
    },
    close: () => handle.close(),
  };
}

/**
 * Writes beside the file and puts it in place at the end, so a file that
 * could not be made whole is never seen. As with writing to the file
 * itself, a link is followed, a file that may not be written is refused,
 * and one that is replaced keeps its permissions.
 */
async function createTarget(path: string): Promise<Target> {
  const place = await placeOf(path);
  const old = await modeOf(place, path);
  const beside = join(dirname(place), `.xcell-${randomUUID()}.tmp`);
  // What it holds is nobody else's to read until it has the permissions of
  // the file it stands in for.
  const mode = old === undefined ? 0o666 : 0o600;
  const handle = await open(beside, 'wx', mode).catch((error: unknown) => {
    // The name it gives is one nobody asked for.
    throw new Error(
      `cannot write ${path}: ${(error as { code: string }).code}`,
    );
  });
  return {
    write: (bytes) => handle.writeFile(bytes),
    commit: async () => {
      if (old !== undefined) await handle.chmod(old);
      await handle.close();
      await rename(beside, place).catch((error: unknown) => {
        throw new Error(notReplaced(path, (error as { code: string }).code));
      });
    },
    discard: async () => {
      await handle.close(); // closing twice is allowed
      await rm(beside, { force: true });
    },
  };
}

/**
 * Why a finished file could not be put at `path`, which was found writable
 * before: on Windows, mostly because Excel or another program holds it open.
 */
export function notReplaced(path: string, code: string): string {
  const held = ['EPERM', 'EBUSY', 'EACCES'].includes(code);
  return `cannot write ${path}: ${code}${held ? '; another program may have it open' : ''}`;
}

/**
 * Where writing to `path` would put a file: past every link on the way, the
 * last of which may point at a file that is not there yet.
 */
async function placeOf(path: string): Promise<string> {
  try {
    return await realpath(path);
  } catch (error) {
    if ((error as { code: string }).code !== 'ENOENT') throw error;
  }
  const link = await readlink(path).catch(() => undefined);
  if (link === undefined) return path;
  // A link is read from the folder it is really in.
  return await placeOf(resolve(await realpath(dirname(path)), link));
}

/** The permissions of the file already at `place`, if there is one. */
async function modeOf(
  place: string,
  path: string,
): Promise<number | undefined> {
  const info = await stat(place).catch(() => undefined);
  if (info === undefined) return undefined;
  if (!info.isFile()) throw new Error(`${path} is not a file`);
  await access(place, constants.W_OK);
  return info.mode & 0o7777;
}
