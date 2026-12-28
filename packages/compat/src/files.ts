import type { WritableLike } from './outlet';

import { XcellError } from '@xcelljs/core';

/** A file being written to, which whoever opened it has to close. */
export interface OpenFile extends WritableLike {
  destroy(): void;
}

/** What is used of `node:fs`. */
interface FileSystem {
  readFileSync(path: string): Uint8Array;
  createWriteStream(path: string): OpenFile;
  openAsBlob(path: string): Promise<Blob>;
  readonly promises: {
    readFile(path: string): Promise<Uint8Array>;
    writeFile(path: string, bytes: Uint8Array): Promise<void>;
    stat(path: string): Promise<{ isFile(): boolean }>;
  };
}

/**
 * The file system, asked for when a file is named and not before. An
 * `import` of `node:fs`, even one inside a function, is something a
 * bundler for the browser stops at, and ExcelJS code that never names a
 * file runs there too.
 *
 * `instead` says what works without one.
 */
function fileSystem(member: string, instead: string): FileSystem {
  const { process } = globalThis as {
    process?: { getBuiltinModule?(id: string): FileSystem | undefined };
  };
  const fs = process?.getBuiltinModule?.('node:fs');
  if (!fs)
    throw new XcellError(
      `${member} needs a file system, and there is none here (in a browser, for one); ${instead}. See https://xcelljs.github.io/xcelljs/migration`,
    );
  return fs;
}

/** What went wrong in reading a file, in ExcelJS's words where it has any. */
function reading(path: string, error: unknown): unknown {
  return (error as { code?: unknown }).code === 'ENOENT'
    ? new XcellError(`File not found: ${path}`, { cause: error })
    : error;
}

/** Everything in a file. */
export async function readPath(
  path: string,
  member: string,
  instead: string,
): Promise<Uint8Array> {
  const fs = fileSystem(member, instead);
  try {
    return await fs.promises.readFile(path);
  } catch (error) {
    throw reading(path, error);
  }
}

/** The same at once, for a call that gives no promise. */
export function readPathNow(
  path: string,
  member: string,
  instead: string,
): Uint8Array {
  const fs = fileSystem(member, instead);
  try {
    return fs.readFileSync(path);
  } catch (error) {
    throw reading(path, error);
  }
}

/**
 * Writes a file. The bytes are made first, so what cannot be written
 * leaves the file that was there as it was.
 */
export async function writePath(
  path: string,
  making: () => Promise<Uint8Array>,
  member: string,
  instead: string,
): Promise<void> {
  const fs = fileSystem(member, instead);
  await fs.promises.writeFile(path, await making());
}

/**
 * A file to be read as it is needed, so a large one is never held whole.
 * What is not an ordinary file (a pipe) has no places to go back to, and
 * is read to its end.
 */
export function pathToOpen(
  path: string,
  member: string,
  instead: string,
): () => Promise<Blob | Uint8Array> {
  const fs = fileSystem(member, instead);
  return async () => {
    try {
      const plain = (await fs.promises.stat(path)).isFile();
      return await (plain ? fs.openAsBlob(path) : fs.promises.readFile(path));
    } catch (error) {
      throw reading(path, error);
    }
  };
}

/** A file being written to, piece by piece. */
export function pathToWrite(
  path: string,
  member: string,
  instead: string,
): OpenFile {
  return fileSystem(member, instead).createWriteStream(path);
}
