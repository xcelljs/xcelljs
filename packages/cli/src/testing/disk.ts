import type { Disk, Target } from '../disk';

import { run } from '../run';

/** What was put on a disk, and how many files are still open or unfinished. */
export interface Kept {
  readonly wrote: Record<string, Uint8Array>;
  pending: number;
}

/** A disk holding exactly what a case puts on it, and keeping what is written. */
export function disk(
  files: Readonly<Record<string, Uint8Array>>,
  kept: Kept = { wrote: {}, pending: 0 },
): Disk {
  const read = (path: string): Promise<Uint8Array> => {
    const bytes = files[path];
    if (bytes === undefined)
      return Promise.reject(new Error(`no such file: ${path}`));
    return Promise.resolve(bytes);
  };
  return {
    read,
    write: (path, bytes) => {
      kept.wrote[path] = bytes;
      return Promise.resolve();
    },
    open: async (path) => {
      const bytes = await read(path);
      kept.pending += 1;
      return {
        size: bytes.length,
        read: (offset, length) =>
          Promise.resolve(bytes.slice(offset, offset + length)),
        close: () => {
          kept.pending -= 1;
          return Promise.resolve();
        },
      };
    },
    create: (path) => {
      const chunks: Uint8Array[] = [];
      kept.pending += 1;
      const target: Target = {
        write: (bytes) => {
          chunks.push(bytes.slice());
          return Promise.resolve();
        },
        commit: () => {
          kept.pending -= 1;
          kept.wrote[path] = new Uint8Array(Buffer.concat(chunks));
          return Promise.resolve();
        },
        discard: () => {
          kept.pending -= 1;
          return Promise.resolve();
        },
      };
      return Promise.resolve(target);
    },
    match: (path) => Promise.resolve([path]),
  };
}

/** A disk that answers everything with a reason that is no `Error`. */
export const refusing: Disk = {
  read: () => Promise.reject('the disk said no'),
  write: () => Promise.reject('the disk said no'),
  open: () => Promise.reject('the disk said no'),
  create: () => Promise.reject('the disk said no'),
  match: (path) => Promise.resolve([path]),
};

export async function capture(
  args: string[],
  files: Readonly<Record<string, Uint8Array>> = {},
  change: (made: Disk) => Disk = (made) => made,
): Promise<{ code: number; lines: string[] } & Kept> {
  const lines: string[] = [];
  const kept: Kept = { wrote: {}, pending: 0 };
  const code = await run(
    args,
    (line) => lines.push(line),
    change(disk(files, kept)),
  );
  return { code, lines, ...kept };
}
