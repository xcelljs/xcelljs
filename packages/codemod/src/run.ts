import { join, relative, sep } from 'node:path';

import { NATIVE, rewriteNative } from './native';
import { FROM, TO, rewriteSource } from './rewrite';

/** One thing in a folder, as the disk hands it over. */
export interface Entry {
  readonly name: string;
  readonly directory: boolean;
  /** A link is never followed: it may lead out of the folder given. */
  readonly link: boolean;
}

/**
 * The disk, as this tool needs it. A run takes one rather than reaching
 * for `node:fs` itself, so a test can hand it a folder made of strings.
 */
export interface Disk {
  /** What is in a folder, in any order. */
  list(path: string): readonly Entry[];
  /** Whether the path is a folder. Throws where there is nothing. */
  folder(path: string): boolean;
  /**
   * The file as text, or `undefined` where its bytes are not UTF-8. A
   * file this tool cannot read back byte for byte is one it must not
   * write: decoding would turn every byte it did not understand into a
   * replacement character, and writing would make that loss the file.
   */
  read(path: string): string | undefined;
  write(path: string, text: string): void;
}

/** The files this tool reads. A `.d.ts` is caught by `.ts`. */
const EXTENSIONS = [
  '.ts',
  '.tsx',
  '.mts',
  '.cts',
  '.js',
  '.jsx',
  '.mjs',
  '.cjs',
] as const;

/** Folders never walked into, whatever is in them. */
const PASSED_OVER = ['node_modules', '.git'] as const;

const HELP = `xcell-codemod

Moves \`${FROM}\` imports to \`${TO}\`, and reports the places it will
not touch, with the file and the line to look at.

Usage:
  xcell-codemod [path...]      Rewrite the files under each path (default: .)
  xcell-codemod --check [path...]  Write nothing; say what would change

Options:
      --native     Move the calls to \`${NATIVE}\` as well, not the path alone.
                   A file moves whole or not at all: where one use has no
                   native call behind it, the file is left as it is and
                   every such place is named.
      --check      Change no file. Ends non-zero if something would change.
  -h, --help       Show this help

Files read: ${EXTENSIONS.join(' ')}. ${PASSED_OVER.join(' and ')} are passed
over, and so is anything reached through a link.

A file whose bytes are not UTF-8 is read, said out loud and left alone.

A note is a place to look at by hand, not a failure: notes alone leave the
exit code at 0, in \`--check\` as well. Only a change does otherwise.
`;

/** Whether this name is one of the files the tool reads. */
function reads(name: string): boolean {
  return EXTENSIONS.some((end) => name.endsWith(end));
}

/**
 * Every file to look at under `path`, deepest last and sorted by name at
 * each step, so the same tree always comes out in the same order.
 */
function walk(disk: Disk, path: string): readonly string[] {
  if (!disk.folder(path)) return reads(path) ? [path] : [];
  const found: string[] = [];
  // By name, by the code point: a folder holds no two of the same name,
  // and the order must not turn on where the machine is.
  const entries = [...disk.list(path)].sort((a, b) =>
    a.name < b.name ? -1 : 1,
  );
  for (const entry of entries) {
    if (entry.link) continue;
    const here = join(path, entry.name);
    if (entry.directory) {
      if (PASSED_OVER.includes(entry.name as (typeof PASSED_OVER)[number]))
        continue;
      found.push(...walk(disk, here));
      continue;
    }
    if (reads(entry.name)) found.push(here);
  }
  return found;
}

/** How a path reads from where the tool was run, in this platform's slashes. */
function named(from: string, path: string): string {
  const near = relative(from, path);
  return near === '' || near.startsWith('..')
    ? path
    : near.split(sep).join('/');
}

/**
 * Runs the tool over the paths given and returns the process exit code.
 * Takes the disk and the place to write to, so a test needs neither.
 */
export function run(
  args: readonly string[],
  disk: Disk,
  out: (line: string) => void,
  from: string,
): number {
  const paths: string[] = [];
  let check = false;
  let native = false;
  for (const arg of args) {
    if (arg === '-h' || arg === '--help') {
      out(HELP);
      return 0;
    }
    if (arg === '--check') {
      check = true;
      continue;
    }
    if (arg === '--native') {
      native = true;
      continue;
    }
    if (arg.startsWith('-')) {
      out(`xcell-codemod: there is no option "${arg}". Try --help.`);
      return 2;
    }
    paths.push(arg);
  }
  if (paths.length === 0) paths.push(from);

  const files = new Set<string>();
  for (const path of paths) {
    // Asked once, here, so that trouble deeper in the tree comes up as
    // itself and is not read as "that path is not there".
    try {
      disk.folder(path);
    } catch {
      out(`xcell-codemod: there is nothing at "${named(from, path)}".`);
      return 2;
    }
    // A file named twice, or named and walked into, is still one file.
    for (const found of walk(disk, path)) files.add(found);
  }

  let changed = 0;
  let touched = 0;
  for (const file of files) {
    const here = named(from, file);
    const was = disk.read(file);
    if (was === undefined) {
      out(
        `${here}:1:1 encoding — these bytes are not UTF-8, so the file is left exactly as it is`,
      );
      continue;
    }
    const result = native ? rewriteNative(was, file) : rewriteSource(was, file);
    for (const note of result.notes)
      out(`${here}:${note.line}:${note.column} ${note.kind} — ${note.why}`);
    if (result.code === was) continue;
    changed += result.changed;
    touched += 1;
    if (!check) disk.write(file, result.code);
  }

  // `native` mode counts both of its steps, and the first step's work
  // is paths, not calls. One word covers the two: a change.
  const what = `${String(changed)} ${native ? 'change' : 'path'}${changed === 1 ? '' : 's'} in ${String(touched)} file${touched === 1 ? '' : 's'}`;
  const did = check
    ? native
      ? 'would make'
      : 'would move'
    : native
      ? 'made'
      : 'moved';
  if (touched === 0)
    out(
      `xcell-codemod: nothing to move in ${String(files.size)} file${files.size === 1 ? '' : 's'}.`,
    );
  else out(`xcell-codemod: ${did} ${what}.`);
  return check && touched > 0 ? 1 : 0;
}
