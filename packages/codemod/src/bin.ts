#!/usr/bin/env node
import { readFileSync, readdirSync, statSync, writeFileSync } from 'node:fs';

import { run } from './run';

process.exitCode = run(
  process.argv.slice(2),
  {
    list: (path) =>
      readdirSync(path, { withFileTypes: true }).map((entry) => ({
        name: entry.name,
        directory: entry.isDirectory(),
        link: entry.isSymbolicLink(),
      })),
    // `statSync` throws where there is nothing, which is what the run
    // reads as "no such path".
    folder: (path) => statSync(path).isDirectory(),
    read: (path) => {
      const bytes = readFileSync(path);
      const text = bytes.toString('utf8');
      // Decoding never fails: a byte it cannot read becomes U+FFFD, and
      // writing that back would make the loss the file. So the text is
      // taken only where it spells the very same bytes again. Done this
      // way round rather than with `TextDecoder`, which eats a BOM.
      return Buffer.from(text, 'utf8').equals(bytes) ? text : undefined;
    },
    write: (path, text) => {
      writeFileSync(path, text, 'utf8');
    },
  },
  (line) => {
    console.log(line);
  },
  process.cwd(),
);
