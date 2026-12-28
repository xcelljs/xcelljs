#!/usr/bin/env node
import { run } from './run';

// No top-level await: the bin is loaded as a module and the exit code is
// set when the work is done.
void run(process.argv.slice(2)).then((code) => {
  process.exitCode = code;
});
