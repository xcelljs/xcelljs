import { spawnSync } from 'node:child_process';

/**
 * External tools used to cross-check output (Python zipfile, openpyxl, Info-ZIP).
 * Tests that need them are skipped when they are missing, and always when
 * XCELLJS_SKIP_EXTERNAL is set: the coverage run sets it to prove that 100%
 * coverage never depends on what is installed on the machine.
 */
const skip = Boolean(process.env.XCELLJS_SKIP_EXTERNAL);

function available(command: string, args: string[]): boolean {
  return !skip && spawnSync(command, args).status === 0;
}

export const hasPython = available('python3', ['--version']);
export const hasOpenpyxl = available('python3', [
  '-I',
  '-c',
  'import openpyxl',
]);
export const hasUnzip = available('unzip', ['-v']);
