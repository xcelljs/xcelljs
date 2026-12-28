import { cpuUsage, env } from 'node:process';

/**
 * Milliseconds of CPU this process has burned, user and system together.
 *
 * The performance tests here guard against an algorithm that walks
 * everything twice — `O(n²)` where `O(n)` was meant — and that is **work
 * done**, not time passed. A wall clock cannot tell the two apart: the
 * coverage run starts one worker per test file (ninety-odd of them), so a
 * test can sit ready for seconds while the machine runs somebody else, and
 * three of these budgets were overrun that way on an otherwise green
 * tree. CPU time is what the test itself spent, so it barely moves under
 * that load, and the same budget that used to be a coin toss is now a
 * limit on the work.
 *
 * Counting coverage is work too, and none of the algorithm's: it makes the
 * tightest loops three to four times slower, which a slow machine turns into
 * a budget overrun. `vitest.config.ts` says when it is on, and that much is
 * taken off. The run without coverage holds the budgets as they are written.
 */
export function cpuMillis(): number {
  const { user, system } = cpuUsage();
  return (user + system) / 1000 / (env.XCELLJS_COVERAGE === undefined ? 1 : 4);
}
