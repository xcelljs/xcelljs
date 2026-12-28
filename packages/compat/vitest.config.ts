import { defineConfig } from 'vitest/config';

// Test policy (AGENTS.md "Testing"): 100% statement, branch, function and line
// coverage. Coverage runs skip tests that need external tools
// (XCELLJS_SKIP_EXTERNAL), so 100% never depends on Python or unzip.
const coverage = process.argv.includes('--coverage');

export default defineConfig({
  test: {
    include: ['src/**/*.test.ts'],
    // A test of ours is slow where it means to be — a password hashed
    // Excel's own 100,000 times, a budget test working through tens of
    // thousands of rows — and what those watch is their own CPU time,
    // not the clock. With a worker per file the machine is shared, so
    // the clock runs on while they wait their turn: the limit is there
    // to catch something that never finishes, and this is long enough
    // not to catch the ones that do.
    testTimeout: 30_000,
    env: coverage ? { XCELLJS_SKIP_EXTERNAL: '1', XCELLJS_COVERAGE: '1' } : {},
    coverage: {
      provider: 'v8',
      include: ['src/**/*.ts'],
      exclude: ['src/**/*.test.ts', 'src/testing/**'],
      thresholds: {
        statements: 100,
        branches: 100,
        functions: 100,
        lines: 100,
      },
    },
  },
});
