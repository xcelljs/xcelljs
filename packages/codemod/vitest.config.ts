import { defineConfig } from 'vitest/config';

// Test policy (AGENTS.md "Testing"): 100% statement, branch, function and line
// coverage. Coverage runs skip tests that need external tools
// (XCELLJS_SKIP_EXTERNAL), so 100% never depends on Python or unzip.
const coverage = process.argv.includes('--coverage');

export default defineConfig({
  test: {
    include: ['src/**/*.test.ts'],
    env: coverage ? { XCELLJS_SKIP_EXTERNAL: '1' } : {},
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
