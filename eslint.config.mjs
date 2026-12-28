import eslint from '@eslint/js';
import unusedImports from 'eslint-plugin-unused-imports';
import tsEslint from 'typescript-eslint';

const NETWORK_GLOBALS = [
  'fetch',
  'XMLHttpRequest',
  'WebSocket',
  'EventSource',
  'Image',
  'navigator',
  'importScripts',
];
const NETWORK_MODULES = {
  regex:
    '^(node:)?(http|https|http2|net|tls|dgram|dns|child_process|inspector|worker_threads)(/|$)|^(undici|axios|got|node-fetch|ws)(/|$)',
};
/** The way to a Node module that no bundler sees, and no import rule either. */
const NODE_MODULE = {
  selector: 'Identifier[name="getBuiltinModule"]',
  message: 'Only packages/compat/src/files.ts asks for a Node module.',
};

export default tsEslint.config(
  {
    ignores: [
      '**/node_modules/**',
      '**/dist/**',
      'apps/docs/api/**',
      'apps/docs/ko/api/**',
      '**/.vitepress/cache/**',
      '**/.turbo/**',
      '**/coverage/**',
    ],
  },
  eslint.configs.recommended,
  tsEslint.configs.recommended,
  {
    plugins: {
      'unused-imports': unusedImports,
    },
    rules: {
      '@typescript-eslint/consistent-type-imports': 'error',
      '@typescript-eslint/no-unused-vars': 'off',
      'unused-imports/no-unused-imports': 'error',
      'unused-imports/no-unused-vars': [
        'warn',
        {
          vars: 'all',
          varsIgnorePattern: '^_',
          args: 'after-used',
          argsIgnorePattern: '^_',
        },
      ],
      // CSP-safe: the library must run under strict Content-Security-Policy (exceljs#713).
      'no-eval': 'error',
      'no-new-func': 'error',
      'no-implied-eval': 'error',
      // `== null` asks for null and undefined at once; nothing else may.
      eqeqeq: ['error', 'always', { null: 'ignore' }],
    },
  },
  {
    // Traps only the types can see. Tests
    // are left out: they call ExcelJS and Node streams without waiting, on
    // purpose.
    files: ['packages/*/src/**/*.ts'],
    ignores: ['**/*.test.ts', '**/src/testing/**'],
    languageOptions: {
      parserOptions: {
        projectService: true,
        tsconfigRootDir: import.meta.dirname,
      },
    },
    rules: {
      'array-callback-return': 'error',
      '@typescript-eslint/await-thenable': 'error',
      '@typescript-eslint/no-array-delete': 'error',
      '@typescript-eslint/no-floating-promises': 'error',
      '@typescript-eslint/no-for-in-array': 'error',
      '@typescript-eslint/no-misused-promises': 'error',
      '@typescript-eslint/prefer-promise-reject-errors': 'error',
      '@typescript-eslint/require-array-sort-compare': 'error',
    },
  },
  {
    // Every address in a workbook was chosen by whoever made the file, so
    // nothing here fetches one.
    files: ['packages/*/src/**/*.ts'],
    ignores: ['**/*.test.ts', '**/src/testing/**'],
    rules: {
      'no-restricted-globals': ['error', ...NETWORK_GLOBALS],
      'no-restricted-properties': [
        'error',
        ...['globalThis', 'window', 'self'].flatMap((object) =>
          NETWORK_GLOBALS.map((property) => ({ object, property })),
        ),
      ],
      'no-restricted-imports': ['error', { patterns: [NETWORK_MODULES] }],
    },
  },
  {
    // The libraries run in a browser too, where an import of a Node module,
    // even one inside a function, stops a bundler.
    files: ['packages/{xcelljs,compat}/src/**/*.ts'],
    ignores: ['**/*.test.ts', '**/src/testing/**'],
    rules: {
      'no-restricted-imports': [
        'error',
        { patterns: [NETWORK_MODULES, { group: ['node:*'] }] },
      ],
      'no-restricted-syntax': ['error', 'ImportExpression', NODE_MODULE],
    },
  },
  {
    // The one place that asks for a file, and only when it is given its name.
    files: ['packages/compat/src/files.ts'],
    rules: { 'no-restricted-syntax': ['error', 'ImportExpression'] },
  },
);
