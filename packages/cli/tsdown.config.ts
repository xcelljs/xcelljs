import { defineConfig } from 'tsdown';

export default defineConfig({
  entry: { cli: 'src/cli.ts' },
  format: 'esm',
  target: 'es2023',
  platform: 'node',
  fixedExtension: false,
  dts: false,
});
