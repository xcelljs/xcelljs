import { defineConfig } from 'tsdown';

export default defineConfig({
  entry: { index: 'src/index.ts', bin: 'src/bin.ts' },
  format: 'esm',
  target: 'es2023',
  platform: 'node',
  fixedExtension: false,
  dts: true,
});
