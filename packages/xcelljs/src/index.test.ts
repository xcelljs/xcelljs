import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';

import { VERSION } from './index';

describe('xcelljs', () => {
  it('says the version its package.json has', () => {
    // `scripts/version.mjs` changes both.
    const manifest = JSON.parse(
      readFileSync(new URL('../package.json', import.meta.url), 'utf8'),
    ) as { version: string };
    expect(VERSION).toBe(manifest.version);
  });
});
