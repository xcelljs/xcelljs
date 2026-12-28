import { describe, expect, it } from 'vitest';

import { RULES } from './rules';

describe('the rules a validator is allowed to have', () => {
  it('carries the measurement that earned every one', () => {
    for (const [name, rule] of Object.entries(RULES)) {
      expect(rule.says, name).not.toBe('');
      // A rule may only say what was seen, in an Excel named and dated.
      // Without that, a green build goes red over a file Excel opens.
      expect(rule.measured, name).toMatch(
        /16\.11[58][^)]*, 20\d\d-\d\d-\d\d\)/u,
      );
    }
  });

  it('names each rule for what is wrong, not for what to do', () => {
    expect(Object.keys(RULES).sort()).toEqual([
      'autofilter-without-header-row',
      'cells-out-of-order',
      'empty-list',
      'flag-with-space',
      'gradient-out-of-range',
      'gradient-stop-without-color',
      'merges-overlap',
      'ref-error-keeps-address',
      'table-columns-mismatch',
      'table-id-repeated',
      'table-range-backwards',
      'validation-string-too-long',
    ]);
  });
});
