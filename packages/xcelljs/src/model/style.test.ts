import { describe, expect, it } from 'vitest';

import { BORDER_EDGES } from './style';

describe('style model', () => {
  it('lists the border edges in the order <border> children appear', () => {
    expect(BORDER_EDGES).toEqual([
      'left',
      'right',
      'top',
      'bottom',
      'diagonal',
      'vertical',
      'horizontal',
    ]);
  });
});
