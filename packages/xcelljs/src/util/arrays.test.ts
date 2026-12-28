import { describe, expect, it } from 'vitest';

import { pushAll } from './arrays';

describe('pushAll', () => {
  it('adds what is there, however much of it', () => {
    const into = [0];
    pushAll(into, [1, 2]);
    expect(into).toEqual([0, 1, 2]);
    pushAll(into, new Array<number>(1_000_000).fill(3));
    expect(into).toHaveLength(1_000_003);
  });
});
