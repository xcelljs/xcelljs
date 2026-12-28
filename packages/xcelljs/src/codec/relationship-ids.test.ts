import { describe, expect, it } from 'vitest';

import { RelationshipIds } from './relationship-ids';

describe('RelationshipIds', () => {
  it('skips ids in use and never hands one out twice', () => {
    const ids = new RelationshipIds(['rId1', 'rId3']);
    expect([ids.allocate(), ids.allocate(), ids.allocate()]).toEqual([
      'rId2',
      'rId4',
      'rId5',
    ]);
    expect(new RelationshipIds().allocate()).toBe('rId1');
  });
});
