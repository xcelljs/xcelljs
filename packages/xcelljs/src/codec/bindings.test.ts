import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { bind } from './bindings';

const outer = new Map([
  ['', 'urn:main'],
  ['r', 'urn:r'],
]);

describe('bind', () => {
  it('is the same scope where nothing is declared', () => {
    expect(bind(outer, [{ name: 'r:id', value: 'x' }])).toBe(outer);
  });

  it('lays declarations over those above, as one map', () => {
    const inner = bind(outer, [
      { name: 'xmlns:a', value: 'urn:a' },
      { name: 'xmlns', value: 'urn:other' },
    ]);
    const deepest = bind(inner, [{ name: 'xmlns:r', value: 'urn:r2' }]);
    const told: string[] = [];
    deepest.forEach((uri, prefix, map) => {
      expect(map).toBe(deepest);
      told.push(`${prefix}=${uri}`);
    });
    expect(told).toEqual(['=urn:other', 'r=urn:r2', 'a=urn:a']);
    expect([...deepest.keys()]).toEqual(['', 'r', 'a']);
    expect([...deepest.values()]).toEqual(['urn:other', 'urn:r2', 'urn:a']);
    expect([...deepest]).toEqual([...new Map(deepest)]);
    expect(deepest.size).toBe(3);
    expect([deepest.get('a'), deepest.get('r'), deepest.get('no')]).toEqual([
      'urn:a',
      'urn:r2',
      undefined,
    ]);
    expect([deepest.has('a'), deepest.has('no')]).toEqual([true, false]);
    // What is above stays as it was.
    expect(inner.get('r')).toBe('urn:r');
    expect(outer.size).toBe(2);
  });

  it('copies nothing for an element that declares one more', () => {
    const many = new Map(
      Array.from({ length: 256 }, (_, i) => [`p${i}`, 'urn:x'] as const),
    );
    const began = cpuMillis();
    for (let i = 0; i < 200_000; i++)
      expect_(bind(many, [{ name: 'xmlns:q', value: 'urn:q' }]).get('p9'));
    // A copy each is 51 million entries, some four seconds of them.
    expect(cpuMillis() - began).toBeLessThan(1500);
  });
});

function expect_(uri: string | undefined): void {
  if (uri !== 'urn:x') throw new Error(`read ${uri}`);
}
