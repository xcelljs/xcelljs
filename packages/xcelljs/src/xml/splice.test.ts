import { describe, expect, it } from 'vitest';

import { splice } from './splice';

describe('splice', () => {
  it('replaces and inserts while copying the rest', () => {
    expect(
      splice('0123456789', [
        { start: 7, end: 7, text: 'X' },
        { start: 2, end: 4, text: 'ab' },
        { start: 7, end: 7, text: 'Y' },
      ]),
    ).toBe('01ab456XY789');
  });

  it('returns the source when there are no edits', () => {
    expect(splice('abc', [])).toBe('abc');
  });

  it('edits at both ends and deletes', () => {
    expect(
      splice('abc', [
        { start: 3, end: 3, text: '!' },
        { start: 0, end: 0, text: '>' },
        { start: 1, end: 2, text: '' },
      ]),
    ).toBe('>ac!');
    expect(splice('abc', [{ start: 0, end: 3, text: 'xyz' }])).toBe('xyz');
  });

  it('allows adjacent edits', () => {
    expect(
      splice('abcd', [
        { start: 2, end: 4, text: 'Y' },
        { start: 0, end: 2, text: 'X' },
      ]),
    ).toBe('XY');
  });

  it('puts an insertion before a replacement at the same position, in either order', () => {
    const replace = { start: 1, end: 3, text: 'R' };
    const insert = { start: 1, end: 1, text: 'I' };
    expect(splice('abcd', [insert, replace])).toBe('aIRd');
    expect(splice('abcd', [replace, insert])).toBe('aIRd');
  });

  it.each([
    [
      'overlapping',
      [
        { start: 1, end: 3, text: '' },
        { start: 2, end: 2, text: '' },
      ],
    ],
    [
      'two replacements of the same start',
      [
        { start: 1, end: 2, text: '' },
        { start: 1, end: 3, text: '' },
      ],
    ],
    ['reversed', [{ start: 3, end: 2, text: '' }]],
    ['past the end', [{ start: 2, end: 5, text: '' }]],
    ['negative', [{ start: -1, end: 1, text: '' }]],
  ])('rejects %s edits', (_, edits) => {
    expect(() => splice('0123', edits)).toThrow(RangeError);
    expect(() => splice('0123', edits)).toThrow(
      /overlapping or invalid edit at/,
    );
  });
});
