import { describe, expect, it } from 'vitest';

import { SpreadsheetError } from '../util/errors';
import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
  Spelling,
  bind,
} from './namespace';

const attrs = (...pairs: [string, string][]) =>
  pairs.map(([name, value]) => ({ name, value }));

describe('Spelling.fromRoot', () => {
  it('reads SpreadsheetML as the default namespace', () => {
    const spelling = Spelling.fromRoot(
      'worksheet',
      attrs(['xmlns', NS_MAIN], ['xmlns:r', NS_RELATIONSHIPS]),
    );
    expect(spelling).toEqual(new Spelling('', false, 'r'));
  });

  it('reads a prefixed SpreadsheetML namespace', () => {
    const spelling = Spelling.fromRoot(
      'x:worksheet',
      attrs(['xmlns:x', NS_MAIN], ['xmlns:rel', NS_RELATIONSHIPS]),
    );
    expect(spelling.prefix).toBe('x');
    expect(spelling.strict).toBe(false);
    expect(spelling.relationshipsPrefix).toBe('rel');
  });

  it('reads Strict namespaces', () => {
    const spelling = Spelling.fromRoot(
      'workbook',
      attrs(['xmlns', NS_MAIN_STRICT], ['xmlns:r', NS_RELATIONSHIPS_STRICT]),
    );
    expect(spelling).toEqual(new Spelling('', true, 'r'));
  });

  it('is Strict when any binding of the main namespace is', () => {
    const spelling = Spelling.fromRoot(
      'worksheet',
      attrs(['xmlns', NS_MAIN], ['xmlns:x', NS_MAIN_STRICT]),
    );
    expect(spelling.prefix).toBe('');
    expect(spelling.strict).toBe(true);
  });

  it.each([
    ['default first', attrs(['xmlns', NS_MAIN], ['xmlns:x', NS_MAIN])],
    ['prefix first', attrs(['xmlns:x', NS_MAIN], ['xmlns', NS_MAIN])],
  ])(
    'prefers the prefix the root uses when bound twice (%s)',
    (_, attributes) => {
      expect(Spelling.fromRoot('x:worksheet', attributes).prefix).toBe('x');
    },
  );

  it.each([
    ['default first', attrs(['xmlns', NS_MAIN], ['xmlns:y', NS_MAIN])],
    ['prefix first', attrs(['xmlns:y', NS_MAIN], ['xmlns', NS_MAIN])],
  ])(
    'prefers the default namespace for an unprefixed root (%s)',
    (_, attributes) => {
      expect(Spelling.fromRoot('worksheet', attributes).prefix).toBe('');
    },
  );

  it('keeps the first relationships prefix', () => {
    const spelling = Spelling.fromRoot(
      'worksheet',
      attrs(
        ['xmlns', NS_MAIN],
        ['xmlns:r', NS_RELATIONSHIPS],
        ['xmlns:r2', NS_RELATIONSHIPS_STRICT],
      ),
    );
    expect(spelling.relationshipsPrefix).toBe('r');
  });

  it('leaves the relationships prefix unset when none is declared', () => {
    expect(
      Spelling.fromRoot('worksheet', attrs(['xmlns', NS_MAIN]))
        .relationshipsPrefix,
    ).toBeUndefined();
  });

  it('ignores attributes that are not namespace declarations', () => {
    const spelling = Spelling.fromRoot(
      'worksheet',
      attrs(
        ['xmlnsfoo', NS_RELATIONSHIPS],
        ['mc:Ignorable', 'x14ac'],
        [
          'xmlns:mc',
          'http://schemas.openxmlformats.org/markup-compatibility/2006',
        ],
        ['xmlns', NS_MAIN],
      ),
    );
    expect(spelling).toMatchObject({
      prefix: '',
      strict: false,
      relationshipsPrefix: undefined,
    });
    // Every declaration is recorded, so markup may use any root alias.
    expect([...spelling.bindings]).toEqual([
      ['mc', 'http://schemas.openxmlformats.org/markup-compatibility/2006'],
      ['', NS_MAIN],
    ]);
    expect([...new Spelling('x', true, 'r').bindings]).toEqual([
      ['x', NS_MAIN_STRICT],
      ['r', NS_RELATIONSHIPS_STRICT],
    ]);
  });

  it('rejects a root outside SpreadsheetML', () => {
    const call = () =>
      Spelling.fromRoot(
        'w:document',
        attrs(
          [
            'xmlns:w',
            'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
          ],
          ['xmlns:r', NS_RELATIONSHIPS],
        ),
      );
    expect(call).toThrow(SpreadsheetError);
    expect(call).toThrow('<w:document> is not in the SpreadsheetML namespace');
    expect(() => Spelling.fromRoot('worksheet', [])).toThrow(SpreadsheetError);
  });
});

describe('Spelling names', () => {
  it('is the default namespace with an r prefix by default', () => {
    expect(Spelling.DEFAULT).toEqual(new Spelling('', false, 'r'));
  });

  it('qualifies and recognises names in the default namespace', () => {
    const spelling = Spelling.DEFAULT;
    expect(spelling.qualify('row')).toBe('row');
    expect(spelling.local('row')).toBe('row');
    expect(spelling.local('x14:row')).toBeUndefined();
    expect(spelling.is('row', 'row')).toBe(true);
    expect(spelling.is('row', 'c')).toBe(false);
    expect(spelling.is('x:row', 'row')).toBe(false);
  });

  it('qualifies and recognises prefixed names', () => {
    const spelling = new Spelling('x', false, 'r');
    expect(spelling.qualify('row')).toBe('x:row');
    expect(spelling.local('x:row')).toBe('row');
    expect(spelling.local('row')).toBeUndefined();
    expect(spelling.local('y:row')).toBeUndefined();
    expect(spelling.local('xx:row')).toBeUndefined();
    expect(spelling.is('x:row', 'row')).toBe(true);
    expect(spelling.is('x:c', 'row')).toBe(false);
  });
});

describe('a name an element declares its own prefix for', () => {
  const spelling = new Spelling('x', false, 'r');
  const bindings = new Map([['x', NS_MAIN]]);

  it('reads as the SpreadsheetML name it is', () => {
    expect(
      spelling.localBound('q:picture', bindings, [
        { name: 'xmlns:q', value: NS_MAIN },
      ]),
    ).toBe('picture');
    // An unprefixed one, where the default namespace is bound here.
    expect(
      spelling.localBound('picture', bindings, [
        { name: 'xmlns', value: NS_MAIN },
      ]),
    ).toBe('picture');
  });

  it('reads as nothing when the prefix leads somewhere else', () => {
    expect(
      spelling.localBound('q:picture', bindings, [
        { name: 'xmlns:q', value: 'urn:other' },
      ]),
    ).toBeUndefined();
    expect(spelling.localBound('q:picture', bindings, [])).toBeUndefined();
  });
});

describe('names in scope', () => {
  it('applies namespace declarations to the bindings', () => {
    const root = Spelling.DEFAULT.bindings;
    expect(bind(root, attrs(['min', '1']))).toBe(root);
    const next = bind(root, attrs(['xmlns', 'urn:x'], ['xmlns:y', 'urn:y']));
    expect(next.get('')).toBe('urn:x');
    expect(next.get('y')).toBe('urn:y');
    expect(next.get('r')).toBe(NS_RELATIONSHIPS);
    expect(root.get('')).toBe(NS_MAIN);
  });

  it('recognises an element by the namespace its prefix is bound to', () => {
    const spelling = Spelling.DEFAULT;
    const root = spelling.bindings;
    expect(spelling.isBound('col', 'col', root, [])).toBe(true);
    expect(spelling.isBound('row', 'col', root, [])).toBe(false);
    expect(
      spelling.isBound('col', 'col', root, attrs(['xmlns', 'urn:foreign'])),
    ).toBe(false);
    expect(spelling.isBound('x:col', 'col', root, [])).toBe(false);
    expect(
      spelling.isBound('x:col', 'col', root, attrs(['xmlns:x', NS_MAIN])),
    ).toBe(true);
    const strict = new Spelling('', true, 'r');
    expect(strict.isBound('col', 'col', strict.bindings, [])).toBe(true);
    expect(
      strict.isBound('col', 'col', strict.bindings, attrs(['xmlns', NS_MAIN])),
    ).toBe(false);
  });

  it('reads an unprefixed name in a strict part written with a prefix', () => {
    // The root uses `x:`, and the default is bound to the strict
    // namespace: an unprefixed child is still SpreadsheetML.
    const ns = Spelling.fromRoot(
      'x:worksheet',
      attrs(['xmlns:x', NS_MAIN_STRICT], ['xmlns', NS_MAIN_STRICT]),
    );
    expect(ns.prefix).toBe('x');
    expect(ns.local('c')).toBe('c');
  });
});
