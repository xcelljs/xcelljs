import { describe, expect, it } from 'vitest';

import {
  attributeList,
  editStartTag,
  element,
  firstChild,
  insertChildren,
  rootOf,
  textOf,
} from './fragment';
import { NS_MAIN, Spelling } from './namespace';
import { outline } from './outline';
import { Scope } from './scope';

const ns = Spelling.DEFAULT;

describe('fragment helpers', () => {
  it('writes elements and attribute lists', () => {
    const scope = Scope.of(new Spelling('x', false, 'r'));
    expect(element(scope, 'a', ' k="1"')).toBe('<x:a k="1"/>');
    expect(element(scope, 'a', '', () => 'text')).toBe('<x:a>text</x:a>');
    expect(
      attributeList([
        ['a', '1'],
        ['b', undefined],
        ['c', 'x"y'],
      ]),
    ).toBe(' a="1" c="x&quot;y"');
  });

  it('sets and removes start-tag attributes, keeping the rest', () => {
    expect(
      editStartTag('<a x="1" y=\'2\' z:k="v">', [
        ['y', undefined],
        ['x', '3'],
        ['w', '4'],
        ['z:k', undefined],
        ['absent', undefined],
      ]),
    ).toBe('<a x="3" w="4">');
    expect(editStartTag('<a/>', [['b', '1']])).toBe('<a b="1"/>');
  });

  it('inserts children and reads text', () => {
    expect(insertChildren('<a/>', outline('<a/>', 0), '<b/>')).toBe(
      '<a><b/></a>',
    );
    expect(insertChildren('<a><c/></a>', outline('<a><c/></a>', 0), '')).toBe(
      '<a><c/></a>',
    );
    const markup = `<a xmlns:s="${NS_MAIN}"><s:t>x &amp; <![CDATA[y]]></s:t><u/></a>`;
    const root = rootOf(markup, 1, ns);
    expect(textOf(markup, firstChild(root, 't')!.node)).toBe('x & y');
    expect(textOf(markup, firstChild(root, 'u')!.node)).toBe('');
    expect(textOf('<t>a<b>x</b>c</t>', outline('<t>a<b>x</b>c</t>', 0))).toBe(
      'ac',
    );
  });
});
