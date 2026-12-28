import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { attributeNames, editTag, opened, startTagEnd } from './tag';

describe('editTag', () => {
  it('finds attributes by their boundaries, not by searching values', () => {
    const tag = `<pageSetup z:note='text orientation="portrait"' orientation="landscape"/>`;
    expect(editTag(tag, [['orientation', undefined]])).toBe(
      `<pageSetup z:note='text orientation="portrait"'/>`,
    );
    expect(editTag(tag, [['orientation', 'portrait']])).toBe(
      `<pageSetup z:note='text orientation="portrait"' orientation="portrait"/>`,
    );
    expect(editTag('<a b="x count=&quot;1&quot;">', [['count', '2']])).toBe(
      '<a b="x count=&quot;1&quot;" count="2">',
    );
  });

  it('adds after the last attribute and keeps the tag’s spacing', () => {
    expect(editTag('<a />', [['b', '1']])).toBe('<a b="1" />');
    expect(editTag('<a x = "1"\n>', [['y', '<"']])).toBe(
      '<a x = "1" y="&lt;&quot;"\n>',
    );
    expect(
      editTag('<a x="1" y="2">', [
        ['x', undefined],
        ['z', undefined],
      ]),
    ).toBe('<a y="2">');
  });

  it('finds the end of a start tag past a > in a value', () => {
    const xml = '<v prompt="n > 0" k=\'>\'><f>1</f></v>';
    expect(xml.slice(0, startTagEnd(xml))).toBe('<v prompt="n > 0" k=\'>\'>');
    expect(startTagEnd('<v/>')).toBe(4);
  });

  it('names the attributes, and nothing in their values', () => {
    expect([...attributeNames(`<a b="c='1'" d = '2'/>`)]).toEqual(['b', 'd']);
  });

  it('opens a self-closing tag, however it is spaced', () => {
    expect(opened('<a b="1" \n/>')).toBe('<a b="1">');
    expect(opened('<a b="/">')).toBe('<a b="/">');
    const long = `<a${' '.repeat(200_000)}b="1"`;
    const began = cpuMillis();
    expect(opened(`${long}/>`)).toBe(`${long}>`);
    expect(cpuMillis() - began).toBeLessThan(1000);
  });
});
