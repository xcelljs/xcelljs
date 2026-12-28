import { describe, expect, it } from 'vitest';

import { SpreadsheetError, XmlError } from '../util/errors';
import { markup, outline } from './outline';

const DOC =
  '<?xml version="1.0"?>\n<root a="1"><one><deep><deeper/></deep></one><two b="2"/>text</root>';

describe('outline', () => {
  it('records the root and its children down to the given depth', () => {
    const root = outline(DOC, 1);
    expect(root.name).toBe('root');
    expect(root.attributes).toEqual([{ name: 'a', value: '1' }]);
    expect(markup(DOC, root)).toBe(DOC.slice(DOC.indexOf('<root')));
    expect(root.children.map((c) => c.name)).toEqual(['one', 'two']);
    const [one, two] = root.children;
    expect(markup(DOC, one!)).toBe('<one><deep><deeper/></deep></one>');
    expect(one!.children).toEqual([]);
    expect(two!.attributes).toEqual([{ name: 'b', value: '2' }]);
  });

  it('gives self-closing nodes the same open and close span', () => {
    const two = outline(DOC, 1).children[1]!;
    expect(two.close).toBe(two.open);
    expect(markup(DOC, two)).toBe('<two b="2"/>');
    expect(DOC.slice(two.open.start, two.open.end)).toBe('<two b="2"/>');
  });

  it('records start and end tags separately for other nodes', () => {
    const one = outline(DOC, 1).children[0]!;
    expect(one.close).not.toBe(one.open);
    expect(DOC.slice(one.open.start, one.open.end)).toBe('<one>');
    expect(DOC.slice(one.close.start, one.close.end)).toBe('</one>');
  });

  it('stops at depth 0 with just the root', () => {
    const root = outline(DOC, 0);
    expect(root.children).toEqual([]);
    expect(markup(DOC, root).endsWith('</root>')).toBe(true);
  });

  it('goes deeper when asked', () => {
    const deep = outline(DOC, 2).children[0]!.children;
    expect(deep.map((c) => c.name)).toEqual(['deep']);
    expect(deep[0]!.children).toEqual([]);
    expect(markup(DOC, deep[0]!)).toBe('<deep><deeper/></deep>');
    const deeper = outline(DOC, 3).children[0]!.children[0]!.children[0]!;
    expect(deeper.name).toBe('deeper');
    expect(deeper.children).toEqual([]);
  });

  it('resumes recording after a skipped subtree', () => {
    const doc = '<r><a><x/><y><z/></y></a><b/><c><w/></c></r>';
    const root = outline(doc, 1);
    expect(root.children.map((c) => markup(doc, c))).toEqual([
      '<a><x/><y><z/></y></a>',
      '<b/>',
      '<c><w/></c>',
    ]);
  });

  it('handles a self-closing root', () => {
    const root = outline('<only x="1"/>', 2);
    expect(root.name).toBe('only');
    expect(root.close).toBe(root.open);
    expect(root.children).toEqual([]);
  });

  it('still checks skipped content for well-formedness', () => {
    expect(() => outline('<r><a><b></c></a></r>', 0)).toThrow(XmlError);
    expect(() => outline('<r><a><b x="1></b></a></r>', 1)).toThrow(XmlError);
  });

  it('rejects documents without a recorded root', () => {
    expect(() => outline('', 1)).toThrow(XmlError);
    expect(() => outline('<r/>', -1)).toThrow(SpreadsheetError);
    expect(() => outline('<r/>', -1)).toThrow('empty document');
  });
});
