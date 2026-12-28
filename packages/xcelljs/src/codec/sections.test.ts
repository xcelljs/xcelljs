import { describe, expect, it } from 'vitest';

import { insertionPoint, sectionEdit } from './sections';

const span = (start: number, end = start + 1) => ({ start, end });
const section = (
  local: string | undefined,
  start: number,
  end = start + 5,
) => ({
  local,
  open: span(start),
  end,
});

describe('insertionPoint', () => {
  const root = span(100, 112);

  it('goes before the first element the schema puts after it', () => {
    const sections = [
      section('sheetViews', 10),
      section('sheetData', 20),
      section('pageMargins', 40),
    ];
    expect(insertionPoint(sections, root, 'mergeCells')).toBe(40);
    expect(insertionPoint(sections, root, 'sheetPr')).toBe(10);
    expect(insertionPoint(sections, root, 'tableParts')).toBe(100);
  });

  it('treats a foreign element as the next SpreadsheetML element after it', () => {
    const sections = [
      section('sheetData', 20),
      section(undefined, 30), // mc:AlternateContent around controls
      section('tableParts', 40),
    ];
    expect(insertionPoint(sections, root, 'hyperlinks')).toBe(30);
    expect(insertionPoint(sections, root, 'extLst')).toBe(100);
    expect(insertionPoint([section(undefined, 30)], root, 'extLst')).toBe(30);
  });
});

describe('sectionEdit', () => {
  const text = '<w><a/><x:m count="1" k="v"/><z/></w>';
  const sections = [
    { local: 'sheetData', open: span(3, 7), end: 7 },
    { local: 'mergeCells', open: span(7, 29), end: 29 },
    { local: 'pageMargins', open: span(29, 33), end: 33 },
  ];
  const root = span(33, 37);

  it('rewrites an element from its original start tag', () => {
    const edit = sectionEdit(text, sections, root, 'mergeCells', (start) =>
      start ? `${start.open}<b/></${start.name}>` : 'new',
    );
    expect(edit).toEqual({
      start: 7,
      end: 29,
      text: '<x:m count="1" k="v"><b/></x:m>',
    });
  });

  it('removes, inserts, or leaves a missing element alone', () => {
    expect(sectionEdit(text, sections, root, 'mergeCells', () => '')).toEqual({
      start: 7,
      end: 29,
      text: '',
    });
    expect(
      sectionEdit(text, sections, root, 'hyperlinks', () => '<h/>'),
    ).toEqual({ start: 29, end: 29, text: '<h/>' });
    expect(sectionEdit(text, sections, root, 'hyperlinks', () => '')).toBe(
      undefined,
    );
  });
});
