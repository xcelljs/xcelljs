import { describe, expect, it } from 'vitest';

import { filterHasExtensions, shiftAutoFilter } from './filters';
import { NS_MAIN } from './namespace';

const bindings = new Map([['', NS_MAIN]]);
const insert = { axis: 'row', at: 2, count: 2 } as const;

describe('autofilters following row edits', () => {
  it('moves the filter, its sort state and conditions', () => {
    expect(
      shiftAutoFilter(
        '<autoFilter ref="A1:B5"><sortState ref="A2:B5"><sortCondition ref="A2:A5"/></sortState></autoFilter>',
        insert,
        bindings,
      ),
    ).toBe(
      '<autoFilter ref="A1:B7"><sortState ref="A4:B7"><sortCondition ref="A4:A7"/></sortState></autoFilter>',
    );
    // A sort state on its own (as in a table part) moves the same way.
    expect(shiftAutoFilter('<sortState ref="A3:B5"/>', insert, bindings)).toBe(
      '<sortState ref="A5:B7"/>',
    );
    expect(
      shiftAutoFilter(
        '<autoFilter ref="A2:B3"/>',
        { axis: 'row', at: 2, count: -2 },
        bindings,
      ),
    ).toBe('');
  });

  it('tells extensions apart from filter elements', () => {
    expect(
      filterHasExtensions(
        '<autoFilter ref="A1:B5"><filterColumn colId="0"/></autoFilter>',
        bindings,
      ),
    ).toBe(false);
    expect(
      filterHasExtensions(
        '<autoFilter ref="A1:B5"><extLst/></autoFilter>',
        bindings,
      ),
    ).toBe(true);
  });
});

describe('autofilters following column edits', () => {
  const cols = (at: number, count: number) =>
    ({ axis: 'col', at, count }) as const;
  const FILTER =
    '<autoFilter ref="B1:E5"><filterColumn colId="0"><filters><filter val="a"/></filters></filterColumn>' +
    '<filterColumn colId="2"><filters><filter val="c"/></filters></filterColumn><filterColumn colId="x"/></autoFilter>';
  const ids = (markup: string) =>
    [...markup.matchAll(/colId="([^"]*)"/g)].map((m) => m[1]);

  it('moves filter columns with their columns', () => {
    // Inserted inside: those right of it move along.
    expect(shiftAutoFilter(FILTER, cols(3, 2), bindings)).toContain(
      '<autoFilter ref="B1:G5"><filterColumn colId="0">',
    );
    expect(ids(shiftAutoFilter(FILTER, cols(3, 2), bindings))).toEqual([
      '0',
      '4',
      'x',
    ]);
    // Left of the filter: it moves whole, its columns numbered the same.
    expect(ids(shiftAutoFilter(FILTER, cols(1, 1), bindings))).toEqual([
      '0',
      '2',
      'x',
    ]);
    // A filtered column deleted: its filter goes, those right of it move.
    const deleted = shiftAutoFilter(FILTER, cols(2, -1), bindings);
    expect(deleted).toContain('<autoFilter ref="B1:D5">');
    expect(ids(deleted)).toEqual(['1', 'x']);
    expect(ids(shiftAutoFilter(FILTER, cols(4, -1), bindings))).toEqual([
      '0',
      'x',
    ]);
    // A filter whose range does not read keeps its columns as they are.
    expect(
      shiftAutoFilter(
        '<autoFilter><filterColumn colId="1"/></autoFilter>',
        cols(1, 1),
        bindings,
      ),
    ).toBe('<autoFilter><filterColumn colId="1"/></autoFilter>');
  });
});
