import { describe, expect, it } from 'vitest';

import {
  NS_MAIN,
  NS_MAIN_STRICT,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
  Spelling,
} from './namespace';
import { Scope } from './scope';

const xmlns = (name: string, value: string) => ({ name, value });

describe('Scope', () => {
  it('tells revision ids by namespace, not prefix', () => {
    const revision = 'http://schemas.microsoft.com/office/spreadsheetml';
    const scope = Scope.of(Spelling.DEFAULT).enter([
      xmlns('xmlns:xr', `${revision}/2014/revision`),
      xmlns('xmlns:q', `${revision}/2016/revision3`),
      xmlns('xmlns:c', 'urn:custom'),
      xmlns('xmlns:z', `${revision}/2014/revisionist`),
    ]);
    const attribute = (name: string) => ({ name, value: '{1}' });
    expect(
      scope.revisionIds([
        attribute('xr:uid'),
        attribute('q:uid'),
        attribute('c:uid'),
        attribute('z:uid'),
        attribute('u:uid'),
        attribute('uid'),
        attribute('xr:id'),
      ]),
    ).toEqual(['xr:uid', 'q:uid']);
  });

  it('starts from the part root’s bindings', () => {
    const scope = Scope.of(Spelling.DEFAULT);
    expect(scope.local('pane')).toBe('pane');
    expect(scope.local('z:pane')).toBeUndefined();
    expect(
      scope.relationshipAttribute([{ name: 'r:id', value: 'rId1' }], 'id'),
    ).toBe('rId1');
    const prefixed = Scope.of(new Spelling('x', false, undefined));
    expect(prefixed.local('x:pane')).toBe('pane');
    expect(prefixed.local('pane')).toBeUndefined(); // no default namespace
    expect(
      prefixed.relationshipAttribute([{ name: 'r:id', value: 'rId1' }], 'id'),
    ).toBeUndefined();
  });

  it('follows declarations, including the default namespace', () => {
    const scope = Scope.of(Spelling.DEFAULT);
    expect(scope.enter([{ name: 'ref', value: 'A1' }])).toBe(scope); // nothing declared
    const inner = scope.enter([
      xmlns('xmlns', 'urn:other'),
      xmlns('xmlns:s', NS_MAIN),
      xmlns('xmlns:rel', NS_RELATIONSHIPS),
    ]);
    expect(inner.local('pane')).toBeUndefined();
    expect(inner.local('s:pane')).toBe('pane');
    expect(
      inner.relationshipAttribute(
        [
          { name: 'id', value: 'plain' },
          { name: 'z:id', value: 'other' },
          { name: 'rel:target', value: 'not id' },
          { name: 'rel:id', value: 'rId7' },
        ],
        'id',
      ),
    ).toBe('rId7');
  });

  it('reads every alias the part root declares', () => {
    const root = Spelling.fromRoot('worksheet', [
      xmlns('xmlns', NS_MAIN),
      xmlns('xmlns:s', NS_MAIN),
      xmlns('xmlns:r', NS_RELATIONSHIPS),
      xmlns('xmlns:h', NS_RELATIONSHIPS),
    ]);
    const scope = Scope.of(root);
    expect(scope.local('s:pane')).toBe('pane');
    expect(
      scope.relationshipAttribute([{ name: 'h:id', value: 'rId2' }], 'id'),
    ).toBe('rId2');
  });

  it('writes new elements with the bindings in effect', () => {
    const scope = Scope.of(Spelling.DEFAULT);
    expect(scope.element('pane')).toMatchObject({ open: 'pane', name: 'pane' });
    expect(
      scope.relationshipAttributeMarkup(
        scope.element('hyperlink'),
        'id',
        'rId1',
      ),
    ).toBe(' r:id="rId1"');
    // The part's prefix is preferred; another alias of SpreadsheetML serves
    // when it is hidden.
    const aliased = Scope.of(new Spelling('x', false, 'r')).enter([
      xmlns('xmlns:s', NS_MAIN),
      xmlns('xmlns:x', 'urn:other'),
      xmlns('xmlns:r', 'urn:other'),
      xmlns('xmlns:rel', NS_RELATIONSHIPS),
    ]);
    expect(aliased.element('pane').open).toBe('s:pane');
    expect(
      aliased.relationshipAttributeMarkup(
        aliased.element('hyperlink'),
        'id',
        'rId1',
      ),
    ).toBe(' rel:id="rId1"');
    // Nothing in effect: the element declares the namespace itself.
    const hidden = Scope.of(Spelling.DEFAULT).enter([
      xmlns('xmlns', 'urn:other'),
      xmlns('xmlns:r', 'urn:other'),
    ]);
    const pane = hidden.element('pane');
    expect(pane.open).toBe(`pane xmlns="${NS_MAIN}"`);
    expect(pane.name).toBe('pane');
    expect(pane.inner.element('selection').open).toBe('selection');
    expect(
      hidden.relationshipAttributeMarkup(
        hidden.element('hyperlink'),
        'id',
        'rId1',
      ),
    ).toBe(` xmlns:r="${NS_RELATIONSHIPS}" r:id="rId1"`);
    // A default namespace never names an attribute.
    const defaultRels = Scope.of(new Spelling('x', true, undefined)).enter([
      xmlns('xmlns', NS_RELATIONSHIPS_STRICT),
    ]);
    expect(
      defaultRels.relationshipAttributeMarkup(
        defaultRels.element('hyperlink'),
        'id',
        'a',
      ),
    ).toBe(` xmlns:r="${NS_RELATIONSHIPS_STRICT}" r:id="a"`);
    expect(
      Scope.of(new Spelling('x', true, undefined))
        .enter([xmlns('xmlns:x', 'urn:other')])
        .element('pane').open,
    ).toBe(`pane xmlns="${NS_MAIN_STRICT}"`);
  });

  it('never declares the relationships prefix over the element’s own', () => {
    // SpreadsheetML under `r:` and no relationships prefix in the part.
    const scope = Scope.of(new Spelling('r', false, undefined));
    const link = scope.element('hyperlink');
    expect(link.open).toBe('r:hyperlink');
    expect(scope.relationshipAttributeMarkup(link, 'id', 'rId1')).toBe(
      ` xmlns:r1="${NS_RELATIONSHIPS}" r1:id="rId1"`,
    );
    // An element written under the default namespace keeps `r`.
    const plain = Scope.of(new Spelling('', false, undefined));
    expect(
      plain.relationshipAttributeMarkup(plain.element('hyperlink'), 'id', 'a'),
    ).toBe(` xmlns:r="${NS_RELATIONSHIPS}" r:id="a"`);
  });

  it('writes only the part’s own conformance class', () => {
    // A Transitional part where Strict is the default inside an element.
    const scope = Scope.of(Spelling.DEFAULT).enter([
      xmlns('xmlns:s', NS_MAIN),
      xmlns('xmlns', NS_MAIN_STRICT),
      xmlns('xmlns:r', NS_RELATIONSHIPS_STRICT),
    ]);
    expect(scope.local('pane')).toBe('pane'); // read either way
    expect(scope.element('pane').open).toBe('s:pane');
    expect(
      scope.relationshipAttributeMarkup(scope.element('hyperlink'), 'id', 'a'),
    ).toBe(` xmlns:r="${NS_RELATIONSHIPS}" r:id="a"`);
    // With no Transitional binding left, the element declares it.
    const strictOnly = Scope.of(Spelling.DEFAULT).enter([
      xmlns('xmlns', NS_MAIN_STRICT),
    ]);
    expect(strictOnly.element('pane').open).toBe(`pane xmlns="${NS_MAIN}"`);
  });

  it('knows the Strict namespaces', () => {
    const strict = Scope.of(new Spelling('', true, 'r'));
    expect(strict.local('pane')).toBe('pane');
    expect(
      strict.relationshipAttribute([{ name: 'r:id', value: 'a' }], 'id'),
    ).toBe('a');
    const declared = Scope.of(Spelling.DEFAULT).enter([
      xmlns('xmlns:t', NS_MAIN_STRICT),
      xmlns('xmlns:u', NS_RELATIONSHIPS_STRICT),
    ]);
    expect(declared.local('t:sheetView')).toBe('sheetView');
    expect(
      declared.relationshipAttribute([{ name: 'u:id', value: 'b' }], 'id'),
    ).toBe('b');
  });
});
