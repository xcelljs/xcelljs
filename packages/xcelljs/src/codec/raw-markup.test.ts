import { describe, expect, it } from 'vitest';

import { checkRawMarkup } from './raw-markup';

describe('checkRawMarkup', () => {
  it('takes whole elements, one after another', () => {
    for (const markup of [
      '',
      '<extLst><ext uri="{A}">text</ext></extLst>',
      '<a/>\n<b c="1"></b><!-- said -->',
    ])
      expect(() => checkRawMarkup(markup)).not.toThrow();
  });

  it('refuses markup that reaches outside itself', () => {
    for (const markup of [
      '</markup><markup>',
      '</markup>',
      '<a>',
      '<a',
      '<!--',
      '<![CDATA[',
      '<a b="',
      '<!DOCTYPE a>',
      '&b;',
      'text',
      '<a/><![CDATA[text]]>',
      '<a/>\u0000',
    ])
      expect(() => checkRawMarkup(markup)).toThrow();
  });

  it('asks for every prefix to be bound where it goes', () => {
    const bindings = new Map([['x', 'urn:x']]);
    for (const markup of [
      '<x:a x:b="1" xml:space="preserve"/>',
      '<y:a xmlns:y="urn:y"><y:b/></y:a>',
    ])
      expect(() => checkRawMarkup(markup, bindings)).not.toThrow();
    for (const markup of [
      '<y:a/>',
      '<a y:b="1"/>',
      '<y:a xmlns:y="urn:y"/><y:a/>',
    ]) {
      expect(() => checkRawMarkup(markup, bindings)).toThrow(
        'no namespace is bound to "y"',
      );
      expect(() => checkRawMarkup(markup)).not.toThrow();
    }
  });
});
