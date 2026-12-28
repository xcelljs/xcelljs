import { describe, expect, it } from 'vitest';

import { NS_MAIN, Spelling } from './namespace';
import {
  readAttributes,
  readHeaderFooterTexts,
  writeAttributes,
  writeHeaderFooter,
} from './print';

const ns = Spelling.DEFAULT;
const x = new Spelling('x', false, 'r');
const changes = (...entries: [string, string | undefined][]) =>
  new Map(entries);

describe('attribute-only print elements', () => {
  it('reads attributes', () => {
    expect(readAttributes(undefined).size).toBe(0);
    expect([...readAttributes('<pageSetup scale="80" r:id="rId1"/>')]).toEqual([
      ['scale', '80'],
      ['r:id', 'rId1'],
    ]);
  });

  it('creates elements with defaults under the changes', () => {
    expect(
      writeAttributes(
        undefined,
        x,
        'pageMargins',
        changes(['left', '1']),
        changes(['left', '0.7'], ['right', '0.7']),
      ),
    ).toBe('<x:pageMargins left="1" right="0.7"/>');
    expect(
      writeAttributes(undefined, ns, 'printOptions', changes(['a', undefined])),
    ).toBe('');
  });

  it('edits in place, keeping unmodelled attributes and children', () => {
    expect(
      writeAttributes(
        '<pageSetup paperSize="9" orientation="portrait" r:id="rId1"/>',
        ns,
        'pageSetup',
        changes(['orientation', 'landscape'], ['paperSize', undefined]),
      ),
    ).toBe('<pageSetup orientation="landscape" r:id="rId1"/>');
    expect(
      writeAttributes(
        '<printOptions gridLines="1"/>',
        ns,
        'printOptions',
        changes(['gridLines', undefined]),
      ),
    ).toBe(''); // nothing left
    expect(
      writeAttributes(
        '<printOptions gridLines="1"><z:x/></printOptions>',
        ns,
        'printOptions',
        changes(['gridLines', undefined]),
      ),
    ).toBe('<printOptions><z:x/></printOptions>');
  });
});

describe('headers and footers', () => {
  it('reads the first text of each kind, by namespace', () => {
    expect(readHeaderFooterTexts(undefined, ns).size).toBe(0);
    const texts = readHeaderFooterTexts(
      '<headerFooter xmlns:z="urn:z"><z:oddHeader>no</z:oddHeader><oddHeader>&amp;CTitle</oddHeader><oddHeader>again</oddHeader><firstFooter/></headerFooter>',
      ns,
    );
    expect([...texts]).toEqual([
      ['oddHeader', '&CTitle'],
      ['firstFooter', ''],
    ]);
  });

  it('writes texts in schema order and keeps other children', () => {
    expect(
      writeHeaderFooter(
        undefined,
        x,
        changes(['differentFirst', '1']),
        new Map([
          ['firstHeader', 'F'],
          ['oddFooter', 'P & Q'],
        ]),
      ),
    ).toBe(
      '<x:headerFooter differentFirst="1"><x:oddFooter>P &amp; Q</x:oddFooter><x:firstHeader>F</x:firstHeader></x:headerFooter>',
    );
    expect(writeHeaderFooter(undefined, ns, new Map(), new Map())).toBe('');
    const untouched = '<headerFooter ><oddHeader>H</oddHeader></headerFooter>';
    expect(writeHeaderFooter(untouched, ns, new Map(), new Map())).toBe(
      untouched,
    );
    expect(
      writeHeaderFooter(
        '<headerFooter alignWithMargins="0" xmlns:z="urn:z"><evenHeader>E</evenHeader><oddHeader>O</oddHeader><z:x/></headerFooter>',
        ns,
        new Map(),
        new Map([['evenHeader', undefined]]),
      ),
    ).toBe(
      '<headerFooter alignWithMargins="0" xmlns:z="urn:z"><oddHeader>O</oddHeader><z:x/></headerFooter>',
    );
  });

  it('writes with the bindings in effect and drops an empty element', () => {
    const hidden = `<headerFooter xmlns="urn:other" xmlns:s="${NS_MAIN}"/>`;
    expect(
      writeHeaderFooter(hidden, ns, new Map(), new Map([['oddHeader', 'H']])),
    ).toBe(
      `<headerFooter xmlns="urn:other" xmlns:s="${NS_MAIN}"><s:oddHeader>H</s:oddHeader></headerFooter>`,
    );
    expect(
      writeHeaderFooter(
        '<headerFooter scaleWithDoc="0"><oddHeader>H</oddHeader></headerFooter>',
        ns,
        changes(['scaleWithDoc', undefined]),
        new Map([['oddHeader', undefined]]),
      ),
    ).toBe('');
    expect(
      writeHeaderFooter(
        '<headerFooter><oddHeader>H</oddHeader></headerFooter>',
        ns,
        changes(['differentFirst', '1']),
        new Map([['oddHeader', undefined]]),
      ),
    ).toBe('<headerFooter differentFirst="1"/>');
  });
});
