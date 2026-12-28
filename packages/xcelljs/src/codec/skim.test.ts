import { describe, expect, it } from 'vitest';

import { cpuMillis } from '../testing/cpu';
import { NS_MAIN } from './namespace';
import { type RowScan, scanRows, skimSheet } from './skim';

async function* split(text: string, size: number): AsyncGenerator<string> {
  for (let i = 0; i < text.length; i += size) yield text.slice(i, i + size);
}

const root = `<worksheet xmlns="${NS_MAIN}">`;

describe('skimSheet', () => {
  it('drops the rows and keeps everything else, at any chunk size', async () => {
    const rows =
      '<row r="1"><c r="A1" t="inlineStr"><is><t><![CDATA[</sheetData> ]]></t></is></c></row>' +
      '<!-- </sheetData> --><row r="2"><c r="A2"><v>2</v></c></row>';
    const text = `${root}<sheetViews/><sheetData>${rows}</sheetData ><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>`;
    const expected = `${root}<sheetViews/><sheetData/><mergeCells count="1"><mergeCell ref="A1:B2"/></mergeCells></worksheet>`;
    for (const size of [1, 2, 3, 7, 16, 1000])
      expect(await skimSheet(split(text, size))).toBe(expected);
  });

  it('finds <sheetData> by namespace and handles a self-closing one', async () => {
    const prefixed = `<x:worksheet xmlns:x="${NS_MAIN}" xmlns:z="urn:z"><z:sheetData/><x:sheetData><x:row r="1"/></x:sheetData><x:sheetDataX/></x:worksheet>`;
    expect(await skimSheet(split(prefixed, 5))).toBe(
      `<x:worksheet xmlns:x="${NS_MAIN}" xmlns:z="urn:z"><z:sheetData/><x:sheetData/><x:sheetDataX/></x:worksheet>`,
    );
    const empty = `${root}<sheetData/><hyperlinks/></worksheet>`;
    expect(await skimSheet(split(empty, 4))).toBe(empty);
    const none = `${root}<dimension ref="A1"/></worksheet>`;
    expect(await skimSheet(split(none, 4))).toBe(none);
  });

  it('steps over processing instructions and nested elements of the same name', async () => {
    const text =
      `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData>` +
      '<?meta end="</x:sheetData>"?><x:row r="1"/>' +
      '<z:ext xmlns:z="urn:z" xmlns:x="urn:other"><x:sheetData><x:row/></x:sheetData></z:ext>' +
      '</x:sheetData><x:mergeCells count="1"><x:mergeCell ref="A1:B1"/></x:mergeCells></x:worksheet>';
    for (const size of [1, 5, 64])
      expect(await skimSheet(split(text, size))).toBe(
        `<x:worksheet xmlns:x="${NS_MAIN}"><x:sheetData/><x:mergeCells count="1"><x:mergeCell ref="A1:B1"/></x:mergeCells></x:worksheet>`,
      );
  });

  it('looks once at comments and at a tag that goes on and on', async () => {
    const after = '<hyperlinks/></worksheet>';
    const began = cpuMillis();
    for (const rows of [
      '<!---->'.repeat(400_000),
      '<?a?>'.repeat(400_000),
      `<x><sheetData a="${'>'.repeat(1 << 23)}"/></x>`,
    ])
      expect(
        await skimSheet(
          split(`${root}<sheetData>${rows}</sheetData>${after}`, 1 << 12),
        ),
      ).toBe(`${root}<sheetData/>${after}`);
    expect(cpuMillis() - began).toBeLessThan(6000);
  });

  it('finds the rows after a long comment', async () => {
    const before = root.replace('>', `><!--${'>'.repeat(5000)}-->`);
    const text = `${before}<sheetData><row/></sheetData></worksheet>`;
    async function* two() {
      yield text.slice(0, 4900);
      yield text.slice(4900);
    }
    expect(await skimSheet(two())).toBe(`${before}<sheetData/></worksheet>`);
  });

  it('comes back to a long tag the text ended in', async () => {
    // Held back until it is twice as long, and then there is no more.
    const long = `<x><sheetData a="${' '.repeat(5000)}`;
    const text = `${root}<sheetData>${long}"/></x></sheetData></worksheet>`;
    const cut = text.indexOf(long) + long.length;
    async function* two() {
      yield text.slice(0, cut);
      yield text.slice(cut);
    }
    expect(await skimSheet(two())).toBe(`${root}<sheetData/></worksheet>`);
  });

  it('reports malformed markup before the rows', async () => {
    await expect(skimSheet(split('<worksheet><a></b>', 3))).rejects.toThrow();
  });
});

describe('scanRows', () => {
  const rows = { mode: 'rows', depth: 1 } as const;
  const wait = (rest: string, mode: RowScan['mode'] = 'rows', depth = 1) => ({
    done: false,
    state: { mode, depth },
    rest,
  });

  it('waits for tokens split across chunks', () => {
    // The last close.length characters may start the end tag.
    expect(scanRows('<row/></sheet', rows, 'sheetData')).toEqual(
      wait('ow/></sheet'),
    );
    expect(scanRows('</sheetData  ', rows, 'sheetData')).toEqual(
      wait('</sheetData  '),
    );
    expect(scanRows('<sheetData a="x>', rows, 'sheetData')).toEqual(
      wait('<sheetData a="x>'),
    );
    expect(scanRows('<sheetData', rows, 'sheetData')).toEqual(
      wait('<sheetData'),
    );
    expect(scanRows('x]]', { mode: 'cdata', depth: 1 }, 'sheetData')).toEqual(
      wait(']]', 'cdata'),
    );
    expect(scanRows('-', { mode: 'comment', depth: 1 }, 'sheetData')).toEqual(
      wait('-', 'comment'),
    );
    expect(scanRows('?', { mode: 'pi', depth: 2 }, 'sheetData')).toEqual(
      wait('?', 'pi', 2),
    );
  });

  it('tells other names apart and counts nested elements', () => {
    expect(
      scanRows('</sheetDataX><sheetDataX></sheetData>t', rows, 'sheetData'),
    ).toEqual({ done: true, state: { mode: 'rows', depth: 0 }, rest: 't' });
    expect(
      scanRows(
        '<sheetData a=">"><sheetData/></sheetData ></sheetData>t',
        rows,
        'sheetData',
      ),
    ).toEqual({ done: true, state: { mode: 'rows', depth: 0 }, rest: 't' });
  });
});
