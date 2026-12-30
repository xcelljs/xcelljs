import type { StyleInput } from './input';

import { describe, expect, it, vi } from 'vitest';

import { StylesPart } from '../codec/styles';
import { MAX_REMEMBERED, changeKey, changeStyle } from './style-change';
import { Workbook } from './workbook';

/** A styles part, and how often it was asked to look a style up. */
function part() {
  const styles = StylesPart.create();
  const intern = vi.spyOn(styles, 'intern');
  return {
    styles,
    worked: () => intern.mock.calls.length,
    set: (input: unknown, base = 0) =>
      styles.resolve(changeStyle(styles, base, input as StyleInput)),
  };
}

describe('changeKey', () => {
  it('tells apart what a style input can say', () => {
    const said = [
      {},
      { font: {} },
      { font: { bold: undefined } },
      { font: { bold: true } },
      { font: { bold: false } },
      { font: { bold: 'true' } },
      { font: { bold: 't' } },
      { font: { size: 1 } },
      { font: { size: '1' } },
      { font: { name: 'a', scheme: 'b' } },
      { font: { name: 'a6:schemes1:b' } },
      { fill: { stops: [] } },
      { fill: { stops: {} } },
      { fill: { stops: [{ position: 0 }] } },
      { fill: { stops: [{ position: 0 }, {}] } },
    ].map((input) => changeKey(input));
    expect(said).not.toContain(undefined);
    expect(new Set(said).size).toBe(said.length);
  });

  it('vouches for nothing it cannot read whole', () => {
    const loop: Record<string, unknown> = {};
    loop.font = loop;
    class Bold {
      get bold() {
        return true;
      }
    }
    const hidden = Object.defineProperty({}, 'bold', { value: true });
    for (const input of [null, 1n, loop, new Bold(), hidden, { font: null }])
      expect(changeKey(input)).toBeUndefined();
    expect(changeKey({ fill: { stops: [null] } })).toBeUndefined();
  });
});

describe('changeStyle', () => {
  it('knows a new object for one it has seen without spelling it out', () => {
    const { styles, set, worked } = part();
    const parts = [
      { font: { bold: true } },
      { numberFormat: '0.0' },
      { alignment: { horizontal: 'center' } },
    ];
    const first = parts.map((input) => set(input));
    const { texts } = styles.changes;
    const lookUp = vi.spyOn(texts, 'get');
    // One after another, as a loop over cells sets them.
    for (let i = 0; i < 3; i++)
      expect(parts.map((input) => set(structuredClone(input)))).toEqual(first);
    expect(lookUp).not.toHaveBeenCalled();
    // Past the ones looked up last, it is found by what it says.
    for (let i = 0; i < 20; i++) set({ numberFormat: `0"${i}"` });
    const before = worked();
    lookUp.mockClear();
    expect(set({ font: { bold: true } })).toEqual(first[0]);
    expect(lookUp).toHaveBeenCalledTimes(1);
    expect(worked()).toBe(before);
  });

  it('works a change out once, for one object and for ones like it', () => {
    const { set, worked } = part();
    const bold = { font: { bold: true } };
    const first = set(bold);
    expect(set(bold)).toEqual(first);
    expect(set({ font: { bold: true } })).toEqual(first);
    expect(worked()).toBe(1);
    expect(first.font.bold).toBe(true);
  });

  it('remembers each format a change was made to', () => {
    const { styles, set, worked } = part();
    const bold = { font: { bold: true } };
    const italic = changeStyle(styles, 0, { font: { italic: true } });
    for (let i = 0; i < 2; i++) {
      expect(set(bold).font.italic).toBeUndefined();
      expect(set(bold, italic).font).toMatchObject({
        bold: true,
        italic: true,
      });
    }
    expect(worked()).toBe(3);
  });

  it('sees that an object has changed since', () => {
    const { set } = part();
    const input: Record<string, unknown> = { font: { bold: true } };
    set(input);
    input.font = { italic: true };
    expect(set(input).font.bold).toBeUndefined();
    input.font = undefined;
    expect(set(input).font).toEqual(set({}).font);
    input.font = { italic: true, bold: undefined };
    expect(set(input).font).toMatchObject({ italic: true });
    delete input.font;
    input.numberFormat = '0.00';
    expect(set(input).numberFormat).toBe('0.00');
  });

  it('sees a change inside a gradient', () => {
    const { set, worked } = part();
    const stop = (position: number) => ({
      position,
      color: { rgb: 'FF0000FF' },
    });
    const fill = { type: 'gradient', stops: [stop(0), stop(1)] };
    const input: { fill: unknown } = { fill };
    const first = set(input);
    expect(set(input)).toEqual(first);
    expect(worked()).toBe(1);
    fill.stops[1] = stop(0.5);
    expect(set(input).fill).toMatchObject({ stops: [{}, { position: 0.5 }] });
    fill.stops.push(stop(1));
    expect(set(input).fill).toMatchObject({ stops: { length: 3 } });
    fill.stops = {} as never;
    expect(() => set(input)).toThrow(/array of stops/);
    input.fill = [];
    expect(() => set(input)).toThrow(/fill\.type/);
  });

  it('tells a list from an object with the same entries', () => {
    const { set } = part();
    const stops = [0, 1].map((position) => ({
      position,
      color: { rgb: 'FF0000FF' },
    }));
    const fill: { type: string; stops: unknown } = { type: 'gradient', stops };
    const input = { fill };
    const first = set(input);
    fill.stops = { ...stops };
    expect(() => set(input)).toThrow(/array of stops/);
    fill.stops = stops;
    expect(set(input)).toEqual(first);
  });

  it('takes a property named __proto__ for no more than that', () => {
    const edge = '{"style":"thin","color":{"rgb":"FF000000"}}';
    for (const text of [
      '{"__proto__":{"font":{"bold":true}}}',
      '{"font":{"__proto__":{"bold":"not checked"}}}',
      `{"border":{"__proto__":{"top":${edge}}}}`,
    ]) {
      const { set } = part();
      const style = set(JSON.parse(text));
      expect(style.font.bold, text).toBeUndefined();
      expect(style.border.top, text).toEqual({});
    }
  });

  it('keeps no answer for what turns out unreadable on the second look', () => {
    const { set, worked } = part();
    // Plain when it is vouched for, and not when it is copied.
    const turning = (font: object) => {
      let looks = 0;
      return {
        font,
        get other() {
          return looks++ === 0 ? 1 : null;
        },
      };
    };
    expect(set(turning({ bold: true })).font.bold).toBe(true);
    expect(set(turning({ italic: true })).font.bold).toBeUndefined();
    expect(worked()).toBe(2);
  });

  it('keeps no answer for what it refused', () => {
    const { set } = part();
    const input: Record<string, unknown> = { font: { bold: true } };
    set(input);
    for (const bold of ['true', 1, null]) {
      input.font = { bold };
      for (let i = 0; i < 2; i++)
        expect(() => set(input)).toThrow(/font\.bold/);
    }
  });

  it('goes by what a getter said when it was asked', () => {
    const answers = new Set<unknown>();
    // How often it is read is not to matter, so it turns at several paces.
    for (const pace of [1, 2, 3, 4, 5, 7]) {
      const { set } = part();
      let looks = 0;
      const input = {
        font: {
          get bold() {
            return Math.floor(looks++ / pace) % 2 === 0;
          },
        },
      };
      for (let i = 0; i < 12; i++) {
        answers.add(set(input).font.bold);
        // What was kept under "bold" is bold, whichever reading it came from.
        expect(set({ font: { bold: true } }).font.bold).toBe(true);
        expect(set({ font: { bold: false } }).font.bold).toBe(false);
      }
    }
    expect(answers).toEqual(new Set([true, false]));
  });

  it('works out every time what it cannot vouch for', () => {
    const { set, worked } = part();
    class Style {
      get font() {
        return { bold: true };
      }
    }
    const input = new Style();
    expect(set(input).font.bold).toBe(true);
    expect(set(input).font.bold).toBe(true);
    expect(worked()).toBe(2);
    expect(set('no style').font).toEqual(set({}).font);
  });

  it('starts over rather than growing without end', () => {
    const { styles, set } = part();
    for (let i = 0; i <= MAX_REMEMBERED; i++) set({ numberFormat: `0"${i}"` });
    expect(styles.changes.texts.size).toBe(1);
    expect(set({ numberFormat: '0"0"' }).numberFormat).toBe('0"0"');
  });

  it('starts over for one object given to many formats, too', () => {
    const { styles } = part();
    const bold = { font: { bold: true } };
    const bases = Array.from({ length: MAX_REMEMBERED + 1 }, (_, i) =>
      changeStyle(styles, 0, { numberFormat: `0"${i}"` }),
    );
    for (const base of bases) changeStyle(styles, base, bold);
    expect(styles.changes.inputs.get(bold)!.formats.size).toBe(1);
    expect(styles.resolve(changeStyle(styles, bases[0]!, bold))).toMatchObject({
      numberFormat: '0"0"',
      font: { bold: true },
    });
  });

  it('forgets when the default font changes under it', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('S');
    const bold = { font: { bold: true } };
    ws.cell('A1').style = bold;
    wb.defaultFont = { name: 'Arial' };
    ws.cell('A2').style = bold;
    ws.cell('A3').style = { font: { bold: true } };
    expect(ws.cell('A1').style.font.name).toBe('Calibri');
    expect(ws.cell('A2').style.font.name).toBe('Arial');
    expect(ws.cell('A3').style.font.name).toBe('Arial');
  });
});
