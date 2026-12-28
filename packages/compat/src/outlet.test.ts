import type { AddressInfo } from 'node:net';

import type { WritableLike } from './outlet';

import { createServer, get } from 'node:http';
import { Writable } from 'node:stream';
import { describe, expect, it } from 'vitest';

import { Outlet } from './outlet';
import { stream } from './stream';
import { Workbook } from './workbook';

const BYTES = Uint8Array.from({ length: 200_000 }, (_, i) => i % 251);

const made = (size = BYTES.length) => Promise.resolve(BYTES.subarray(0, size));

/** A Node stream keeping what it is given, as slow and as short as asked. */
function sink(finish: (done: (error?: Error) => void) => void = (d) => d()) {
  const chunks: Buffer[] = [];
  const out = new Writable({
    highWaterMark: 1,
    write(chunk: Buffer, _encoding, next) {
      chunks.push(chunk);
      setImmediate(next);
    },
    final: finish,
  });
  return { out, chunks };
}

describe('Outlet', () => {
  it('writes in pieces, and is done when the stream has finished', async () => {
    let finished = false;
    const { out, chunks } = sink((done) =>
      setTimeout(() => {
        finished = true;
        done();
      }, 5),
    );
    await new Outlet(out).all(made());
    expect(finished).toBe(true);
    expect(chunks.length).toBe(4);
    expect(new Uint8Array(Buffer.concat(chunks))).toEqual(BYTES);
    // As ExcelJS code does after `await workbook.xlsx.write(response)`.
    expect(() => out.end()).not.toThrow();
  });

  it('says why a stream failed, whenever it does', async () => {
    const failed = new Error('disk full');
    const writing = new Writable({ write: (_c, _e, next) => next(failed) });
    await expect(new Outlet(writing).all(made())).rejects.toBe(failed);
    const { out } = sink((done) => done(failed));
    await expect(new Outlet(out).all(made())).rejects.toBe(failed);
    const gone = sink().out;
    setTimeout(() => gone.destroy(failed), 1);
    gone.write = () => false; // never asks for more
    await expect(new Outlet(gone).all(made())).rejects.toBe(failed);
  });

  it('does not wait on a stream that closed without a word', async () => {
    const early = 'closed before everything was written';
    const before = sink().out;
    before.destroy();
    await expect(new Outlet(before).all(made())).rejects.toThrow(early);
    const between = sink().out;
    between.write = () => false;
    setTimeout(() => between.destroy(), 1);
    await expect(new Outlet(between).all(made())).rejects.toThrow(early);
    // After the end was given to it, and before that went out.
    const last = sink(() => undefined).out;
    last.end = () => last;
    setTimeout(() => last.destroy(), 20);
    await expect(new Outlet(last).all(made(0))).rejects.toThrow(early);
  });

  it('takes a close after the end as the finish, from one that says no more', async () => {
    const heard = new Map<string, () => void>();
    const plain: WritableLike = {
      write: () => true,
      end: () => setTimeout(() => heard.get('close')!(), 1),
      on: (event, handler) => heard.set(event, handler),
      once: () => undefined,
    };
    await new Outlet(plain).all(made());
  });
});

describe('a stand-in for a stream', () => {
  it('is done when `end` calls back, and fails when that says so', async () => {
    const failed = new Error('late');
    const saying = (error?: Error | null): WritableLike => ({
      write: () => true,
      end: (done) => void setTimeout(() => done!(error), 5),
    });
    await expect(new Outlet(saying(failed)).all(made())).rejects.toBe(failed);
    await new Outlet(saying(null)).all(made());
    const book = new Workbook();
    book.addWorksheet('S').addRow(['a']);
    for (const kind of ['xlsx', 'csv'] as const)
      await expect(book[kind].write(saying(failed))).rejects.toBe(failed);
  });

  it('is done when `end` returns, if it can say nothing', async () => {
    let ended = 0;
    // Full, with no way to say when it is not.
    const mute: WritableLike = { write: () => false, end: () => void ended++ };
    await new Outlet(mute).all(made());
    expect(ended).toBe(1);
  });

  it.each(['on', 'once'] as const)(
    'is waited on with only `%s`',
    async (by) => {
      const heard = new Map<string, () => void>();
      let written = 0;
      const out: WritableLike = {
        write: () => (written++, false),
        end: () => heard.get('finish')!(),
        [by]: (event: string, handler: () => void) => heard.set(event, handler),
      };
      let done = false;
      const all = new Outlet(out).all(made()).then(() => (done = true));
      for (let piece = 1; piece <= 4; piece++) {
        await new Promise((go) => setTimeout(go, 2));
        expect([written, done]).toEqual([piece, false]);
        heard.get('drain')!();
      }
      await all;
    },
  );

  it('is full only when it says `false`, as for `pipe`', async () => {
    const heard = new Map<string, () => void>();
    const out = {
      write: () => undefined,
      end: () => heard.get('finish')!(),
      on: (event: string, handler: () => void) => heard.set(event, handler),
    };
    await new Outlet(out as unknown as WritableLike).all(made());
  });

  it('takes a drain said before the write returned', async () => {
    const out = new Writable({ write: (_c, _e, next) => next() });
    out.write = () => (out.emit('drain'), false);
    await new Outlet(out).all(made());
  });
});

describe('a stream that closes and does not say so', () => {
  /** One that never takes what it is given, nor says that it closed. */
  const stuck = () =>
    new Writable({ emitClose: false, write: () => undefined });

  it('ends every kind of write', async () => {
    const book = new Workbook();
    const sheet = book.addWorksheet('S');
    for (let row = 0; row < 3000; row++) sheet.addRow([row, Math.sin(row)]);
    const streamed = (out: Writable) => {
      const writer = new stream.xlsx.WorkbookWriter({ stream: out });
      const rows = writer.addWorksheet('S');
      for (let row = 0; row < 3000; row++) rows.addRow([row]).commit();
      return writer.commit();
    };
    for (const write of [
      (out: Writable) => book.xlsx.write(out),
      (out: Writable) => book.csv.write(out),
      streamed,
    ]) {
      const out = stuck();
      const ended = expect(write(out)).rejects.toThrow('closed before');
      setTimeout(() => out.destroy(), 80);
      await ended;
    }
  });

  it('gives the reason it was closed for, though it was not said yet', async () => {
    const failed = new Error('cut');
    const out = new Writable({
      write: () => undefined,
      // Slower to close than it is looked at.
      destroy: (error, done) => void setTimeout(() => done(error), 150),
    });
    const all = expect(new Outlet(out).all(made())).rejects.toBe(failed);
    out.destroy(failed);
    await all;
    // Still heard, or saying it would end the process.
    expect(out.listenerCount('error')).toBe(1);
    await new Promise((go) => setTimeout(go, 200));
    expect(out.eventNames()).toEqual([]);
  });
});

describe('what is left on a stream', () => {
  it('is nothing, once it is refused, written or failed', async () => {
    const { out } = sink();
    for (let time = 0; time < 12; time++)
      await expect(new Workbook().xlsx.write(out)).rejects.toThrow();
    expect(out.eventNames()).toEqual([]);
    const kept = () => undefined;
    out.on('error', kept);
    await new Outlet(out).all(made());
    expect(out.eventNames()).toEqual(['error']);
    expect(out.listeners('error')).toEqual([kept]);
  });

  it('is nothing on a streamed workbook’s either', async () => {
    const { out } = sink();
    const writer = new stream.xlsx.WorkbookWriter({ stream: out });
    writer.addWorksheet('S').addRow(['a']).commit();
    await writer.commit();
    expect(out.eventNames()).toEqual([]);
  });

  it('does not pile up on one that is dead', async () => {
    const dead = new Writable();
    dead.on('error', () => undefined);
    dead.destroy(new Error('gone'));
    await new Promise((go) => setTimeout(go, 1));
    for (let time = 0; time < 5; time++)
      await expect(new Outlet(dead).all(made())).rejects.toThrow('gone');
    await new Promise((go) => setTimeout(go, 5));
    expect([dead.listenerCount('error'), dead.listenerCount('close')]).toEqual([
      1, 0,
    ]);
  });

  it('is taken off by `removeListener`, or let go by `once`', async () => {
    const heard = new Map<string, () => void>();
    const out: WritableLike = {
      write: () => true,
      end: (done) => done!(),
      once: (event, handler) => heard.set(event, handler),
      removeListener: (event) => heard.delete(event),
    };
    await new Outlet(out).all(made());
    expect(heard.size).toBe(0);
    // With no way to take them back they do nothing more.
    const { removeListener: _, ...only } = out;
    await new Outlet(only).all(made());
    const close = heard.get('close')!;
    heard.clear();
    close();
    expect(heard.size).toBe(0);
  });
});

describe('writing to a browser that goes away', () => {
  /** What `write` came to, when the reader leaves after the first bytes. */
  async function left(
    write: (response: WritableLike) => Promise<unknown>,
  ): Promise<string> {
    let said: (what: string) => void;
    const heard = new Promise<string>((resolve) => (said = resolve));
    const server = createServer((_request, response) => {
      write(response).then(
        () => said('written'),
        (error: Error) => said(error.message),
      );
    });
    await new Promise<void>((go) => server.listen(0, '127.0.0.1', go));
    const { port } = server.address() as AddressInfo;
    const request = get({ port, host: '127.0.0.1' }, (response) => {
      response.once('data', () => request.destroy());
    });
    request.on('error', () => undefined);
    const what = await heard;
    server.close();
    return what;
  }
  const noise = (row: number) =>
    Array.from({ length: 40 }, (_, col) => Math.sin(row * 40 + col));

  it.each(['xlsx', 'csv'] as const)('ends a %s write', async (kind) => {
    const book = new Workbook();
    const sheet = book.addWorksheet('S');
    for (let row = 0; row < 8000; row++) sheet.addRow(noise(row));
    expect(await left((response) => book[kind].write(response))).toContain(
      'closed before everything was written',
    );
  });

  it('ends the commit of a streamed workbook', async () => {
    const said = await left((response) => {
      const book = new stream.xlsx.WorkbookWriter({ stream: response });
      const sheet = book.addWorksheet('S');
      for (let row = 0; row < 8000; row++) sheet.addRow(noise(row)).commit();
      sheet.commit();
      return book.commit();
    });
    expect(said).toContain('closed before everything was written');
  });
});

describe('a streamed workbook whose stream stops taking', () => {
  it('ends its commit with rows still waiting to go out', async () => {
    const { out } = sink();
    out.write = () => false; // never asks for more
    const book = new stream.xlsx.WorkbookWriter({ stream: out });
    const sheet = book.addWorksheet('S');
    for (let row = 0; row < 20_000; row++)
      sheet.addRow([Math.sin(row), Math.cos(row), Math.tan(row)]).commit();
    sheet.commit();
    const ended = expect(book.commit()).rejects.toThrow('closed before');
    // Long enough for the rows to be held up behind the first bytes.
    await new Promise((go) => setTimeout(go, 200));
    out.destroy();
    await ended;
  });
});

describe('Workbook.xlsx.write and csv.write', () => {
  it('writes what writeBuffer gives, with its options', async () => {
    const book = new Workbook();
    book.addWorksheet('S').addRow(['a', 1]);
    const options = { formatterOptions: { delimiter: ';' } };
    const csv = sink();
    await book.csv.write(csv.out, options);
    expect(new Uint8Array(Buffer.concat(csv.chunks))).toEqual(
      new Uint8Array(await book.csv.writeBuffer(options)),
    );
    const xlsx = sink();
    await book.xlsx.write(xlsx.out);
    const again = await new Workbook().xlsx.load(Buffer.concat(xlsx.chunks));
    expect(again.getWorksheet('S')!.getCell('A1').value).toBe('a');
  });

  it.each(['xlsx', 'csv'] as const)(
    'hears a stream fail while the %s is still being made',
    async (kind) => {
      const book = new Workbook();
      const sheet = book.addWorksheet('S');
      for (let row = 0; row < 500; row++) sheet.addRow([row, 'text']);
      // As `createWriteStream` does for a folder that is not there. With
      // nobody listening yet, Node would end the process over it.
      const failed = new Error('no such folder');
      const { out } = sink();
      process.nextTick(() => out.destroy(failed));
      await expect(book[kind].write(out)).rejects.toBe(failed);
    },
  );

  it('leaves the stream alone when there is nothing to write to it', async () => {
    const { out, chunks } = sink();
    const book = new Workbook();
    // A workbook with no sheet is one Excel does not open.
    await expect(book.xlsx.write(out)).rejects.toThrow();
    await expect(
      book.csv.write(out, { nope: 1 } as Record<string, unknown>),
    ).rejects.toThrow('nope');
    expect([chunks.length, out.writableEnded]).toEqual([0, false]);
  });
});
