import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  afterAll,
  afterEach,
  beforeAll,
  describe,
  expect,
  it,
  vi,
} from 'vitest';

import {
  pathToOpen,
  pathToWrite,
  readPath,
  readPathNow,
  writePath,
} from './files';

let dir: string;
beforeAll(async () => {
  dir = await mkdtemp(join(tmpdir(), 'xcelljs-files-'));
  await writeFile(join(dir, 'here'), 'here');
});
afterAll(() => rm(dir, { recursive: true, maxRetries: 5 }));
afterEach(() => {
  vi.restoreAllMocks();
  vi.unstubAllGlobals();
});

const textOf = (bytes: Uint8Array) => new TextDecoder().decode(bytes);

describe('reading a file', () => {
  it('gives everything in it', async () => {
    const here = join(dir, 'here');
    expect(textOf(await readPath(here, 'm', 'i'))).toBe('here');
    expect(textOf(readPathNow(here, 'm', 'i'))).toBe('here');
    const opened = await pathToOpen(here, 'm', 'i')();
    // Read in place, not held.
    expect(opened).toBeInstanceOf(Blob);
    expect(await (opened as Blob).text()).toBe('here');
  });

  it('says a file is not there in ExcelJS’s words', async () => {
    const gone = join(dir, 'gone');
    const said = `File not found: ${gone}`;
    await expect(readPath(gone, 'm', 'i')).rejects.toThrow(said);
    await expect(pathToOpen(gone, 'm', 'i')()).rejects.toThrow(said);
    expect(() => readPathNow(gone, 'm', 'i')).toThrow(said);
    await expect(readPath(gone, 'm', 'i')).rejects.toMatchObject({
      name: 'XcellError',
      cause: { code: 'ENOENT' },
    });
  });

  it('leaves any other failure as it is', async () => {
    // A folder: not an ordinary file, so it is read rather than opened.
    await expect(readPath(dir, 'm', 'i')).rejects.not.toThrow(/not found/);
    await expect(pathToOpen(dir, 'm', 'i')()).rejects.toMatchObject({
      code: expect.stringMatching(/^E/) as string,
    });
    expect(() => readPathNow(dir, 'm', 'i')).toThrow(/^E/);
  });
});

describe('writing a file', () => {
  it('puts the bytes in place of what was there', async () => {
    const out = join(dir, 'out');
    await writeFile(out, 'something longer');
    await writePath(out, async () => new Uint8Array([104, 105]), 'm', 'i');
    expect(await readFile(out, 'utf8')).toBe('hi');
  });

  it('leaves the file alone where the bytes cannot be made', async () => {
    const out = join(dir, 'kept');
    await writeFile(out, 'kept');
    const making = () => Promise.reject(new Error('no bytes'));
    await expect(writePath(out, making, 'm', 'i')).rejects.toThrow('no bytes');
    expect(await readFile(out, 'utf8')).toBe('kept');
  });

  it('opens one to write to', async () => {
    const out = join(dir, 'piece');
    const file = pathToWrite(out, 'm', 'i');
    file.write(new Uint8Array([104]));
    await new Promise<unknown>((done) => file.end(done));
    expect(await readFile(out, 'utf8')).toBe('h');
  });
});

describe('where there are no files', () => {
  const said =
    '`m` needs a file system, and there is none here (in a browser, for one); do i.';

  it.each<[string, () => void]>([
    ['no process', () => vi.stubGlobal('process', undefined)],
    ['a stand-in for it', () => vi.stubGlobal('process', { env: {} })],
    [
      'a runtime without the module',
      () => vi.stubGlobal('process', { getBuiltinModule: () => undefined }),
    ],
  ])('says so, and what to do instead: %s', async (_, without) => {
    without();
    const failures = [
      await readPath('a', '`m`', 'do i').catch(String),
      await writePath('a', async () => new Uint8Array(), '`m`', 'do i').catch(
        String,
      ),
      ...[readPathNow, pathToOpen, pathToWrite].map((call) => {
        try {
          return call('a', '`m`', 'do i');
        } catch (error) {
          return String(error);
        }
      }),
    ];
    vi.unstubAllGlobals();
    expect(failures).toEqual(
      failures.map(() => expect.stringContaining(said) as string),
    );
  });
});
