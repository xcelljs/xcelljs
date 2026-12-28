import { execFileSync } from 'node:child_process';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { afterAll, describe, expect, it } from 'vitest';

import { hasPython, hasUnzip } from '../testing/external';
import { U16_ENTRIES, manyEntries } from '../testing/zip';
import {
  collectStream,
  streamFromBytes,
  utf8Decode,
  utf8Encode,
} from '../util/bytes';
import { ZipReader, ZipWriter, zipToBytes } from './index';

/**
 * Cross-checks against independent ZIP implementations when they are installed:
 * Python's zipfile and Info-ZIP's unzip. Skipped otherwise.
 */
const dir = mkdtempSync(join(tmpdir(), 'xcelljs-zip-'));
afterAll(() => rmSync(dir, { recursive: true, force: true }));

async function sampleArchive(): Promise<Uint8Array> {
  const writer = new ZipWriter();
  const result = collectStream(writer.readable);
  await writer.add('[Content_Types].xml', utf8Encode('<Types/>'));
  await writer.add(
    'xl/sharedStrings.xml',
    utf8Encode('<si><t>값</t></si>'.repeat(2000)),
  );
  await writer.addStream(
    'xl/worksheets/sheet1.xml',
    streamFromBytes(utf8Encode('<row/>'.repeat(5000))),
  );
  await writer.addStream(
    'xl/zip64.xml',
    streamFromBytes(utf8Encode('<z/>'.repeat(100))),
    { zip64: true },
  );
  await writer.close();
  return result;
}

describe('ZIP interoperability', () => {
  it.skipIf(!hasUnzip)('archives we write pass `unzip -t`', async () => {
    const path = join(dir, 'ours.zip');
    writeFileSync(path, await sampleArchive());
    const output = execFileSync('unzip', ['-t', path], { encoding: 'utf8' });
    expect(output).toContain('No errors detected');
  });

  it.skipIf(!hasPython)(
    'archives we write are read correctly by Python zipfile',
    async () => {
      const path = join(dir, 'ours-py.zip');
      writeFileSync(path, await sampleArchive());
      const script = [
        'import sys, zipfile',
        'z = zipfile.ZipFile(sys.argv[1])',
        'assert z.testzip() is None',
        "print(len(z.read('xl/worksheets/sheet1.xml')))",
      ].join('\n');
      const output = execFileSync('python3', ['-I', '-c', script, path], {
        encoding: 'utf8',
      });
      expect(output.trim()).toBe(String('<row/>'.length * 5000));
    },
  );

  it.skipIf(!hasPython)(
    'reads archives written by Python zipfile, including forced ZIP64',
    async () => {
      const path = join(dir, 'theirs.zip');
      const script = [
        'import sys, zipfile',
        "with zipfile.ZipFile(sys.argv[1], 'w', zipfile.ZIP_DEFLATED) as z:",
        "    z.writestr('a.xml', '<a/>' * 1000)",
        "    with z.open('b.xml', 'w', force_zip64=True) as f:",
        "        f.write(b'<b/>' * 1000)",
        "    z.writestr('stored.txt', 'plain', compress_type=zipfile.ZIP_STORED)",
      ].join('\n');
      execFileSync('python3', ['-I', '-c', script, path]);
      const zip = await ZipReader.open(readFileSync(path));
      expect(utf8Decode(await zip.get('a.xml')!.bytes())).toBe(
        '<a/>'.repeat(1000),
      );
      expect(utf8Decode(await zip.get('b.xml')!.bytes())).toBe(
        '<b/>'.repeat(1000),
      );
      expect(utf8Decode(await zip.get('stored.txt')!.bytes())).toBe('plain');
    },
  );

  it.skipIf(!hasPython || !hasUnzip)(
    'ZIP64 end of central directory is accepted by unzip and Python',
    async () => {
      const path = join(dir, 'many.zip');
      writeFileSync(path, await zipToBytes(manyEntries(U16_ENTRIES)));
      expect(
        execFileSync('unzip', ['-tq', path], { encoding: 'utf8' }),
      ).toContain('No errors detected');
      const count = execFileSync(
        'python3',
        [
          '-I',
          '-c',
          'import sys, zipfile; print(len(zipfile.ZipFile(sys.argv[1]).infolist()))',
          path,
        ],
        { encoding: 'utf8' },
      );
      expect(Number(count.trim())).toBe(U16_ENTRIES);
    },
  );
});
