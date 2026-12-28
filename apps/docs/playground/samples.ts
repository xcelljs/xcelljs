import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const fixtures = new URL('../../../fixtures/', import.meta.url);

/** Where the samples are on disk, for the dev server to watch. */
export const FIXTURES = fileURLToPath(fixtures);

interface ManifestEntry {
  file: string;
  producer: string;
  features?: string[];
  excelOpenable?: boolean;
}

/**
 * The repository's own test workbooks, as the files the demo offers: a list
 * and the workbooks it names, by the address each is served at.
 */
export function sampleFiles(): Map<string, Uint8Array | string> {
  const { files } = JSON.parse(
    readFileSync(new URL('manifest.json', fixtures), 'utf8'),
  ) as { files: ManifestEntry[] };
  const name = (entry: ManifestEntry) => entry.file.split('/').pop()!;
  const index = files.map((entry) => ({
    name: name(entry),
    producer: entry.producer,
    features: entry.features ?? [],
    excelOpenable: entry.excelOpenable !== false,
  }));
  return new Map<string, Uint8Array | string>([
    ['samples/index.json', JSON.stringify(index, null, 2)],
    ...files.map(
      (entry) =>
        [
          `samples/${name(entry)}`,
          readFileSync(new URL(entry.file, fixtures)),
        ] as const,
    ),
  ]);
}
