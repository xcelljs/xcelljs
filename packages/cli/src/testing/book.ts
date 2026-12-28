import { crc32 } from 'node:zlib';

/**
 * A package of exactly the parts a test names, written as a stored (not
 * deflated) ZIP. The CLI needs bytes to hand `validate`, and building
 * them here keeps the core's package class out of its published API.
 */
export function book(parts: Readonly<Record<string, string>>): Uint8Array {
  const names = Object.keys(parts);
  const types =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    // Only the XML parts, and by their extension: a file need not name
    // a type for everything it carries, and a test that wants an
    // unnamed one gives its part another extension.
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    names.map(overriding).join('') +
    `</Types>`;
  const entries: [string, Uint8Array][] = [
    ['[Content_Types].xml', new TextEncoder().encode(types)],
    ...names.map((name): [string, Uint8Array] => [
      name.slice(1),
      new TextEncoder().encode(parts[name]!),
    ]),
  ];
  return zip(entries);
}

/** The folders whose parts say what they are, as Excel's own files do. */
const KINDS: readonly (readonly [string, string])[] = [
  ['/xl/worksheets/', 'spreadsheetml.worksheet'],
  ['/xl/tables/', 'spreadsheetml.table'],
  ['/xl/styles.xml', 'spreadsheetml.styles'],
  ['/xl/metadata.xml', 'spreadsheetml.sheetMetadata'],
  ['/xl/drawings/', 'drawing'],
];

function overriding(name: string): string {
  const kind = KINDS.find(([start]) => name.startsWith(start));
  return kind && name.endsWith('.xml')
    ? `<Override PartName="${name}" ContentType="application/vnd.openxmlformats-officedocument.${kind[1]}+xml"/>`
    : '';
}

function zip(entries: readonly [string, Uint8Array][]): Uint8Array {
  const pieces: Uint8Array[] = [];
  const central: Uint8Array[] = [];
  let at = 0;
  for (const [name, data] of entries) {
    const raw = new TextEncoder().encode(name);
    const sum = crc32(data);
    const local = header(30, raw, data, sum);
    pieces.push(local, data);
    const entry = header(46, raw, data, sum, at);
    central.push(entry);
    at += local.byteLength + data.byteLength;
  }
  const directory = join(central);
  const end = new Uint8Array(22);
  const view = new DataView(end.buffer);
  view.setUint32(0, 0x06054b50, true);
  view.setUint16(8, entries.length, true);
  view.setUint16(10, entries.length, true);
  view.setUint32(12, directory.byteLength, true);
  view.setUint32(16, at, true);
  return join([...pieces, directory, end]);
}

/** A local file header (30 bytes) or a central directory entry (46). */
function header(
  size: number,
  name: Uint8Array,
  data: Uint8Array,
  sum: number,
  offset?: number,
): Uint8Array {
  const out = new Uint8Array(size + name.byteLength);
  const view = new DataView(out.buffer);
  const central = size === 46;
  view.setUint32(0, central ? 0x02014b50 : 0x04034b50, true);
  const from = central ? 2 : 0;
  view.setUint16(4 + from, 20, true); // version needed
  view.setUint16(8 + from, 0, true); // stored
  view.setUint32(14 + from, sum, true);
  view.setUint32(18 + from, data.byteLength, true);
  view.setUint32(22 + from, data.byteLength, true);
  view.setUint16(26 + from, name.byteLength, true);
  if (offset !== undefined) view.setUint32(42, offset, true);
  out.set(name, size);
  return out;
}

function join(pieces: readonly Uint8Array[]): Uint8Array {
  const out = new Uint8Array(pieces.reduce((n, one) => n + one.byteLength, 0));
  let at = 0;
  for (const piece of pieces) {
    out.set(piece, at);
    at += piece.byteLength;
  }
  return out;
}
