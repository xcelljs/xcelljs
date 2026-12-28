import type { OpcPackage } from '../opc';
import type { Edit } from '../xml';
import type { Repair, Seen } from './validate';

import { editTag } from '../codec/tag';
import { pushAll } from '../util/arrays';
import { utf8Encode } from '../util/bytes';
import { splice } from '../xml';
import { inOrder } from './order';

/**
 * Writes every repair into the package's own parts. Everything outside
 * an edit keeps the text it had; a finding with no repair is left where
 * it is.
 *
 * @internal
 */
export async function repair(
  pkg: OpcPackage,
  seen: readonly Seen[],
): Promise<void> {
  const byPart = new Map<string, Repair[]>();
  for (const { finding, repair: one } of seen) {
    if (one === undefined) continue;
    const held = byPart.get(finding.part);
    if (held) held.push(one);
    else byPart.set(finding.part, [one]);
  }
  for (const [part, repairs] of byPart) {
    const text = await pkg.readText(part);
    const mended = splice(text, editsOf(text, repairs));
    pkg.setPart(
      part,
      utf8Encode(
        repairs.some((one) => one.kind === 'order') ? inOrder(mended) : mended,
      ),
    );
  }
}

/** What stays of an empty list: the comments and instructions in it. */
const ASIDE = /<!--[\s\S]*?-->|<\?[\s\S]*?\?>/gu;

/** One tag may hold two flags, and is rewritten once. */
function editsOf(text: string, repairs: readonly Repair[]): Edit[] {
  const edits: Edit[] = [];
  const tags = new Map<number, Edit>();
  for (const one of repairs) {
    if (one.kind === 'order') continue;
    if (one.kind === 'element') {
      const kept = text.slice(one.start, one.end).match(ASIDE) ?? [];
      edits.push({ start: one.start, end: one.end, text: kept.join('') });
      continue;
    }
    if (one.kind === 'formula') {
      pushAll(edits, cutsOf(text, one));
      continue;
    }
    const { start, end } = one.tag;
    const tag = tags.get(start)?.text ?? text.slice(start, end);
    tags.set(start, {
      start,
      end,
      text: editTag(tag, [[one.name, one.value]]),
    });
  }
  return [...edits, ...tags.values()];
}

/** What may stand between a formula's tags, one piece at a time. */
const PIECE =
  /<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!\[CDATA\[([\s\S]*?)\]\]>|&[^;]+;|\r\n|[\s\S]/gu;
const CHARACTER = /\r\n|[\s\S]/gu;

/**
 * The cuts, as edits of the part's own text: only the characters that
 * spell what is taken out. A comment or a processing instruction in the
 * middle of it stays, a CDATA section stays one, and what is left keeps
 * its spelling. The parser has read this stretch already, and it holds
 * no element, so telling the pieces apart is all there is left to do.
 */
function cutsOf(
  source: string,
  { start, end, cuts }: Extract<Repair, { kind: 'formula' }>,
): Edit[] {
  const edits: Edit[] = [];
  let at = 0;
  let next = 0;
  const pass = (from: number, piece: string, says: number): void => {
    // They stand in order, and so do the pieces.
    while (next < cuts.length && at >= cuts[next]!.end) next++;
    if (next < cuts.length && at >= cuts[next]!.start)
      edits.push({ start: from, end: from + piece.length, text: '' });
    at += says;
  };
  for (const found of source.slice(start, end).matchAll(PIECE)) {
    const [piece, section] = found;
    const from = start + found.index;
    if (section !== undefined)
      for (const one of section.matchAll(CHARACTER))
        pass(from + '<![CDATA['.length + one.index, one[0], lengthOf(one[0]));
    else if (piece.startsWith('&')) pass(from, piece, referred(piece));
    else if (!piece.startsWith('<')) pass(from, piece, lengthOf(piece));
  }
  return edits;
}

/** How long a character is once read: a row end is read as `\n`. */
function lengthOf(piece: string): number {
  return piece === '\r\n' ? 1 : piece.length;
}

/** How long the character is that a reference stands for. */
function referred(reference: string): number {
  const code = /^&#(x?)([^;]+);$/u.exec(reference);
  if (!code) return 1;
  return Number.parseInt(code[2]!, code[1] === 'x' ? 16 : 10) > 0xffff ? 2 : 1;
}
