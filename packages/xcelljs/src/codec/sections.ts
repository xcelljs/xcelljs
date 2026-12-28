import type { TagSpan, XmlAttribute } from '../xml';
import type { Edit } from '../xml';

import { outline } from './outline';
import { opened } from './tag';

/** A child element of `<worksheet>`: from its start tag to the end of its end tag. */
export interface SheetSection {
  /** SpreadsheetML local name, or `undefined` for another namespace (mc:AlternateContent). */
  readonly local: string | undefined;
  readonly open: TagSpan;
  readonly end: number;
}

/** CT_Worksheet's child sequence (ECMA-376 Part 1, 18.3.1.99). */
export const WORKSHEET_ORDER: readonly string[] = [
  'sheetPr',
  'dimension',
  'sheetViews',
  'sheetFormatPr',
  'cols',
  'sheetData',
  'sheetCalcPr',
  'sheetProtection',
  'protectedRanges',
  'scenarios',
  'autoFilter',
  'sortState',
  'dataConsolidate',
  'customSheetViews',
  'mergeCells',
  'phoneticPr',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'rowBreaks',
  'colBreaks',
  'customProperties',
  'cellWatches',
  'ignoredErrors',
  'smartTags',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'drawingHF',
  'picture',
  'oleObjects',
  'controls',
  'webPublishItems',
  'tableParts',
  'extLst',
];

/**
 * Where a missing element goes: before the first present element the schema
 * puts after it, or before `</worksheet>`. An element from another namespace
 * (mc:AlternateContent wrapping controls or OLE objects) counts as the next
 * SpreadsheetML element after it, so nothing is inserted behind it by mistake.
 */
export function insertionPoint(
  sections: readonly SheetSection[],
  rootClose: TagSpan,
  local: string,
): number {
  const target = WORKSHEET_ORDER.indexOf(local);
  let next = Infinity;
  const ranks = sections
    .map((section) =>
      section.local ? WORKSHEET_ORDER.indexOf(section.local) : -1,
    )
    .reverse()
    .map((rank) => (rank === -1 ? next : (next = rank)))
    .reverse();
  const index = ranks.findIndex((rank) => rank > target);
  return index === -1 ? rootClose.start : sections[index]!.open.start;
}

/**
 * Replaces, removes or inserts one top-level element. `markup` builds the new
 * element from the original start tag (to keep its attributes and namespace
 * declarations), or returns `''` to remove it.
 */
export function sectionEdit(
  text: string,
  sections: readonly SheetSection[],
  rootClose: TagSpan,
  local: string,
  markup: (start: OriginalTag | undefined) => string,
): Edit | undefined {
  const section = sections.find((s) => s.local === local);
  if (!section) {
    const xml = markup(undefined);
    if (!xml) return undefined;
    const at = insertionPoint(sections, rootClose, local);
    return { start: at, end: at, text: xml };
  }
  const tag = text.slice(section.open.start, section.open.end);
  const open = opened(tag);
  return {
    start: section.open.start,
    end: section.end,
    text: markup({
      // `<x:mergeCells count="1"/>` → `<x:mergeCells count="1">`
      open,
      name: tag.slice(1).split(/[\s/>]/)[0]!,
      attributes: outline(`${open.slice(0, -1)}/>`, 0).attributes,
    }),
  };
}

/** The start tag of an element being rewritten, as an open tag, and its qualified name. */
export interface OriginalTag {
  readonly open: string;
  readonly name: string;
  /** Its attributes, namespace declarations included. */
  readonly attributes: readonly XmlAttribute[];
}
