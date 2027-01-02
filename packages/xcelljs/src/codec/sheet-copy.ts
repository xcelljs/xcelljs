import { tokenize } from '../model/formula';
import { WriteError } from '../util/errors';
import { type Edit, splice } from '../xml';
import { getAttribute } from './attributes';
import { controlEdits } from './controls';
import { textOf } from './fragment';
import { type Located, children, enter, localIn, readMentions } from './names';
import {
  NS_MAIN,
  NS_RELATIONSHIPS,
  NS_RELATIONSHIPS_STRICT,
} from './namespace';
import { outline } from './outline';
import { fillSlot, slotOf } from './ranges';
import { isRevisionNamespace } from './scope';
import { sparklineEdits, sparklinesRest } from './sparklines';
import { editTag } from './tag';
import {
  validationExtensionEdits,
  validationExtensionsRest,
} from './validation-extensions';
import { quoteSheetName } from './workbook';

/**
 * The name Excel gives a copy of sheet `name`: `Data (2)`, or the next free
 * number (names ignore case), the name cut so that the whole fits in 31
 * characters (`…XYZ1 (2)`). A copy's copy counts on from the name without
 * its number (`Data (2)` gives `Data (3)`).
 */
export function copyName(
  name: string,
  taken: (name: string) => boolean,
): string {
  const base = name.replace(/(?<=.) \(\d+\)$/, '');
  for (let n = 2; ; n++) {
    const suffix = ` (${n})`;
    const candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    if (!taken(candidate)) return candidate;
  }
}

/**
 * The formula with its references to sheet `from` (quoted or not, ignoring
 * case; a sheet-qualified name such as `Data!total` too) naming sheet `to`,
 * as Excel rewrites the formulas of a copied sheet. References to other
 * workbooks (`[1]Data!A1`) and text stay.
 *
 * A reference spanning sheets with `from` at one end (`Data:Other!A1`) is
 * refused for a copy, which would have to say where the span now runs to;
 * renaming a sheet only writes that end's name again, so `spans` lets it
 * through.
 */
export function renameSheetReferences(
  formula: string,
  from: string,
  to: string,
  spans: 'refuse' | 'rename' = 'refuse',
): string {
  const key = from.toLowerCase();
  const text = formula.toLowerCase();
  if (!text.includes(key) && !text.includes(key.replace(/'/g, "''")))
    return formula;
  const tokens = tokenize(formula);
  let changed = false;
  /** One reference (`Data!A1`), which is a word or an end of a range. */
  const renameOne = (word: string): string => {
    const prefix = sheetPrefix(word);
    if (!prefix) return word;
    const ends = prefix.sheet.split(':');
    // `[1]Data!A1` and `'[1]Other:Data'!A1` are sheets of another
    // workbook, whose names are no business of this one's.
    if (ends[0]!.startsWith('[')) return word;
    const named = ends.map((end) => end.toLowerCase());
    if (!named.includes(key)) return word;
    if (ends.length > 1 && spans === 'refuse')
      throw new WriteError(
        `a reference spans sheets from or to "${from}" (${word}), which copying cannot carry yet`,
      );
    changed = true;
    // Of a span, only the end that is this sheet is said anew: it runs
    // between the same two sheets it did.
    const written = ends.map((end) => (end.toLowerCase() === key ? to : end));
    return `${quoteSpan(written)}!${word.slice(prefix.length)}`;
  };
  const out = tokens.map((token, i) => {
    if (token.kind !== 'word' || tokens[i - 1]?.kind === 'bracket')
      return token.text;
    // A range may name a sheet at each end (`Data!A1:Data!A2`), which
    // the tokenizer gives as one word. The colons inside a quoted name
    // are no part of that: they are the span.
    return splitRange(token.text).map(renameOne).join(':');
  });
  return changed ? out.join('') : formula;
}

/**
 * A word's references, which a colon may join two of
 * (`Data!A1:Data!A2`). A colon inside a quoted name is no part of this,
 * and neither is the one in a span (`Data:Other!A1`) or before a cell
 * with no sheet of its own (`Data!A1:A2`): a reference is only over
 * where the one before it already names a sheet.
 */
function splitRange(word: string): string[] {
  const chunks: string[] = [];
  let chunk = '';
  let quoted = false;
  for (const character of word) {
    if (character === "'") quoted = !quoted;
    if (character === ':' && !quoted) {
      chunks.push(chunk);
      chunk = '';
      continue;
    }
    chunk += character;
  }
  chunks.push(chunk);
  const parts: string[] = [];
  for (const one of chunks) {
    const held = parts[parts.length - 1];
    if (held === undefined || !held.includes('!') || !one.includes('!'))
      parts[Math.max(parts.length - 1, 0)] =
        held === undefined ? one : `${held}:${one}`;
    else parts.push(one);
  }
  return parts;
}

/** A word's sheet prefix (`Data!`, `'My data'!`): its length and the sheet, unquoted. */
function sheetPrefix(
  word: string,
): { readonly length: number; readonly sheet: string } | undefined {
  if (word.startsWith("'")) {
    let i = 1;
    for (; i < word.length; i++) {
      if (word[i] !== "'") continue;
      if (word[i + 1] === "'") i++;
      else break;
    }
    if (word[i + 1] !== '!') return undefined;
    return { length: i + 2, sheet: word.slice(1, i).replace(/''/g, "'") };
  }
  const bang = word.indexOf('!');
  if (bang <= 0) return undefined;
  return { length: bang + 1, sheet: word.slice(0, bang) };
}

/**
 * A sheet's text read deep enough for what a copy looks at: cell formulas
 * (`worksheet` > `sheetData` > `row` > `c` > `f`), rule formulas and
 * thresholds, and attributes up to there, with the namespaces in effect.
 */
function read(text: string): Located {
  return enter(new Map(), outline(text, 4));
}

/** The element's SpreadsheetML local name, or `undefined` in another namespace. */
function mainLocal(element: Located): string | undefined {
  return localIn(element, NS_MAIN);
}

/** Every element, depth first. */
function* walk(element: Located): IterableIterator<Located> {
  yield element;
  for (const child of children(element)) yield* walk(child);
}

/** The attributes of an element in a namespace that `test` accepts, by name as written. */
function attributesIn(
  element: Located,
  test: (uri: string | undefined) => boolean,
): string[] {
  return element.node.attributes
    .map((a) => a.name)
    .filter((name) => {
      const colon = name.indexOf(':');
      return (
        colon !== -1 &&
        !name.startsWith('xmlns:') &&
        test(element.bindings.get(name.slice(0, colon)))
      );
    });
}

/**
 * Why a sheet with this text (as written now) cannot be copied yet, or
 * `undefined`: attributes relating to another part (charts, embedded
 * objects, …; a hyperlink's target, a form control's properties and the
 * printer settings come along), cells holding value
 * metadata, and extensions naming the sheet (which would not be rewritten).
 */
/**
 * The formula with every reference to sheet `name` left reading
 * nothing, as Excel rewrites them when the sheet is deleted: the
 * **whole** reference becomes `#REF!` (`Data!A1+1` is `#REF!+1`,
 * `SUM(Data!A1:A2)` is `SUM(#REF!)`). The cell keeps no address of its
 * own, because there is no sheet left for it to be on: Excel will not
 * open a file saying `#REF!A1` (16.115.2 measured, 2026-12-01 — the
 * same package with `#REF!` in its place opened). A range with the
 * sheet at either end goes the same way, whole. References to other
 * workbooks and to a span of sheets are left as they are — the caller
 * refuses a span, which would have to say where the span now runs.
 */
export function dropSheetReferences(formula: string, name: string): string {
  const key = name.toLowerCase();
  if (!mentionsSheet(formula, name)) return formula;
  const tokens = tokenize(formula);
  return tokens
    .map((token, i) => {
      if (token.kind !== 'word' || tokens[i - 1]?.kind === 'bracket')
        return token.text;
      const gone = splitRange(token.text).some((word) => {
        const prefix = sheetPrefix(word);
        if (!prefix) return false;
        const ends = prefix.sheet.split(':');
        if (ends.length > 1 || ends[0]!.startsWith('[')) return false;
        return ends[0]!.toLowerCase() === key;
      });
      return gone ? '#REF!' : token.text;
    })
    .join('');
}

/**
 * Whether a formula names sheet `name` (quoted or not, ignoring case),
 * at one end of a span too: what a rename would have to rewrite.
 */
export function mentionsSheet(formula: string, name: string): boolean {
  const key = name.toLowerCase();
  const text = formula.toLowerCase();
  if (!text.includes(key) && !text.includes(key.replace(/'/g, "''")))
    return false;
  const tokens = tokenize(formula);
  return tokens.some((token, i) => {
    if (token.kind !== 'word' || tokens[i - 1]?.kind === 'bracket')
      return false;
    const prefix = sheetPrefix(token.text);
    return (
      prefix !== undefined &&
      prefix.sheet
        .toLowerCase()
        .split(':')
        .some((end) => end === key)
    );
  });
}

/**
 * The two ends of each reference spanning sheets (`First:Last!A1`) in a
 * formula, lower-cased. One into another workbook is none of this one's.
 */
export function sheetSpans(formula: string): [string, string][] {
  if (!/:[^:!]*!/u.test(formula)) return [];
  const tokens = tokenize(formula);
  return tokens.flatMap((token, i) => {
    if (token.kind !== 'word' || tokens[i - 1]?.kind === 'bracket') return [];
    const ends = sheetPrefix(token.text)?.sheet.toLowerCase().split(':');
    return ends?.length === 2 && !ends[0]!.startsWith('[')
      ? [[ends[0]!, ends[1]!] as [string, string]]
      : [];
  });
}

/** One name or a span of them, written as a formula writes it. */
function quoteSpan(ends: readonly string[]): string {
  const written = ends.map((end) => quoteSheetName(end));
  // A span is quoted as a whole (`'My Sheet:Other'!A1`), so one end
  // needing quotes puts them round both.
  return written.some((end) => end.startsWith("'"))
    ? `'${ends.map((end) => end.replace(/'/g, "''")).join(':')}'`
    : written.join(':');
}

export function copyRefusal(text: string, sheet: string): string | undefined {
  const key = sheet.toLowerCase();
  for (const element of walk(read(text))) {
    const local = mainLocal(element);
    // A hyperlink's target comes along with the copy, and the copy gets
    // printer settings of its own. So does the picture behind the cells:
    // the copy shows the same image part.
    if (
      local !== 'hyperlink' &&
      local !== 'pageSetup' &&
      local !== 'control' &&
      local !== 'picture' &&
      attributesIn(
        element,
        (uri) => uri === NS_RELATIONSHIPS || uri === NS_RELATIONSHIPS_STRICT,
      ).length > 0
    )
      return 'it relates to other parts (embedded objects, ActiveX controls, …), which copying cannot carry yet';
    if (local === 'extLst') {
      const { open, close } = element.node;
      // What its sparklines and data validations read names the copy
      // already, whose name may hold the sheet's (`Data (2)`).
      const { bindings } = element;
      // Read value by value: the markup's own words say nothing of a
      // sheet, and one called `Data` would be found in every `dataBar`.
      const rest = validationExtensionsRest(
        sparklinesRest(text.slice(open.start, close.end), bindings) ||
          '<extLst/>',
        bindings,
      );
      const { text: inside } = readMentions(rest || '<extLst/>');
      const quoted = key.replace(/'/g, "''");
      if (
        inside.includes(`${key}!`) ||
        inside.includes(`'${quoted}'!`) ||
        // A reference spanning sheets, and the name by itself.
        /:[^:!\n]*!/u.test(inside) ||
        inside.split('\n').includes(key)
      )
        return 'its extensions (extLst) name the sheet, which copying would not rewrite';
    }
  }
  return undefined;
}

const FORMULAS = new Set(['f', 'formula', 'formula1', 'formula2']);

const declaration = (name: string) =>
  name === 'xmlns' || name.startsWith('xmlns:');

/** Whether an element holds its relationship id and nothing else. */
function onlyRelationshipId(element: Located): boolean {
  const ids = attributesIn(
    element,
    (uri) => uri === NS_RELATIONSHIPS || uri === NS_RELATIONSHIPS_STRICT,
  ).filter((name) => name.endsWith(':id'));
  return (
    element.node.children.length === 0 &&
    element.node.attributes.every(
      ({ name }) => declaration(name) || ids.includes(name),
    )
  );
}

/**
 * A copy of a sheet's text (as written now): its formulas (cells, data
 * validations, conditional formats and their thresholds) rewritten by
 * `rename` (naming the copy and its tables, see
 * {@link renameSheetReferences}), without `<tableParts>`,
 * `<legacyDrawing>` and `<drawing>` (the copy's tables, notes and drawing
 * are added to it),
 * without revision ids (`uid` attributes in Excel's revision namespaces),
 * a selected tab (`tabSelected`, or Excel would open the two sheets
 * grouped) or a code name (`codeName`, which VBA would see twice). Elements
 * and attributes are found by parsing, by namespace. Check with
 * {@link copyRefusal} first.
 */
export function copiedSheetText(
  text: string,
  rename: (formula: string) => string,
  shapeIds: ReadonlyMap<number, number> = new Map(),
): string {
  const edits: Edit[] = [];
  for (const element of walk(read(text))) {
    const { node } = element;
    const local = mainLocal(element);
    // Its form controls name the copy's own VML shapes.
    if (local === 'controls') {
      const { open, close } = node;
      edits.push(
        ...controlEdits(
          text.slice(open.start, close.end),
          open.start,
          element.bindings,
          shapeIds,
        ),
      );
      continue;
    }
    // What its sparklines and data validations read names the copy, as its
    // formulas do.
    if (local === 'extLst') {
      const { open, close } = node;
      const inside = text.slice(open.start, close.end);
      edits.push(
        ...[
          ...sparklineEdits(inside, element.bindings, rename),
          ...validationExtensionEdits(inside, element.bindings, rename),
        ].map((edit) => ({
          ...edit,
          start: edit.start + open.start,
          end: edit.end + open.start,
        })),
      );
    }
    // The copy's tables, notes and drawing are its own (added once it is
    // there), under a new <tableParts>, <legacyDrawing> and <drawing>: what
    // else the old ones hold would be lost.
    if (local === 'legacyDrawing' || local === 'drawing') {
      if (!onlyRelationshipId(element))
        throw new WriteError(
          `its <${local}> holds attributes or elements xcelljs does not model, which copying would lose`,
        );
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
      continue;
    }
    if (local === 'tableParts') {
      const foreign =
        node.attributes.some(
          ({ name }) => name !== 'count' && !declaration(name),
        ) ||
        !children(element).every(
          (part) => mainLocal(part) === 'tablePart' && onlyRelationshipId(part),
        );
      if (foreign)
        throw new WriteError(
          'its <tableParts> holds attributes or elements xcelljs does not model, which copying would lose',
        );
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
      continue;
    }
    if (local !== undefined && FORMULAS.has(local)) {
      const formula = textOf(text, node);
      const renamed = rename(formula);
      if (renamed !== formula)
        edits.push(fillSlot(slotOf(text, node, 0), renamed));
      continue;
    }
    const values: [string, string | undefined][] = attributesIn(
      element,
      isRevisionNamespace,
    )
      .filter((name) => name.endsWith(':uid'))
      .map((name) => [name, undefined]);
    const drop = (name: string) => {
      if (getAttribute(node.attributes, name) !== undefined)
        values.push([name, undefined]);
    };
    if (local === 'sheetView') drop('tabSelected');
    if (local === 'sheetPr') drop('codeName');
    const value = local === 'cfvo' && getAttribute(node.attributes, 'val');
    if (value) {
      const renamed = rename(value);
      if (renamed !== value) values.push(['val', renamed]);
    }
    if (values.length > 0)
      edits.push({
        start: node.open.start,
        end: node.open.end,
        text: editTag(text.slice(node.open.start, node.open.end), values),
      });
  }
  return splice(text, edits);
}
