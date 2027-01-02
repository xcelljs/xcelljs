import type { Edit, XmlAttribute } from '../xml';
import type { Located } from './names';
import type { TextSlot } from './ranges';

import { splice } from '../xml';
import { NS_X14, NS_XM, prune, removal } from './cf-extensions';
import { textOf } from './fragment';
import { children, enter, localIn } from './names';
import { outline } from './outline';
import { fillSlot, rangesOf, readableSqref, slotOf } from './ranges';
import { isRevisionNamespace } from './scope';
import { editTag } from './tag';

/**
 * The data validations a sheet keeps in its `<extLst>`: Excel writes a rule
 * that reads another sheet (a dropdown whose list is on one, say) as an
 * `<x14:dataValidation>`, which says what a `<dataValidation>` says but
 * writes its formulas in an `<xm:f>` each and its cells in an `<xm:sqref>`.
 *
 * Excel moves, splits, renames and copies them as it does the others (16.115,
 * 2027-01-02), so `Validations` holds both kinds and this only reads and
 * writes the markup. One thing differs: Excel leaves the relative
 * references of such a rule as they were in some edits (rows of the sheet it
 * reads, columns inserted left of the rule) where they all point to columns
 * left of the cell, so cells come to read others than before. Here every
 * cell goes on reading what it read.
 */

/** How deep the children of an `<xm:f>` are: ext, group, rule, formula, f, child. */
const DEPTH = 6;

const WRAPPER = {
  local: 'dataValidations',
  uri: '{cce6a557-97bc-4b89-adb6-d9c93caab3df}',
  attributes: ['count', 'disablePrompts', 'xWindow', 'yWindow'],
};

const FORMULAS = ['formula1', 'formula2'] as const;

/** An `<x14:dataValidation>` as read, its positions counted from its start. */
export interface ExtendedValidation {
  readonly xml: string;
  readonly attributes: readonly XmlAttribute[];
  readonly sqref: string;
  readonly sqrefSlot: TextSlot;
  readonly formula1?: string;
  readonly formula2?: string;
  readonly slots: {
    readonly formula1?: TextSlot;
    readonly formula2?: TextSlot;
  };
  /** The names of its revision ids (`xr:uid`), which a copy drops. */
  readonly revisionIds: readonly string[];
}

interface Group {
  readonly element: Located;
  readonly rules: readonly {
    readonly element: Located;
    readonly read: ExtendedValidation;
  }[];
}

/**
 * The groups xcelljs can move, in file order. One holding anything but
 * rules it reads in full is left out whole: what that says might have to
 * move too, and would be lost with the rule it is written in.
 */
function groupsOf(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): Group[] {
  const groups: Group[] = [];
  for (const ext of children(enter(bindings, outline(markup, DEPTH))))
    for (const element of children(ext)) {
      if (localIn(element, NS_X14) !== WRAPPER.local) continue;
      const { open, close } = element.node;
      if (/<[!?]/.test(markup.slice(open.start, close.end))) continue;
      const rules = children(element).flatMap((rule) => {
        const read = readRule(markup, rule);
        return read ? [{ element: rule, read }] : [];
      });
      if (rules.length === element.node.children.length)
        groups.push({ element, rules });
    }
  return groups;
}

/** The rule, or `undefined` where it holds anything but its formulas and cells. */
function readRule(
  markup: string,
  rule: Located,
): ExtendedValidation | undefined {
  if (localIn(rule, NS_X14) !== 'dataValidation') return undefined;
  const base = rule.node.open.start;
  const said: Record<string, { text: string; slot: TextSlot }> = {};
  for (const child of children(rule)) {
    // A formula is written a level down, in an `<xm:f>` of its own.
    const formula = FORMULAS.find((name) => localIn(child, NS_X14) === name);
    const inside = formula ? children(child) : [child];
    const name = formula ?? 'sqref';
    const [only] = inside;
    if (
      inside.length !== 1 ||
      localIn(only!, NS_XM) !== (formula ? 'f' : 'sqref') ||
      only!.node.children.length > 0 ||
      said[name]
    )
      return undefined;
    const { node } = only!;
    said[name] = {
      text: textOf(markup, node),
      slot: slotOf(markup, node, base),
    };
  }
  const { sqref, formula1, formula2 } = said;
  if (!sqref || !readableSqref(sqref.text) || rangesOf(sqref.text).length === 0)
    return undefined;
  const revisionIds: string[] = [];
  for (const { name } of rule.node.attributes) {
    const [prefix, local] = name.split(':');
    if (local === undefined || prefix === 'xmlns') continue;
    // What an attribute of another vocabulary says is not known here.
    if (local !== 'uid' || !isRevisionNamespace(rule.bindings.get(prefix!)))
      return undefined;
    revisionIds.push(name);
  }
  return {
    xml: markup.slice(base, rule.node.close.end),
    attributes: rule.node.attributes,
    sqref: sqref.text,
    sqrefSlot: sqref.slot,
    ...(formula1 && { formula1: formula1.text }),
    ...(formula2 && { formula2: formula2.text }),
    slots: {
      ...(formula1 && { formula1: formula1.slot }),
      ...(formula2 && { formula2: formula2.slot }),
    },
    revisionIds,
  };
}

/** The rules xcelljs moves, in file order. */
export function validationExtensions(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): ExtendedValidation[] {
  return groupsOf(markup, bindings).flatMap(({ rules }) =>
    rules.map(({ read }) => read),
  );
}

/**
 * The `<extLst>` without the rules xcelljs moves, `''` when it held nothing
 * else: what is left can be searched for cells that would stay where they
 * were written.
 */
export function validationExtensionsRest(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string {
  const edits = groupsOf(markup, bindings).map(({ element }) =>
    removal(element),
  );
  return prune(splice(markup, edits), bindings, WRAPPER);
}

/**
 * The `<extLst>` with each rule of {@link validationExtensions} written as
 * the elements of `written` at its place: none takes it out, and a wrapper
 * goes with its last rule (`''` when nothing is left at all).
 */
export function writeValidationExtensions(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  written: readonly (readonly string[])[],
): string {
  const edits: Edit[] = [];
  let at = 0;
  for (const { element, rules } of groupsOf(markup, bindings)) {
    let count = 0;
    for (const { element: rule, read } of rules) {
      const now = written[at++]!;
      count += now.length;
      const text = now.join('');
      if (text !== read.xml) edits.push({ ...removal(rule), text });
    }
    const { open, attributes } = element.node;
    if (count !== rules.length && attributes.some((a) => a.name === 'count'))
      edits.push({
        start: open.start,
        end: open.end,
        text: editTag(markup.slice(open.start, open.end), [
          ['count', String(count)],
        ]),
      });
  }
  return prune(splice(markup, edits), bindings, WRAPPER);
}

/** The edits putting what the rules read through `map`, as a rename does. */
export function validationExtensionEdits(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  map: (formula: string) => string,
): Edit[] {
  return groupsOf(markup, bindings).flatMap(({ rules }) =>
    rules.flatMap(({ element, read }) =>
      FORMULAS.flatMap((name) => {
        const formula = read[name];
        if (formula === undefined) return [];
        const text = map(formula);
        if (text === formula) return [];
        const edit = fillSlot(read.slots[name]!, text);
        const base = element.node.open.start;
        return [{ ...edit, start: edit.start + base, end: edit.end + base }];
      }),
    ),
  );
}
