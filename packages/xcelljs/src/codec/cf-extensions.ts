import type { CellRange } from '../model/address';
import type { AxisEdit, RuleArea, ShiftScope } from '../model/shift';
import type { Edit } from '../xml';
import type { Located } from './names';
import type { Spelling } from './namespace';
import type { TextSlot } from './ranges';

import { refusalOf, shiftRule, wrapFormula } from '../model/shift';
import { splice } from '../xml';
import { getAttribute } from './attributes';
import { textOf } from './fragment';
import { children, enter, localIn } from './names';
import { NS_MAIN, NS_MAIN_STRICT } from './namespace';
import { outline } from './outline';
import { fillSlot, rangesOf, readableSqref, slotOf, sqrefOf } from './ranges';
import { editTag } from './tag';

/**
 * The Excel 2010 conditional formats a sheet keeps in its `<extLst>`:
 * `<x14:conditionalFormatting>` elements, each naming its cells in an
 * `<xm:sqref>` and reading cells in the `<xm:f>` elements of its rule.
 *
 * Excel writes one beside a 2007 `<conditionalFormatting>` whenever a rule
 * says more than the 2007 markup can (a data bar's negative fill, an icon
 * set's own icons), the two linked by the twin's `<x14:id>`; a rule that
 * reads another sheet is written here alone. Both follow a row or column
 * edit exactly as the 2007 rules do, cells and thresholds alike, and a
 * threshold whose cell is deleted becomes `#REF!` (Excel 16.115,
 * 2026-11-18).
 */

/**
 * The highest number a rule can be given: a `priority` is written as an
 * `xsd:int` (MS-XLSX `CT_CfRule`), which Excel reads no further than.
 */
export const MAX_PRIORITY = 2147483647;

export const NS_X14 =
  'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
export const NS_XM = 'http://schemas.microsoft.com/office/excel/2006/main';

/** Excel's revision namespaces, which carry the ids it gives its own elements. */
const REVISION =
  /^http:\/\/schemas\.microsoft\.com\/office\/spreadsheetml\/\d{4}\/revision\d*$/u;

/** How deep an `<xm:f>` sits below `<extLst>`: ext, formattings, formatting, rule, dataBar, cfvo, f. */
const DEPTH = 8;

/** One `<x14:conditionalFormatting>`: the cells it is on and what it reads. */
interface Format {
  readonly element: Located;
  /** The `<x14:conditionalFormattings>` holding it, where copies are added. */
  readonly group: Located;
  readonly sqref: Written | undefined;
  /** Whether it holds an element the modelled shape does not account for. */
  readonly unmodelled: boolean;
  readonly ranges: CellRange[];
  readonly readable: boolean;
  readonly formulas: readonly Written[];
  readonly rules: readonly Rule[];
}

/** One `<x14:cfRule>` of a format: how it is named and numbered. */
interface Rule {
  /** Its `id`, which the 2007 twin names in its own `<x14:id>`. */
  readonly id: string | undefined;
  /** Its `priority`, when one is written (a twin takes the 2007 rule's). */
  readonly priority: number | undefined;
  /** Where its start tag is, to write those two again. */
  readonly open: { readonly start: number; readonly end: number };
  /** The rule itself, to cut it out of the element it is in. */
  readonly at: Located;
  /**
   * Whether anything **inside this rule** is beyond the model — markup,
   * an attribute of another vocabulary, a comment, or text in its own
   * `<xm:f>` that writing it again would lose. Taking the rule out alone
   * reads this; taking the format whole reads the element's own.
   */
  readonly unmodelled: boolean;
  /** What the rule says, as far as it is modelled. */
  readonly said: CfExtensionRule;
}

/**
 * What an Excel 2010 rule says: its `type` as the file spells it, and the
 * parts xcelljs reads of the two kinds Excel writes here — an icon set
 * (its own icons among them) and a data bar. Everything else is kept as
 * it stands and reads as its type alone.
 */
export interface CfExtensionRule {
  /** The `type` attribute, or `undefined` where the rule writes none. */
  readonly type: string | undefined;
  readonly id: string | undefined;
  readonly priority: number | undefined;
  /** Each `<x14:cfvo>`: its `type` and the `<xm:f>` it reads, if any. */
  readonly cfvo: readonly {
    readonly type: string | undefined;
    readonly value: string | undefined;
    readonly gte: boolean | undefined;
  }[];
  /** The `<x14:iconSet>` of an icon-set rule. */
  readonly iconSet?: {
    readonly name: string | undefined;
    readonly reverse: boolean;
    readonly showValue: boolean;
    /** Whether it draws the icons it names rather than its set's own. */
    readonly custom: boolean;
    /** Each `<x14:cfIcon>`, where the rule picks its own icons. */
    readonly icons: readonly {
      readonly iconSet: string;
      readonly iconId: number;
    }[];
  };
  /** The `<x14:dataBar>` of a data-bar rule, as its attributes stand. */
  readonly dataBar?: {
    readonly minLength: number;
    readonly maxLength: number;
    readonly showValue: boolean;
    readonly border: boolean;
    readonly gradient: boolean;
    readonly negativeBarColorSameAsPositive: boolean;
    readonly negativeBarBorderColorSameAsPositive: boolean;
    readonly axisPosition: string;
    readonly direction: string;
    /** Its colour children, by element name, as each one is written. */
    readonly colors: Readonly<Record<string, CfExtensionColor>>;
  };
}

/** An `x:CT_Color` of an Excel 2010 rule, as the file writes it. */
export interface CfExtensionColor {
  readonly rgb?: string;
  readonly theme?: number;
  readonly tint?: number;
  readonly indexed?: number;
  readonly auto?: boolean;
}

/** The colour an `x:CT_Color` element says. */
function color(attributes: Located['node']['attributes']): CfExtensionColor {
  const number = (name: string): number | undefined => {
    const given = getAttribute(attributes, name);
    return given === undefined ? undefined : Number(given);
  };
  const rgb = getAttribute(attributes, 'rgb');
  const auto = getAttribute(attributes, 'auto');
  const theme = number('theme');
  const tint = number('tint');
  const indexed = number('indexed');
  return {
    ...(rgb === undefined ? {} : { rgb }),
    ...(theme === undefined ? {} : { theme }),
    ...(tint === undefined ? {} : { tint }),
    ...(indexed === undefined ? {} : { indexed }),
    ...(auto === undefined ? {} : { auto: flag(attributes, 'auto', false) }),
  };
}

/** The colour children a `<x14:dataBar>` may hold, in schema order. */
const BAR_COLORS = [
  'fillColor',
  'borderColor',
  'negativeFillColor',
  'negativeBorderColor',
  'axisColor',
];

/** An attribute read as a flag, as `xsd:boolean` spells one. */
function flag(
  attributes: Located['node']['attributes'],
  name: string,
  fallback: boolean,
): boolean {
  const given = getAttribute(attributes, name);
  if (given === undefined) return fallback;
  return given === '1' || given === 'true';
}

/** What one `<x14:cfRule>` says, read from its children. */
function said(
  markup: string,
  rule: Located,
  id: string | undefined,
  priority: number | undefined,
): CfExtensionRule {
  const type = getAttribute(rule.node.attributes, 'type');
  const cfvo: {
    type: string | undefined;
    value: string | undefined;
    gte: boolean | undefined;
  }[] = [];
  let iconSet: CfExtensionRule['iconSet'];
  let dataBar: CfExtensionRule['dataBar'];
  for (const child of children(rule)) {
    const local = localIn(child, NS_X14);
    if (local !== 'iconSet' && local !== 'dataBar') continue;
    const attributes = child.node.attributes;
    if (local === 'iconSet') {
      const icons: { iconSet: string; iconId: number }[] = [];
      for (const under of children(child)) {
        const name = localIn(under, NS_X14);
        if (name === 'cfIcon')
          icons.push({
            iconSet: getAttribute(under.node.attributes, 'iconSet') ?? '',
            iconId: Number(getAttribute(under.node.attributes, 'iconId') ?? 0),
          });
      }
      iconSet = {
        name: getAttribute(attributes, 'iconSet'),
        reverse: flag(attributes, 'reverse', false),
        showValue: flag(attributes, 'showValue', true),
        custom: flag(attributes, 'custom', false),
        icons,
      };
    } else {
      const colors: Record<string, CfExtensionColor> = {};
      for (const under of children(child)) {
        const name = localIn(under, NS_X14);
        if (name !== undefined && BAR_COLORS.includes(name))
          colors[name] = color(under.node.attributes);
      }
      // The defaults are the schema's (MS-XLSX `CT_DataBar`), which are
      // not all the ones ExcelJS falls back on (apps/docs/migration.md).
      dataBar = {
        minLength: Number(getAttribute(attributes, 'minLength') ?? 10),
        maxLength: Number(getAttribute(attributes, 'maxLength') ?? 90),
        showValue: flag(attributes, 'showValue', true),
        border: flag(attributes, 'border', false),
        gradient: flag(attributes, 'gradient', true),
        negativeBarColorSameAsPositive: flag(
          attributes,
          'negativeBarColorSameAsPositive',
          false,
        ),
        negativeBarBorderColorSameAsPositive: flag(
          attributes,
          'negativeBarBorderColorSameAsPositive',
          true,
        ),
        axisPosition: getAttribute(attributes, 'axisPosition') ?? 'automatic',
        direction: getAttribute(attributes, 'direction') ?? 'context',
        colors,
      };
    }
    for (const under of children(child)) {
      if (localIn(under, NS_X14) !== 'cfvo') continue;
      let value: string | undefined;
      for (const inside of children(under))
        if (localIn(inside, NS_XM) === 'f') value = textOf(markup, inside.node);
      const gte = getAttribute(under.node.attributes, 'gte');
      cfvo.push({
        type: getAttribute(under.node.attributes, 'type'),
        value,
        gte: gte === undefined ? undefined : gte === '1' || gte === 'true',
      });
    }
  }
  return {
    type,
    id,
    priority,
    cfvo,
    ...(iconSet === undefined ? {} : { iconSet }),
    ...(dataBar === undefined ? {} : { dataBar }),
  };
}

/**
 * The text of one element, and whether anything is written inside it
 * besides that text: rewriting such an element from the text alone would
 * lose what xcelljs does not model (an `mc:AlternateContent`, say).
 */
interface Written {
  readonly slot: TextSlot;
  readonly text: string;
  readonly extras: boolean;
}

/** The `<x14:conditionalFormatting>` elements of an `<extLst>`, in file order. */
function formats(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): { root: Located; items: Format[] } {
  const root = enter(bindings, outline(markup, DEPTH));
  const items: Format[] = [];
  for (const ext of children(root))
    for (const group of children(ext)) {
      if (localIn(group, NS_X14) !== 'conditionalFormattings') continue;
      for (const element of children(group)) {
        if (localIn(element, NS_X14) !== 'conditionalFormatting') continue;
        items.push(read(markup, element, group));
      }
    }
  return { root, items };
}

/**
 * What an `<x14:conditionalFormatting>` may hold and xcelljs still knows
 * the whole of, by namespace and local name. Taken from the Excel 2009
 * conditional-formatting schema and from what ExcelJS 4.4.0 writes
 * (`lib/xlsx/xform/sheet/cf-ext/`, read 2026-12-17). Anything else means
 * the element says something xcelljs cannot account for, so removing it
 * would throw that away unseen.
 */
const SHAPE: ReadonlyMap<string, readonly string[]> = new Map([
  [`${NS_X14}|conditionalFormatting`, ['cfRule', 'sqref']],
  [
    `${NS_X14}|cfRule`,
    ['dataBar', 'iconSet', 'colorScale', 'dxf', 'f', 'extLst'],
  ],
  [
    `${NS_X14}|dataBar`,
    [
      'cfvo',
      'fillColor',
      'borderColor',
      'negativeFillColor',
      'negativeBorderColor',
      'axisColor',
    ],
  ],
  [`${NS_X14}|iconSet`, ['cfvo', 'cfIcon']],
  [`${NS_X14}|colorScale`, ['cfvo', 'color']],
  [`${NS_X14}|cfvo`, ['f']],
]);

/**
 * Whether anything that is not one of `inside` sits between `element`'s
 * tags: a comment, a processing instruction, stray text. Those are not
 * elements, so nothing that walks children ever sees them.
 */
function spare(
  markup: string,
  element: Located,
  inside: readonly Located[],
): boolean {
  let at = element.node.open.end;
  for (const child of inside) {
    if (markup.slice(at, child.node.open.start).trim() !== '') return true;
    at = child.node.close.end;
  }
  return markup.slice(at, element.node.close.start).trim() !== '';
}

/**
 * Whether an element carries an attribute of another vocabulary. OOXML
 * is widened by **qualified** attributes (`mc:Ignorable` and the ones
 * it names): every attribute a schema of its own declares is written
 * unqualified, so a prefix that is not a namespace declaration means
 * the element says something this model does not hold.
 */
function qualifiedAttribute(element: Located): boolean {
  return element.node.attributes.some(({ name }) => {
    const colon = name.indexOf(':');
    if (colon === -1 || name === 'xmlns') return false;
    const prefix = name.slice(0, colon);
    // `xmlns:` declares a namespace and `xml:` is XML's own
    // (`xml:space`): neither says anything a format holds.
    if (prefix === 'xmlns' || prefix === 'xml') return false;
    const uri = element.bindings.get(prefix);
    // Excel stamps its own revision ids (`xr:uid`) on what it writes,
    // naming that element and nothing else: one goes out with the
    // element it names, and nothing of the sheet is lost with it.
    return uri === undefined || !REVISION.test(uri);
  });
}

/**
 * Whether an element is spelled in the spreadsheet's own vocabulary,
 * either spelling of it. A differential format is written in that one,
 * so under an `<x14:dxf>` this is what tells an ordinary fill from a
 * vocabulary the file brought with it.
 */
function inMain(element: Located): boolean {
  return (
    localIn(element, NS_MAIN) !== undefined ||
    localIn(element, NS_MAIN_STRICT) !== undefined
  );
}

/** Whether `child` is one the shape of `parent` accounts for. */
function modelled(parent: Located, child: Located): boolean {
  const owner =
    localIn(parent, NS_X14) === undefined
      ? undefined
      : `${NS_X14}|${localIn(parent, NS_X14)!}`;
  // Under anything the map does not name (a colour, an icon), nothing
  // of substance is expected, so a child element is already unmodelled.
  const allowed = owner === undefined ? undefined : SHAPE.get(owner);
  if (allowed === undefined) return false;
  const local = localIn(child, NS_X14) ?? localIn(child, NS_XM);
  return local !== undefined && allowed.includes(local);
}

/** The cells and thresholds of one element: its own `<xm:sqref>`, its rules' `<xm:f>`. */
function read(markup: string, element: Located, group: Located): Format {
  let sqref: Written | undefined;
  const formulas: Written[] = [];
  const rules: Rule[] = [];
  let unmodelled = false;
  const inside: boolean[] = [];
  // `within` is the rule a find sits in, or `undefined` for the element
  // itself. Taking one rule out answers only for what is inside it;
  // taking the format whole answers for all of it.
  const found = (within: number | undefined): void => {
    if (within === undefined) unmodelled = true;
    else inside[within] = true;
  };
  const walk = (
    parent: Located,
    within: number | undefined,
    inDxf = false,
  ): void => {
    const inRule = within !== undefined;
    const kids = children(parent);
    // A comment or stray text is lost whatever it sits among, inside a
    // `<x14:dxf>` as much as beside a rule.
    if (spare(markup, parent, kids)) found(within);
    for (const child of kids) {
      const rule = !inRule && localIn(child, NS_X14) === 'cfRule';
      // A rule's own attributes and children answer for **that rule**,
      // not for the element it sits in: cutting the rule out carries
      // them away with it, and leaving it in leaves them where they
      // were. Its number is therefore worked out before either check.
      const mine = rule ? rules.length : within;
      // A `<x14:dxf>` holds an ordinary differential format — fonts,
      // fills, borders, number formats of the main namespace — which
      // the sheet does not have to model to know what it is. That is
      // only true of the main namespace, though: anything else under a
      // dxf is a vocabulary of its own, and losing it would be losing
      // what the file says.
      if (inDxf ? !inMain(child) : !modelled(parent, child)) found(mine);
      if (qualifiedAttribute(child)) found(mine);
      const xm = localIn(child, NS_XM);
      if (!inRule && xm === 'sqref') {
        sqref ??= written(markup, child);
        continue;
      }
      if (inRule && xm === 'f') {
        const text = written(markup, child);
        if (text.extras) found(within);
        formulas.push(text);
        continue;
      }
      if (rule) {
        const spelled = getAttribute(child.node.attributes, 'priority');
        const id = getAttribute(child.node.attributes, 'id');
        const priority = spelled === undefined ? undefined : Number(spelled);
        rules.push({
          id,
          priority,
          open: child.node.open,
          at: child,
          // Filled in once its own subtree has been walked.
          unmodelled: false,
          said: said(markup, child, id, priority),
        });
      }
      walk(child, mine, inDxf || localIn(child, NS_X14) === 'dxf');
    }
  };
  walk(element, undefined);
  const scoped = rules.map((rule, at) => ({
    ...rule,
    unmodelled: inside[at] === true,
  }));
  return {
    element,
    group,
    // The element between the wrappers and its rules says something of
    // another vocabulary too.
    unmodelled: unmodelled || qualifiedAttribute(element),
    sqref,
    ranges: rangesOf(sqref?.text),
    readable: sqref !== undefined && readableSqref(sqref.text),
    formulas,
    rules: scoped,
  };
}

/** What an element says, and whether it says anything xcelljs cannot write again. */
function written(markup: string, element: Located): Written {
  return {
    slot: slotOf(markup, element.node, 0),
    text: textOf(markup, element.node),
    // Anything but text between the tags (an element, a comment, CDATA)
    // is written here and could not be written again from the text.
    extras: markup
      .slice(element.node.open.end, element.node.close.start)
      .includes('<'),
  };
}

/** Where the element would land, or `undefined` when the edit leaves it alone. */
function moved(
  item: Format,
  edit: AxisEdit,
  scope: ShiftScope,
): RuleArea[] | undefined {
  return shiftRule(
    { ranges: item.ranges, formulas: item.formulas.map(({ text }) => text) },
    edit,
    scope,
  );
}

/**
 * Why the Excel 2010 conditional formats of an `<extLst>` cannot follow an
 * edit, as a phrase to name the sheet with, or `undefined`. Nothing is
 * changed.
 */
export function cfExtensionsRefusal(
  markup: string,
  edit: AxisEdit,
  scope: ShiftScope,
  bindings: ReadonlyMap<string, string>,
  next = 1,
): string | undefined {
  let taken = 0;
  let going = 0;
  const all = formats(markup, bindings).items;
  for (const item of all) {
    if (!item.readable)
      return 'the cells of an Excel 2010 conditional format (x14) cannot be read';
    let pieces: RuleArea[] | undefined;
    const refusal = refusalOf(() => (pieces = moved(item, edit, scope)));
    if (refusal) return refusal;
    // A format whose cells come to read different things splits in
    // place, each piece a format of its own, and every rule of it goes
    // into every piece with a number of its own (Excel 16.115,
    // 2026-11-20). Among several rules, one writing no number is a 2007
    // rule's twin, which the piece would name a second time under the
    // same id: xcelljs has not measured what Excel does with that.
    if (
      pieces &&
      pieces.length > 1 &&
      item.rules.length > 1 &&
      item.rules.some(({ priority }) => priority === undefined)
    )
      return `the Excel 2010 conditional format (x14) over ${sqrefOf(item.ranges)} would split, which a rule of it written beside a 2007 rule cannot do yet`;
    // Its cells and thresholds are written again from the text xcelljs
    // read of them, which anything else written there would not survive.
    // Every piece writes its own, so every one of them is read.
    if (pieces && pieces.length === 0) going++;
    if (
      pieces &&
      (pieces.length === 0
        ? lost(item, undefined)
        : pieces.some((piece) => lost(item, piece)))
    )
      return `the Excel 2010 conditional format (x14) over ${sqrefOf(item.ranges)} holds elements xcelljs does not model, which the edit would lose`;
    // Every piece after the first takes a number for each rule writing
    // one of its own, and a priority is written as an `xsd:int`
    // (MS-XLSX `CT_CfRule`): a sheet whose numbers reach that far has
    // none left to give, and xcelljs does not renumber the sheet to
    // make room.
    // A format the edit takes away writes nothing and gives nothing
    // back: the numbers it had are not handed out again.
    if (pieces && pieces.length > 1)
      taken +=
        (pieces.length - 1) *
        item.rules.filter(({ priority }) => priority !== undefined).length;
  }
  if (taken > 0 && next + taken - 1 > MAX_PRIORITY)
    return 'an Excel 2010 conditional format (x14) of it would split, and the numbers a piece takes would pass the highest a rule can be given';
  // With the last of them gone the wrappers go too, and what they hold
  // beside the elements would go unsaid.
  if (going > 0 && going === all.length && cfWrapperHoldings(markup, bindings))
    return 'the last Excel 2010 conditional format (x14) would go, taking with it what the sheet keeps beside it, which xcelljs does not model';
  return undefined;
}

/**
 * Whether moving the format would take something written inside its cells
 * or thresholds with it: the element goes whole, or a part of it is
 * written again with a value of its own that leaves no room for it.
 */
function lost(item: Format, to: RuleArea | undefined): boolean {
  const parts = [item.sqref, ...item.formulas];
  // Going whole, it takes everything it holds — what the model does not
  // account for among it — so that counts here and not in a move, where
  // the element is written again as it stands.
  if (!to)
    return (
      item.unmodelled ||
      item.rules.some(({ unmodelled }) => unmodelled) ||
      parts.some((part) => part?.extras === true)
    );
  const values = [sqrefOf(to.ranges), ...to.formulas];
  return parts.some(
    (part, i) => part?.extras === true && part.text !== values[i],
  );
}

/**
 * The `<extLst>` with everything xcelljs moves of its Excel 2010
 * conditional formats blanked out, so what is left can be searched for
 * cells that would stay where they were written (sparklines, Excel 2010
 * data validations, anything unknown).
 */
export function cfExtensionsRest(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): string {
  const edits: Edit[] = [];
  for (const item of formats(markup, bindings).items) {
    if (item.sqref)
      edits.push({
        start: item.sqref.slot.start,
        end: item.sqref.slot.end,
        text: '',
      });
    for (const { slot } of item.formulas)
      edits.push({ start: slot.start, end: slot.end, text: '' });
  }
  return splice(markup, edits);
}

/**
 * The `<extLst>` with each Excel 2010 conditional format moved, or `''`
 * when nothing is left in it. An element whose cells all go is removed, as
 * Excel removes it, and so is a wrapper its last child leaves — unless
 * something else is written in it or on it, which is kept (as in
 * {@link shiftSqrefs}). Check with {@link cfExtensionsRefusal} first.
 */
export function shiftCfExtensions(
  markup: string,
  edit: AxisEdit,
  scope: ShiftScope,
  bindings: ReadonlyMap<string, string>,
  takePriority: () => number = () => 1,
): string {
  const edits: Edit[] = [];
  const added = new Map<number, string>();
  let removed = false;
  for (const item of formats(markup, bindings).items) {
    const pieces = moved(item, edit, scope);
    if (!pieces) continue;
    const { node } = item.element;
    if (pieces.length === 0) {
      removed = true;
      edits.push({ start: node.open.start, end: node.close.end, text: '' });
      continue;
    }
    const { ranges, formulas } = pieces[0]!;
    const sqref = sqrefOf(ranges);
    if (item.sqref && item.sqref.text !== sqref)
      edits.push(fillSlot(item.sqref.slot, sqref));
    item.formulas.forEach(({ slot, text }, i) => {
      const formula = formulas[i]!;
      if (formula !== text) edits.push(fillSlot(slot, formula));
    });
    // The other pieces are formats of their own, written after the ones
    // of their wrapper, naming the same rules and numbering each of them
    // anew, as Excel writes them.
    for (const piece of pieces.slice(1)) {
      const { start } = item.group.node.close;
      added.set(
        start,
        (added.get(start) ?? '') + split(markup, item, piece, takePriority),
      );
    }
  }
  for (const [start, text] of added) edits.push({ start, end: start, text });
  const left = splice(markup, edits);
  return removed ? prune(left, bindings) : left;
}

/** The markup of one piece of a format that split: its cells and what it reads. */
function split(
  markup: string,
  item: Format,
  piece: RuleArea,
  takePriority: () => number,
): string {
  const { open, close } = item.element.node;
  const at = (edit: Edit): Edit => ({
    ...edit,
    start: edit.start - open.start,
    end: edit.end - open.start,
  });
  const edits: Edit[] = [at(fillSlot(item.sqref!.slot, sqrefOf(piece.ranges)))];
  // The numbers are handed out lowest first, so the rules take them in
  // the order their own numbers put them in — the order they apply in,
  // which the piece keeps however they are written down. Excel keeps it
  // too, writing them over again in that order (Excel 16.115,
  // 2026-11-20); xcelljs leaves them where they were written.
  const numbered = item.rules
    .filter(
      (rule): rule is Rule & { priority: number } =>
        rule.priority !== undefined,
    )
    .sort((a, b) => a.priority - b.priority);
  for (const rule of numbered)
    edits.push(
      at(retag(markup, rule.open, [['priority', String(takePriority())]])),
    );
  item.formulas.forEach(({ slot, text }, i) => {
    const formula = piece.formulas[i]!;
    if (formula !== text) edits.push(at(fillSlot(slot, formula)));
  });
  return splice(markup.slice(open.start, close.end), edits);
}

/** The extension a 2007 rule names its Excel 2010 twin in. */
const ID_EXT = '{b025f937-c7b1-47d3-b67f-a62eff666e3e}';

/**
 * Where a 2007 `<cfRule>` names its Excel 2010 twin, and the `id` it names
 * (an `<x14:id>` in its own `<extLst>`), or `undefined` when it has none.
 * `rule` is the element's markup alone, and the slot counts from its start.
 */
export function twinId(
  rule: string,
  bindings: ReadonlyMap<string, string>,
): { slot: TextSlot; id: string } | undefined {
  for (const list of children(enter(bindings, outline(rule, 4))))
    for (const ext of children(list)) {
      const uri = getAttribute(ext.node.attributes, 'uri');
      if (uri?.toLowerCase() !== ID_EXT) continue;
      for (const child of children(ext))
        if (localIn(child, NS_X14) === 'id')
          return {
            slot: slotOf(rule, child.node, 0),
            id: textOf(rule, child.node),
          };
    }
  return undefined;
}

/**
 * Whether the `<extLst>` holds an Excel 2010 conditional format that
 * {@link cfExtensionList} does not list: one written under markup xcelljs
 * does not read, a markup compatibility wrapper (`mc:AlternateContent`)
 * say, which an edit of its cells would leave where it was written.
 */
export function cfExtensionsHidden(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): boolean {
  let found = 0;
  let many = false;
  const count = (element: Located): void => {
    if (localIn(element, NS_X14) === 'conditionalFormatting') {
      found++;
      // One writing its cells twice (the branches of a wrapper, say)
      // would have only the first written again.
      if (cellsIn(element, false) > 1) many = true;
      return;
    }
    for (const child of children(element)) count(child);
  };
  count(enter(bindings, outline(markup, Number.MAX_SAFE_INTEGER)));
  return many || found > formats(markup, bindings).items.length;
}

/** How many `<xm:sqref>` a format writes, however deep they are written. */
function cellsIn(element: Located, inRule: boolean): number {
  let count = 0;
  for (const child of children(element)) {
    const rule = inRule || localIn(child, NS_X14) === 'cfRule';
    if (!rule && localIn(child, NS_XM) === 'sqref') count++;
    else count += cellsIn(child, rule);
  }
  return count;
}

/** One Excel 2010 conditional format, as the sheet's `<extLst>` holds it. */
export interface CfExtension {
  readonly ranges: readonly CellRange[];
  readonly formulas: readonly string[];
  /** The `id` of each `<x14:cfRule>`, which its 2007 twin names in its `<x14:id>`. */
  readonly ids: readonly (string | undefined)[];
  /** The `priority` of each rule, where one is written. */
  readonly priorities: readonly (number | undefined)[];
  /** Whether its cells can be read, so it can be copied. */
  readonly readable: boolean;
  /** Whether it holds markup xcelljs could not write again. */
  readonly extras: boolean;
  /**
   * Whether it says something the modelled shape does not account for —
   * an element of markup xcelljs does not know. Only the paths that take
   * a format **whole** read this: an edit writes the element back as it
   * stands, so it loses nothing there.
   */
  readonly unaccounted: boolean;
  /**
   * The same, rule by rule, for what sits **inside** each one. Taking a
   * single rule out reads this; what the element says around its rules
   * stays where it is, so it does not count here.
   */
  readonly ruleUnaccounted: readonly boolean[];
  /** Whether its cells alone hold such markup, which writing them again would lose. */
  readonly sqrefExtras: boolean;
  /** What each rule says, in file order. */
  readonly rules: readonly CfExtensionRule[];
}

/**
 * What the wrappers around the sheet's Excel 2010 conditional formats
 * hold besides those formats — a comment, CDATA, an element of markup
 * xcelljs does not model — counting from the `<x14:conditionalFormattings>`
 * out to the `<extLst>`. Taking the last format away empties those
 * wrappers, and Excel does not keep an empty one: a file written with a
 * `<x14:conditionalFormattings>` holding only a comment came back
 * changed (16.115.2, measured 2026-12-17). So what they hold is what
 * removing the last format would lose.
 */
export function cfWrapperHoldings(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): boolean {
  const root = enter(bindings, outline(markup, DEPTH));
  const exts = children(root);
  // `<extLst>` only goes when the conditional formats' `<ext>` is the
  // one it holds; beside another (a sparkline group) it stays, and what
  // it holds beside the elements stays with it.
  if (exts.length === 1 && (spare(markup, root, exts) || !bare(root)))
    return true;
  for (const ext of exts) {
    const groups = children(ext);
    if (getAttribute(ext.node.attributes, 'uri')?.toLowerCase() !== CF_EXT)
      continue;
    if (spare(markup, ext, groups) || !bare(ext, ['uri'])) return true;
    for (const group of groups)
      if (
        localIn(group, NS_X14) === 'conditionalFormattings' &&
        (spare(markup, group, children(group)) || !bare(group))
      )
        return true;
  }
  return false;
}

/** The sheet's Excel 2010 conditional formats, in file order. */
export function cfExtensionList(
  markup: string,
  bindings: ReadonlyMap<string, string>,
): CfExtension[] {
  return formats(markup, bindings).items.map((item) => ({
    ranges: item.ranges,
    formulas: item.formulas.map(({ text }) => text),
    ids: item.rules.map(({ id }) => id),
    priorities: item.rules.map(({ priority }) => priority),
    readable: item.readable,
    extras:
      item.sqref?.extras === true || item.formulas.some(({ extras }) => extras),
    unaccounted:
      item.unmodelled || item.rules.some(({ unmodelled }) => unmodelled),
    ruleUnaccounted: item.rules.map(({ unmodelled }) => unmodelled),
    sqrefExtras: item.sqref?.extras === true,
    rules: item.rules.map(({ said: what }) => what),
  }));
}

/** A copy of the Excel 2010 conditional format at `at`, as Excel's paste makes one. */
export interface CfExtensionCopy {
  /** Which format of {@link cfExtensionList} it copies. */
  readonly at: number;
  /** The `id` each of its rules takes, new to the sheet. */
  readonly ids: readonly string[];
  /** The `priority` each takes, `undefined` where none is written. */
  readonly priorities: readonly (number | undefined)[];
  readonly ranges: readonly CellRange[];
  readonly dRow: number;
  readonly dCol: number;
}

/** What copying rows or columns does to the Excel 2010 conditional formats. */
export interface CfExtensionCopies {
  /** New cells for the format at this index, which a copy beside it joined. */
  readonly sqrefs: ReadonlyMap<number, readonly CellRange[]>;
  /** A new `priority` for each rule of the format at this index, `undefined` to leave it. */
  readonly priorities: ReadonlyMap<number, readonly (number | undefined)[]>;
  readonly copies: readonly CfExtensionCopy[];
}

/**
 * The `<extLst>` with the formats of `changes` renumbered, widened and
 * copied: each copy is a format of its own, written after the others of
 * its `<x14:conditionalFormattings>` as Excel writes one, with rules named
 * anew and thresholds reading from the new place. Everything else of the
 * copied format is written again as it stands, so check that it holds
 * nothing xcelljs cannot write ({@link CfExtension.extras}) first.
 */
export function copyCfExtensions(
  markup: string,
  changes: CfExtensionCopies,
  bindings: ReadonlyMap<string, string>,
): string {
  const { items } = formats(markup, bindings);
  const edits: Edit[] = [];
  const added = new Map<number, string>();
  items.forEach((item, at) => {
    const ranges = changes.sqrefs.get(at);
    const sqref = ranges && sqrefOf(ranges);
    if (item.sqref && sqref !== undefined && sqref !== item.sqref.text)
      edits.push(fillSlot(item.sqref.slot, sqref));
    const priorities = changes.priorities.get(at);
    if (priorities)
      item.rules.forEach((rule, i) => {
        const priority = priorities[i];
        if (priority !== undefined && priority !== rule.priority)
          edits.push(
            retag(markup, rule.open, [['priority', String(priority)]]),
          );
      });
  });
  for (const copy of changes.copies) {
    const item = items[copy.at]!;
    const { start } = item.group.node.close;
    added.set(start, (added.get(start) ?? '') + cloned(markup, item, copy));
  }
  for (const [start, text] of added) edits.push({ start, end: start, text });
  return splice(markup, edits);
}

/** The markup of one copy: the format as it stands, named and moved anew. */
function cloned(markup: string, item: Format, copy: CfExtensionCopy): string {
  const { open, close } = item.element.node;
  const at = (edit: Edit): Edit => ({
    ...edit,
    start: edit.start - open.start,
    end: edit.end - open.start,
  });
  // Only a format whose cells were read is ever copied, so it has one.
  const edits: Edit[] = [at(fillSlot(item.sqref!.slot, sqrefOf(copy.ranges)))];
  item.rules.forEach((rule, i) => {
    const priority = copy.priorities[i];
    edits.push(
      at(
        retag(markup, rule.open, [
          ['id', copy.ids[i]!],
          ...(priority === undefined
            ? []
            : ([['priority', String(priority)]] as const)),
        ]),
      ),
    );
  });
  for (const { slot, text } of item.formulas) {
    const moved = wrapFormula(text, copy.dRow, copy.dCol);
    if (moved !== text) edits.push(at(fillSlot(slot, moved)));
  }
  return splice(markup.slice(open.start, close.end), edits);
}

/** The edit setting attributes on a start tag, the rest of it as written. */
function retag(
  markup: string,
  open: { start: number; end: number },
  values: readonly (readonly [string, string])[],
): Edit {
  return {
    start: open.start,
    end: open.end,
    text: editTag(markup.slice(open.start, open.end), values),
  };
}

/**
 * The `<extLst>` with the cells of the Excel 2010 conditional formats of
 * `changes` written again, each by its place in {@link cfExtensionList};
 * one left with no cells is removed, and with it the wrappers it empties
 * (as in {@link shiftCfExtensions}).
 */
export function shrinkCfExtensions(
  markup: string,
  changes: ReadonlyMap<number, readonly CellRange[]>,
  bindings: ReadonlyMap<string, string>,
  drops: ReadonlyMap<number, readonly number[]> = new Map(),
): string {
  const edits: Edit[] = [];
  let removed = false;
  formats(markup, bindings).items.forEach((item, at) => {
    // Rules cut one by one: the element stays, cells and all, and the
    // rules left keep the numbers and ids they were written with.
    for (const which of drops.get(at) ?? [])
      edits.push(removal(item.rules[which]!.at));
    const ranges = changes.get(at);
    if (!ranges) return;
    if (ranges.length === 0) {
      removed = true;
      edits.push(removal(item.element));
      return;
    }
    // Cells left to write means cells were read: it has a `<xm:sqref>`.
    edits.push(fillSlot(item.sqref!.slot, sqrefOf(ranges)));
  });
  const left = splice(markup, edits);
  return removed ? prune(left, bindings) : left;
}

/** The extension Excel keeps its 2010 conditional formats in. */
const CF_EXT = '{78c0d931-6437-407d-a8ee-f0aad7539e65}';

/**
 * The `<extLst>` with every wrapper its last conditional format (or
 * whatever else `kept` names the wrapper and the `<ext>` of) left empty
 * removed, down to the `<extLst>` itself (`''`). A wrapper holding
 * anything else, or carrying an attribute of its own, is kept all the same
 * (as in {@link shiftSqrefs}): Excel removes it, but preserving what
 * xcelljs does not model comes first.
 */
export function prune(
  markup: string,
  bindings: ReadonlyMap<string, string>,
  kept: {
    readonly local: string;
    readonly uri: string;
    /** Attributes of the wrapper that say nothing once it is empty. */
    readonly attributes?: readonly string[];
  } = {
    local: 'conditionalFormattings',
    uri: CF_EXT,
  },
): string {
  // One pass empties the `<x14:conditionalFormattings>` (say), the next its
  // `<ext>`, the last the `<extLst>` itself; each one takes something out,
  // so there is always a last.
  for (;;) {
    const root = enter(bindings, outline(markup, 3));
    const exts = children(root);
    if (exts.length === 0) return bare(root) ? '' : markup;
    const edits: Edit[] = [];
    for (const ext of exts) {
      const groups = children(ext);
      if (groups.length === 0) {
        const uri = getAttribute(ext.node.attributes, 'uri');
        if (uri?.toLowerCase() === kept.uri && bare(ext, ['uri']))
          edits.push(removal(ext));
        continue;
      }
      for (const group of groups)
        if (
          localIn(group, NS_X14) === kept.local &&
          group.node.children.length === 0 &&
          bare(group, kept.attributes)
        )
          edits.push(removal(group));
    }
    if (edits.length === 0) return markup;
    markup = splice(markup, edits);
  }
}

/** The edit taking an element out. */
export function removal(element: Located): Edit {
  const { node } = element;
  return { start: node.open.start, end: node.close.end, text: '' };
}

/** Whether an element carries no attribute of its own beyond `allowed`. */
function bare(element: Located, allowed: readonly string[] = []): boolean {
  return element.node.attributes.every(({ name }) => {
    if (name === 'xmlns' || name.startsWith('xmlns:')) return true;
    if (allowed.includes(name)) return true;
    const colon = name.indexOf(':');
    if (colon === -1) return false;
    const prefix = name.slice(0, colon);
    // What `qualifiedAttribute` lets through for a rule goes here too,
    // so the wrapper that is pruned and the wrapper that is refused are
    // told apart by one rule and never disagree.
    if (prefix === 'xml') return true;
    const uri = element.bindings.get(prefix);
    return uri !== undefined && REVISION.test(uri);
  });
}

/** The `uri` Excel writes on the `<ext>` that holds the 2010 rules. */
const CF_EXT_URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';

/** One Excel 2010 rule to write, as its markup and the cells it is on. */
export interface NewCfExtension {
  /** The `<x14:cfRule …>…</x14:cfRule>` to write, `x14`-prefixed. */
  readonly rule: string;
  readonly ranges: readonly CellRange[];
}

/**
 * The sheet's `<extLst>` with `added` written into it: each becomes an
 * `<x14:conditionalFormatting>` of its own, in the
 * `<x14:conditionalFormattings>` Excel keeps them in — made, with the
 * `<ext>` around it, where the sheet has none. `markup` is the sheet's
 * `<extLst>` as it stands, or `undefined` where it has none.
 *
 * Every element written here declares the prefixes it uses, so what it
 * says does not depend on what the element it lands in was written
 * with; the `<extLst>` and `<ext>` are the sheet's own elements and are
 * spelled the way the sheet spells them.
 */
export function addCfExtensions(
  markup: string | undefined,
  added: readonly NewCfExtension[],
  ns: Spelling,
): string {
  const written = added
    .map(
      ({ rule, ranges }) =>
        `<x14:conditionalFormatting xmlns:x14="${NS_X14}" xmlns:xm="${NS_XM}">` +
        `${rule}<xm:sqref>${sqrefOf(ranges)}</xm:sqref>` +
        '</x14:conditionalFormatting>',
    )
    .join('');
  const group =
    `<x14:conditionalFormattings xmlns:x14="${NS_X14}">${written}` +
    '</x14:conditionalFormattings>';
  const ext = (body: string) =>
    `<${ns.qualify('ext')} uri="${CF_EXT_URI}">${body}</${ns.qualify('ext')}>`;
  if (markup === undefined)
    return `<${ns.qualify('extLst')}>${ext(group)}</${ns.qualify('extLst')}>`;
  // The group Excel keeps them in, if the sheet already has one: the
  // new ones go at its end, where Excel writes a new rule.
  const root = enter(ns.bindings, outline(markup, DEPTH));
  for (const one of children(root))
    for (const held of children(one))
      if (localIn(held, NS_X14) === 'conditionalFormattings') {
        const { open, close, name } = held.node;
        // One written as a single tag is opened: nothing can go inside
        // `<x14:conditionalFormattings/>` as it stands.
        if (close.start === open.start)
          return splice(markup, [
            {
              start: open.start,
              end: open.end,
              text: `${markup.slice(open.start, open.end - 2)}>${written}</${name}>`,
            },
          ]);
        return splice(markup, [
          { start: close.start, end: close.start, text: written },
        ]);
      }
  // An `<extLst>` of other things: the group goes in an `<ext>` of its
  // own, after them, as Excel writes one. One written as a single tag
  // (`<extLst/>`) is opened first; nothing can go inside it as it is.
  const node = outline(markup, 0);
  if (node.close.start === node.open.start)
    // Opened as it was written, so what it says of itself stays.
    return splice(markup, [
      {
        start: node.open.start,
        end: node.open.end,
        text:
          `${markup.slice(node.open.start, node.open.end - 2)}>` +
          `${ext(group)}</${node.name}>`,
      },
    ]);
  const { start } = node.close;
  return splice(markup, [{ start, end: start, text: ext(group) }]);
}
