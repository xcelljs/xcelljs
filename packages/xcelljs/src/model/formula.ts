import { XcellError } from '../util/errors';

/**
 * Formula text as Excel stores it and as it shows it. Excel writes functions
 * newer than the 2007 file format with a prefix (`_xlfn.XLOOKUP`,
 * `_xlfn._xlws.FILTER`), LET and LAMBDA names with `_xlpm.`, the spill
 * operator `A1#` as `_xlfn.ANCHORARRAY(A1)` and implicit intersection `@x`
 * as `_xlfn.SINGLE(x)`; without them a newer Excel shows `#NAME?` or an
 * unexpected `@`. Nothing is calculated.
 */

/**
 * Functions stored with a prefix, by name: [MS-XLSX] 2.2.2 "Functions"
 * (the future-function list, updated 2024-04-16,
 * https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/5d1b6d44-6fc1-4ecd-8fef-0b27406cc2bf),
 * plus ANCHORARRAY, ARRAYTOTEXT, IMAGE, SINGLE, VALUETOTEXT and XMATCH from
 * XlsxWriter's list of functions Excel writes with `_xlfn.`
 * (https://xlsxwriter.readthedocs.io/working_with_formulas.html, read
 * 2026-11-11). Functions in neither source are written as given.
 */
const XLFN = new Set(
  (
    'ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST ' +
    'BINOM.DIST.RANGE BINOM.INV BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW ' +
    'CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST ' +
    'CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P ' +
    'COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST ' +
    'F.DIST.RT F.INV F.INV.RT F.TEST FIELDVALUE FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS ' +
    'FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT ' +
    'GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH ' +
    'IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOMITTED ISOWEEKNUM LAMBDA LET ' +
    'LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST ' +
    'NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC ' +
    'PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI POISSON.DIST PQSOURCE PYTHON_STR PYTHON_TYPE ' +
    'PYTHON_TYPENAME QUARTILE.EXC QUARTILE.INC QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REDUCE RRI ' +
    'SCAN SEC SECH SEQUENCE SHEET SHEETS SINGLE SKEW.P SORTBY STDEV.P STDEV.S SWITCH T.DIST ' +
    'T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL ' +
    'TOROW UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS ' +
    'WRAPROWS XLOOKUP XMATCH XOR Z.TEST'
  ).split(' '),
);
/** Worksheet-only functions, stored as `_xlfn._xlws.NAME`. */
const XLWS = new Set(['FILTER', 'PY', 'SORT']);

/**
 * Functions that return arrays Excel spills: a formula using one is written
 * as a dynamic array formula unless told otherwise (XlsxWriter's list of
 * dynamic array functions, without ANCHORARRAY and SINGLE).
 */
const DYNAMIC = new Set(
  (
    'BYCOL BYROW CHOOSECOLS CHOOSEROWS DROP EXPAND FILTER HSTACK LAMBDA MAKEARRAY MAP RANDARRAY ' +
    'REDUCE SCAN SEQUENCE SORT SORTBY SWITCH TAKE TEXTSPLIT TOCOL TOROW UNIQUE VSTACK WRAPCOLS ' +
    'WRAPROWS XLOOKUP'
  ).split(' '),
);

/** The prefix a function is stored with, or `''`. */
function prefixOf(name: string): string {
  return XLWS.has(name) ? '_xlfn._xlws.' : XLFN.has(name) ? '_xlfn.' : '';
}

const PREFIXES = /^(?:_xlfn\.|_xlws\.)+/i;
const PARAMETER = /^_xlpm\./i;

type TokenKind =
  | 'string'
  | 'error'
  | 'word'
  | 'bracket'
  | 'open'
  | 'close'
  | 'separator'
  | 'operator'
  | 'at'
  | 'spill'
  | 'space';

/** A piece of formula text, with where it sits. */
export interface Token {
  readonly kind: TokenKind;
  readonly text: string;
  readonly start: number;
  readonly end: number;
}

const WORD = /[\p{L}\p{N}_.\\$:!?]/u;

/**
 * Splits formula text into tokens: strings (`"a""b"`), error literals,
 * words (references, names, numbers, function names, `'Sheet 1'!A1`),
 * bracketed parts (structured references, `[1]` workbook indexes),
 * parentheses and braces, separators, operators, `@`, the spill `#` and
 * spaces. Joining the tokens' text gives the formula back.
 */
export function tokenize(formula: string): Token[] {
  const tokens: Token[] = [];
  let i = 0;
  const push = (kind: TokenKind, start: number) =>
    tokens.push({ kind, text: formula.slice(start, i), start, end: i });
  const unclosed = (what: string) => {
    throw new XcellError(`formula has an unclosed ${what}: ${formula}`);
  };
  while (i < formula.length) {
    const start = i;
    const ch = formula[i]!;
    if (ch === '"') {
      i++;
      for (;;) {
        if (i >= formula.length) unclosed('string');
        if (formula[i] === '"') {
          if (formula[i + 1] === '"') i += 2;
          else break;
        } else i++;
      }
      i++;
      push('string', start);
    } else if (ch === '#') {
      const previous = tokens[tokens.length - 1];
      const operand =
        previous && (previous.kind === 'word' || previous.kind === 'bracket');
      if (operand && !/[A-Za-z]/.test(formula[i + 1] ?? '')) {
        i++;
        push('spill', start);
      } else {
        i++;
        while (i < formula.length && /[A-Za-z0-9/_.]/.test(formula[i]!)) i++;
        if (formula[i] === '!' || formula[i] === '?') i++;
        push('error', start);
      }
    } else if (ch === '[') {
      bracket();
      push('bracket', start);
    } else if (ch === "'" || WORD.test(ch)) {
      word();
      push('word', start);
    } else if (ch === '(' || ch === '{') {
      i++;
      push('open', start);
    } else if (ch === ')' || ch === '}') {
      i++;
      push('close', start);
    } else if (ch === ',' || ch === ';') {
      i++;
      push('separator', start);
    } else if (ch === '@') {
      i++;
      push('at', start);
    } else if (/\s/.test(ch)) {
      while (i < formula.length && /\s/.test(formula[i]!)) i++;
      push('space', start);
    } else {
      i++;
      if (
        (ch === '<' || ch === '>') &&
        (formula[i] === '=' || (ch === '<' && formula[i] === '>'))
      )
        i++;
      push('operator', start);
    }
  }
  return tokens;

  /** A bracketed part, brackets nested, `'` escaping the next character. */
  function bracket(): void {
    let depth = 0;
    do {
      if (i >= formula.length) unclosed('bracket');
      const ch = formula[i]!;
      if (ch === "'") i++;
      else if (ch === '[') depth++;
      else if (ch === ']') depth--;
      i++;
    } while (depth > 0);
    // A table name or `[1]` workbook index runs on into the rest of the word.
    if (i < formula.length && (formula[i] === "'" || WORD.test(formula[i]!)))
      word();
  }

  /** A word: quoted sheet names, letters, digits, `.`, `$`, `:`, `!`, `[…]` parts and exponents. */
  function word(): void {
    while (i < formula.length) {
      const ch = formula[i]!;
      if (ch === "'") {
        i++;
        for (;;) {
          if (i >= formula.length) unclosed('quoted name');
          if (formula[i] === "'") {
            if (formula[i + 1] === "'") i += 2;
            else break;
          } else i++;
        }
        i++;
      } else if (ch === '[') {
        bracket();
        return;
      } else if (WORD.test(ch)) {
        i++;
        // 1E+10: the sign belongs to the number.
        if (
          (ch === 'E' || ch === 'e') &&
          (formula[i] === '+' || formula[i] === '-') &&
          /\d/.test(formula[i + 1] ?? '') &&
          /^\d[\d.]*[Ee]$/.test(currentWord())
        )
          i++;
      } else return;
    }
  }

  function currentWord(): string {
    let s = i;
    while (s > 0 && WORD.test(formula[s - 1]!)) s--;
    return formula.slice(s, i);
  }
}

interface Call {
  /** Index of the name token, of `(` and of `)`. */
  readonly name: number;
  readonly open: number;
  readonly close: number;
  /** Token index ranges of the arguments, `)` exclusive. */
  readonly args: readonly (readonly [number, number])[];
}

/** Function calls: a word right before `(`, with its matching `)` and arguments. */
function calls(tokens: readonly Token[], formula: string): Map<number, Call> {
  const found = new Map<number, Call>();
  const stack: {
    open: number;
    name: number | undefined;
    args: [number, number][];
    from: number;
  }[] = [];
  tokens.forEach((token, i) => {
    if (token.kind === 'open') {
      const previous = tokens[i - 1];
      const isCall = token.text === '(' && previous?.kind === 'word';
      stack.push({
        open: i,
        name: isCall ? i - 1 : undefined,
        args: [],
        from: i + 1,
      });
    } else if (token.kind === 'separator' && stack.length > 0) {
      const frame = stack[stack.length - 1]!;
      frame.args.push([frame.from, i]);
      frame.from = i + 1;
    } else if (token.kind === 'close') {
      const frame = stack.pop();
      if (!frame)
        throw new XcellError(
          `formula has an unmatched ${token.text}: ${formula}`,
        );
      frame.args.push([frame.from, i]);
      if (frame.name !== undefined)
        found.set(frame.name, {
          name: frame.name,
          open: frame.open,
          close: i,
          args: frame.args,
        });
    }
  });
  if (stack.length > 0)
    throw new XcellError(`formula has an unclosed parenthesis: ${formula}`);
  return found;
}

/** The single word an argument consists of (spaces aside), if it is one. */
function soleWord(
  tokens: readonly Token[],
  [from, to]: readonly [number, number],
): number | undefined {
  let found: number | undefined;
  for (let i = from; i < to; i++) {
    if (tokens[i]!.kind === 'space') continue;
    if (tokens[i]!.kind !== 'word' || found !== undefined) return undefined;
    found = i;
  }
  return found;
}

/** Whether tokens [from, to) are one function call (spaces aside). */
function isOneCall(
  tokens: readonly Token[],
  found: ReadonlyMap<number, Call>,
  from: number,
  to: number,
): boolean {
  while (from < to && tokens[from]!.kind === 'space') from++;
  while (to > from && tokens[to - 1]!.kind === 'space') to--;
  const call = found.get(from);
  return call !== undefined && call.close === to - 1;
}

const bare = (text: string) => text.replace(PARAMETER, '').toUpperCase();

/**
 * The tokens that are LET or LAMBDA names (where declared and where used),
 * judged by scope: a LET name from the argument after it to the end of the
 * LET, a LAMBDA parameter in the LAMBDA's body. A name may be called like a
 * function (`LET(f, LAMBDA(x, x+1), f(2))`).
 */
function parameters(
  tokens: readonly Token[],
  found: ReadonlyMap<number, Call>,
): Set<number> {
  const marked = new Set<number>();
  const visit = (from: number, to: number, scope: ReadonlySet<string>) => {
    for (let i = from; i < to; i++) {
      const token = tokens[i]!;
      if (token.kind !== 'word') continue;
      if (scope.has(bare(token.text))) {
        marked.add(i);
        continue;
      }
      const call = found.get(i);
      const name = token.text.replace(PREFIXES, '').toUpperCase();
      if (!call || (name !== 'LET' && name !== 'LAMBDA')) continue;
      const inner = new Set(scope);
      const last = call.args.length - 1;
      const declare = (range: readonly [number, number]) => {
        const word = soleWord(tokens, range);
        if (word === undefined) return false;
        marked.add(word);
        inner.add(bare(tokens[word]!.text));
        return true;
      };
      call.args.forEach((range, n) => {
        const declares = n < last && (name === 'LAMBDA' || n % 2 === 0);
        if (!(declares && declare(range))) visit(range[0], range[1], inner);
      });
      i = call.close;
    }
  };
  visit(0, tokens.length, new Set());
  return marked;
}

/**
 * Whether storing could change the formula: it has `#` or `@`, a prefix, or
 * calls a function stored with one. Most formulas (`SUM(A1:A9)`) have none
 * and skip tokenizing; a name inside a string only costs the slow path.
 */
function needsStoring(formula: string): boolean {
  if (/[#@]|_xl/i.test(formula)) return true;
  if (!formula.includes('(')) return false;
  // Every word is taken whole, called or not, so none is read twice.
  for (const [, word, call] of formula.matchAll(/([\w.]+)\s*(\(?)/g))
    if (call && prefixOf(word!.replace(/^[^A-Za-z]+/, '').toUpperCase()))
      return true;
  return false;
}

/** What a formula needs to be stored: its text and whether it spills. */
export interface StoredFormula {
  readonly formula: string;
  /** Whether it uses a function that returns a spilling array. */
  readonly dynamic: boolean;
}

/**
 * Whether the formula names `#REF!` as a sheet and keeps a reference
 * against it.
 *
 * A deleted sheet takes the whole reference with it, so anything left
 * against the error is a reference Excel cannot make sense of. What it
 * does about that was measured cell by cell (Excel 16.118, macOS,
 * 2026-12-22): asked for the formula of a cell holding each, Excel
 * gave back only the cached number — the formula was gone — for
 * `#REF!A1`, `#REF!Foo`, `#REF!B2:B4`, `#REF!A:A` and `#REF!1:1`
 * alike, where the untouched file gave `=SUM(B2:B4)`. A name is no
 * better off than an address, so neither is let through.
 *
 * Three things that only look like it came back whole: `#REF!` with
 * nothing against it, the sheet named `'#REF!A'`, and `#REF!` inside a
 * string. So the formula is split the way the rest of the core splits
 * one, and only a word sitting against the error itself counts.
 */
export function keepsRefAddress(formula: string): boolean {
  // Every formula a caller sets comes through here, and almost none
  // holds this: `toStoredFormula` goes out of its way not to tokenize
  // when it does not have to, and this must not undo that.
  if (!formula.includes('#REF!')) return false;
  let tokens;
  try {
    tokens = tokenize(formula);
  } catch {
    // A formula this cannot read is not one to refuse a file over.
    return false;
  }
  return tokens.some((token, at) => {
    if (token.kind !== 'error' || token.text !== '#REF!') return false;
    const next = tokens[at + 1];
    // Anything against the error is what is left of a reference — a
    // row range starts with a digit (`#REF!1:1`), so the word is not
    // looked at beyond its being one and being right there.
    return (
      next !== undefined && next.kind === 'word' && next.start === token.end
    );
  });
}

/** A stretch of a formula's text. */
export interface FormulaSpan {
  readonly start: number;
  readonly end: number;
}

/** One cell, rows, columns or a rectangle: `$A$1`, `1:1`, `A:B`, `A1:B2`. */
const PLACE =
  /^(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$/iu;
/** A defined name, standing alone. */
const NAME = /^[\p{L}_\\][\p{L}\p{N}_.\\?]*$/u;

/**
 * Where in the formula each reference stands that {@link keepsRefAddress}
 * objects to. With those taken out it reads as Excel writes one whose
 * sheet is gone: `#REF!` and nothing after it. `undefined` where what stands against the error is
 * more than one whole reference or name (`#REF!A1#`, `#REF!A1:#REF!B2`,
 * `#REF!Foo(1)`), because taking a piece of that away would leave a
 * formula nobody wrote. The formula must be one that
 * {@link keepsRefAddress} answers yes to.
 */
export function refAddresses(formula: string): FormulaSpan[] | undefined {
  const tokens = tokenize(formula);
  const spans: FormulaSpan[] = [];
  for (let at = 0; at < tokens.length; at++) {
    const token = tokens[at]!;
    const word = tokens[at + 1];
    if (token.text !== '#REF!' || word?.kind !== 'word') continue;
    const before = tokens[at - 1]?.kind;
    const after = tokens[at + 2]?.kind;
    if (
      before === 'word' ||
      before === 'bracket' ||
      after === 'error' ||
      after === 'spill' ||
      after === 'open' ||
      after === 'bracket' ||
      !(PLACE.test(word.text) || NAME.test(word.text))
    )
      return undefined;
    spans.push({ start: word.start, end: word.end });
    at += 1;
  }
  return spans;
}

const PAIRS = /["'()[\]{}]/;

/**
 * Refuses a formula with a string, a quoted sheet name, a bracket, a
 * parenthesis or a brace left open, or one closed that was never opened.
 * It reads those characters the way {@link tokenize} does and nothing
 * else, since every formula a caller sets comes through here.
 *
 * Excel says nothing about such a file: it opened one whose cell held
 * `SUM(A1:A1` with that cell blank and the formula beside it whole
 * (16.118, macOS, 2026-12-29).
 */
export function checkClosed(formula: string): void {
  if (!PAIRS.test(formula)) return;
  const refuse = (what: string): never => {
    throw new XcellError(`formula has an ${what}: ${formula}`);
  };
  /** What closes each parenthesis and brace still open. */
  const open: string[] = [];
  for (let i = 0; i < formula.length; i++) {
    const ch = formula[i]!;
    if (ch === '"' || ch === "'") {
      // A doubled quote closes and opens again, which comes to the same.
      i = formula.indexOf(ch, i + 1);
      if (i === -1)
        refuse(ch === '"' ? 'unclosed string' : 'unclosed quoted name');
    } else if (ch === '[') {
      let depth = 1;
      while (depth > 0) {
        i++;
        if (i >= formula.length) refuse('unclosed bracket');
        // `'` escapes the next character of a column name.
        if (formula[i] === "'") i++;
        else if (formula[i] === '[') depth++;
        else if (formula[i] === ']') depth--;
      }
    } else if (ch === '(') open.push(')');
    else if (ch === '{') open.push('}');
    else if (ch === ')' || ch === '}' || ch === ']') {
      if (open.pop() !== ch) refuse(`unmatched ${ch}`);
    }
  }
  if (open.length > 0)
    refuse(`unclosed ${open.at(-1) === ')' ? 'parenthesis' : 'brace'}`);
}

/**
 * Formula text as Excel stores it, from text as Excel shows it (or already
 * stored: the result is the same). Known functions get their prefix and
 * upper case, LET and LAMBDA names `_xlpm.`, `A1#` becomes
 * `_xlfn.ANCHORARRAY(A1)` and `@x` `_xlfn.SINGLE(x)`. An `@` before
 * anything but a reference, a name or a function call is refused, and so
 * is a formula with something left open ({@link checkClosed}).
 */
export function toStoredFormula(formula: string): StoredFormula {
  checkClosed(formula);
  if (!needsStoring(formula)) return { formula, dynamic: false };
  const tokens = tokenize(formula);
  const found = calls(tokens, formula);
  const names = parameters(tokens, found);
  let dynamic = false;
  /** Text of tokens [from, to), converted. */
  const emit = (from: number, to: number): string => {
    let text = '';
    for (let i = from; i < to; i++) {
      const token = tokens[i]!;
      if (token.kind === 'at') {
        const end = operandEnd(i + 1);
        if (end === undefined)
          throw new XcellError(
            `"@" must come before a reference, a name or a function call: ${formula}`,
          );
        text += `_xlfn.SINGLE(${emit(i + 1, end)})`;
        i = end - 1;
      } else if (token.kind === 'word' && tokens[i + 1]?.kind === 'spill') {
        text += `_xlfn.ANCHORARRAY(${wordText(i)})`;
        i++;
      } else if (token.kind === 'spill') {
        throw new XcellError(
          `"#" must follow a reference or a name: ${formula}`,
        );
      } else if (token.kind === 'word') {
        text += wordText(i);
      } else text += token.text;
    }
    return text;
  };
  const wordText = (i: number): string => {
    const text = tokens[i]!.text;
    if (names.has(i)) return `_xlpm.${text.replace(PARAMETER, '')}`;
    if (!found.has(i)) return text;
    const base = text.replace(PREFIXES, '');
    const name = base.toUpperCase();
    const prefix = prefixOf(name);
    if (DYNAMIC.has(name)) dynamic = true;
    // Unknown names keep what they were written with (a user function, or a
    // newer function written with its prefix).
    return prefix ? prefix + name : text;
  };
  /** Where the operand starting at token `i` ends (exclusive). */
  const operandEnd = (i: number): number | undefined => {
    const token = tokens[i];
    if (token?.kind === 'word') {
      const call = found.get(i);
      if (call) return call.close + 1;
      return tokens[i + 1]?.kind === 'spill' ? i + 2 : i + 1;
    }
    if (token?.kind === 'bracket') return i + 1;
    return undefined;
  };
  const stored = emit(0, tokens.length);
  return { formula: stored, dynamic };
}

/**
 * Formula text as Excel shows it, from stored text: prefixes of known
 * functions and of LET and LAMBDA names dropped, `_xlfn.SINGLE(x)` shown
 * as `@x` and `_xlfn.ANCHORARRAY(A1)` as `A1#`. Unknown prefixed names
 * stay, as Excel shows them.
 */
export function toDisplayFormula(formula: string): string {
  if (!/_xl(?:fn|ws|pm)\./i.test(formula)) return formula;
  const tokens = tokenize(formula);
  const found = calls(tokens, formula);
  const emit = (from: number, to: number): string => {
    let text = '';
    for (let i = from; i < to; i++) {
      const token = tokens[i]!;
      if (token.kind !== 'word') {
        text += token.text;
        continue;
      }
      if (PARAMETER.test(token.text)) {
        text += token.text.replace(PARAMETER, '');
        continue;
      }
      const call = found.get(i);
      const name = token.text.replace(PREFIXES, '').toUpperCase();
      if (!call || !PREFIXES.test(token.text) || !prefixOf(name)) {
        text += token.text;
        continue;
      }
      // Shown as `@x` or `x#` only when that reads back the same: one
      // operand for `@`, a reference or name for `#`.
      const [from, to] = call.args[0]!;
      const one = call.args.length === 1;
      const sole = one ? soleWord(tokens, [from, to]) : undefined;
      const single =
        name === 'SINGLE' &&
        one &&
        (sole !== undefined || isOneCall(tokens, found, from, to));
      if (single || (name === 'ANCHORARRAY' && sole !== undefined)) {
        const inner = emit(from, to).trim();
        text += name === 'SINGLE' ? `@${inner}` : `${inner}#`;
        i = call.close;
        continue;
      }
      text += token.text.replace(PREFIXES, '');
    }
    return text;
  };
  return emit(0, tokens.length);
}
