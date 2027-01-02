import ts from 'typescript';

import {
  type Edit,
  FROM,
  type Note,
  TO,
  read,
  rewriteSource,
  splice,
} from './rewrite';

/** The package `native` mode moves code to. */
export const NATIVE = '@xcelljs/core';

/** The two package paths a file may come in by. */
const SOURCES = [FROM, TO];

/** What a value a file is following is. */
type Kind = 'Workbook' | 'Worksheet';

/** One thing a tracked value may be asked to do. */
interface Rule {
  /** What to call it in {@link NATIVE}. */
  readonly as: string;
  /** What the call gives back, where that is worth following. */
  readonly gives?: Kind;
  /**
   * How many arguments the native call takes, exactly, and every one of
   * them written out as a string. ExcelJS takes a sheet's number where
   * the core takes its name, and the two cannot be told apart by the
   * call's shape — only by what is written in it.
   */
  readonly takes: number;
}

/**
 * The calls this mode can move, by what holds them. Only the ones that
 * pass their arguments and their answer straight through are here: a
 * call whose answer means something different in the two packages (a
 * cell's value, which compat shapes the way ExcelJS does) would have to
 * be translated, and a codemod that guesses at that would quietly
 * change what the file writes.
 */
const RULES: Readonly<Record<Kind, Readonly<Record<string, Rule>>>> = {
  Workbook: {
    addWorksheet: { as: 'addSheet', gives: 'Worksheet', takes: 1 },
    getWorksheet: { as: 'sheet', gives: 'Worksheet', takes: 1 },
  },
  // Nothing of the sheet's yet. What looked like the obvious pair is
  // not one: `mergeCells` empties the cells the block covers, the way
  // ExcelJS does, and the core's `merge` leaves them where they are.
  // Merging over `A1 = 1, B2 = 2` writes a different file either way
  // (2,307 bytes against 2,318; measured 2026-12-21), so the call is
  // named rather than moved. `removeWorksheet` is the same story from
  // the other side: compat does nothing for a sheet that is not there
  // and the core turns it down.
  Worksheet: {},
};

/** Why a file was left as it was. */
export const WHY_NATIVE = {
  unfollowed: `this mode follows a workbook the file makes itself and takes up here; one that comes from somewhere else, or goes somewhere else, is not followed yet`,
  uncovered: `\`${NATIVE}\` has no call this one passes straight through to, so moving it would mean guessing at what it means`,
  shadowed: `a name this mode was following is bound again here, and it will not guess which one a later line means`,
  shape: `\`native\` mode moves a file that brings the package in with \`import\`; this one does not`,
  besides: `this file reaches the package by a way in this mode does not move — a \`require\`, an \`import()\`, a re-export, a path inside the package — as well as by the \`import\` it does; moving the one and leaving the other would leave the file holding both packages at once`,
  taken: `the line this mode writes brings in \`${NATIVE}\`'s \`Workbook\`, and this file has a \`Workbook\` of its own already`,
  imported: `the whole import becomes \`${NATIVE}\`'s \`Workbook\`, so another name taken from the package — in a type as much as in a value — would be left pointing at nothing`,
} as const;

export type NativeNoteKind = keyof typeof WHY_NATIVE;

/** One place `native` mode left alone, and why. */
export interface NativeNote {
  readonly line: number;
  readonly column: number;
  readonly kind: NativeNoteKind;
  /** The source text the note is about, as it stands. */
  readonly text: string;
  readonly why: string;
}

/** What `native` mode made of one file. */
export interface NativeRewrite {
  readonly code: string;
  /** How many changes were made, over both steps. */
  readonly changed: number;
  /** Both steps' notes, in the order the steps ran. */
  readonly notes: readonly (Note | NativeNote)[];
}

/** The names a file brings the package in under. */
interface Entry {
  /** `import * as X` or `import X`, used as `X.Workbook`. */
  readonly namespaces: ReadonlySet<string>;
  /** `import { Workbook }`, and what it was renamed to. */
  readonly named: ReadonlyMap<string, string>;
  /**
   * Every import of the package, in the order the file writes them.
   * The first makes way for the native one; the rest go.
   */
  readonly at: readonly ts.ImportDeclaration[];
}

/**
 * Moves what it can of one file from ExcelJS's shape to {@link NATIVE},
 * and says where it could not.
 *
 * It follows only values the file makes itself — a `new Workbook()` and
 * what that workbook hands back — and it is **all or nothing for the
 * file**: if a single use of a followed value has no native call behind
 * it, the file comes back exactly as it was, with a note on every such
 * place. Half a move would leave a file that does not run.
 */
export function rewriteNative(code: string, fileName = 'a.ts'): NativeRewrite {
  // The two rules in the order §7 sets them: ExcelJS to compat first,
  // then compat to native, and only the last of it kept. Code already
  // on compat goes through the first step without changing, so one
  // entry serves both. What the first step would not touch is said
  // here too — a test double is a test double in either mode.
  const first = rewriteSource(code, fileName);
  const made = rewriteNativeOnly(first.code, fileName);
  const notes = [...first.notes, ...made.notes];
  return made.changed === 0
    ? { code: first.code, changed: first.changed, notes }
    : { ...made, notes };
}

function rewriteNativeOnly(code: string, fileName: string): NativeRewrite {
  const source = read(code, fileName);
  const notes: NativeNote[] = [];
  /** Where something has been said already, so it is not said twice. */
  const told = new Set<number>();
  const nothing = (): NativeRewrite => ({ code, changed: 0, notes });
  const note = (node: ts.Node, kind: NativeNoteKind, text: string): void => {
    const { line, character } = source.getLineAndCharacterOfPosition(
      node.getStart(source),
    );
    told.add(node.getStart(source));
    notes.push({
      line: line + 1,
      column: character + 1,
      kind,
      text,
      why: WHY_NATIVE[kind],
    });
  };

  const entry = entryOf(source);
  if (entry === undefined) {
    // No `import` of it — but the name may still be in the file, under
    // a `require` or an `import =`. Those this mode does not move.
    const other = broughtInOtherwise(source);
    if (other !== undefined) note(other, 'shape', other.text);
    return nothing();
  }

  // An `import` is not the only way in just because there is one. A
  // file that also reaches the package through `require` or `import()`
  // would keep that half on `@xcelljs/compat` while the `import` half
  // moved, and end up holding both packages at once — with nothing
  // said about the workbook on the other side.
  const besides = broughtInOtherwise(source, entry.at);

  // What each name the file holds is, as far as it has been followed.
  const kinds = new Map<string, Kind>();
  /** Where each followed name was tied, so a second tie is seen. */
  const bound = new Map<string, number>();
  /** Where a name was declared with nothing in it, to be tied later. */
  const empty = new Map<string, number>();
  /** What a call handed back, for the name on its left to read. */
  const gave = new Map<ts.Node, Kind | undefined>();
  const edits: Edit[] = [];
  /**
   * Every workbook and sheet made here — by a `new` or by a call that
   * hands one back — and those something in this file took up.
   */
  const fresh: ts.Expression[] = [];
  const claimed = new Set<ts.Node>();
  /** Followed names this file hands out, where they are declared. */
  const exported = new Map<string, ts.Identifier>();
  let changed = 0;
  let blocked = false;

  // An `import` is not the only way in just because there is one. A
  // file that also reaches the package through `require` or `import()`
  // would keep that half on `@xcelljs/compat` while the `import` half
  // moved, and end up holding both packages at once. This blocks the
  // move but does not end the walk: the other places this mode cannot
  // follow are still worth naming in the same run.
  if (besides !== undefined) {
    note(besides, 'besides', besides.text);
    blocked = true;
  }

  /**
   * The kind of value this expression is, where it is one we follow.
   * Brackets around it say nothing about what it is, so they are read
   * through: `(new Workbook())` is the workbook it holds.
   */
  const kindOf = (raw: ts.Expression): Kind | undefined => {
    const node = withoutBrackets(raw);
    return makesWorkbook(node)
      ? 'Workbook'
      : ts.isIdentifier(node)
        ? kinds.get(node.text)
        : gave.get(node);
  };

  /** Whether this is a `new` on the package's `Workbook`. */
  function isWorkbookCtor(node: ts.Expression): node is ts.NewExpression {
    return (
      ts.isNewExpression(node) &&
      (isNamed(node.expression, entry!, 'Workbook') ||
        isMember(node.expression, entry!, 'Workbook'))
    );
  }

  /**
   * Whether this makes a workbook this mode can move. ExcelJS takes
   * options here and ignores most of them; the core takes the document
   * to build the workbook on. Handing the one to the other would make
   * a workbook out of whatever the options happened to be, so a `new`
   * written with anything in it is left where it is.
   */
  function makesWorkbook(node: ts.Expression): boolean {
    return isWorkbookCtor(node) && (node.arguments?.length ?? 0) === 0;
  }

  /**
   * Reads a call on a value being followed: writes the native name in
   * and says what it gives back, or says there is no native call for it.
   */
  function calledKind(node: ts.CallExpression): Kind | undefined {
    if (!ts.isPropertyAccessExpression(node.expression)) return undefined;
    // `wb.xlsx.writeBuffer()` is the one call that goes through a part
    // of its own. The core keeps no such part — a workbook writes
    // itself — so the whole path becomes one name. What it gives is a
    // `Uint8Array` in Node.js too, which the migration page says.
    const on = node.expression.expression;
    if (
      ts.isPropertyAccessExpression(on) &&
      on.name.text === 'xlsx' &&
      kindOf(on.expression) === 'Workbook'
    ) {
      if (node.expression.name.text !== 'writeBuffer') {
        note(node, 'uncovered', `Workbook.xlsx.${node.expression.name.text}`);
        blocked = true;
        return undefined;
      }
      told.add(on.getStart(source));
      claim(on.expression);
      edits.push({
        start: on.name.getStart(source),
        end: node.expression.name.getEnd(),
        text: 'write',
      });
      changed += 1;
      return undefined;
    }
    const held = kindOf(node.expression.expression);
    if (held === undefined) return undefined;
    const member = node.expression.name.text;
    const rule = RULES[held][member];
    if (
      rule === undefined ||
      node.arguments.length !== rule.takes ||
      !node.arguments.every((one) => ts.isStringLiteralLike(one))
    ) {
      note(node, 'uncovered', `${held}.${member}`);
      blocked = true;
      return undefined;
    }
    claim(node.expression.expression);
    edits.push({
      start: node.expression.name.getStart(source),
      end: node.expression.name.getEnd(),
      text: rule.as,
    });
    changed += 1;
    return rule.gives;
  }

  /** Marks a workbook as used right here, wherever it was made. */
  function claim(made: ts.Expression): void {
    claimed.add(withoutBrackets(made));
  }

  /** Ties a name to what it was given, and refuses a second binding. */
  function bind(name: ts.Identifier, kind: Kind): void {
    if (kinds.has(name.text)) {
      note(name, 'shadowed', name.text);
      blocked = true;
    }
    kinds.set(name.text, kind);
    // The first tie is the one the name belongs to; a later one is
    // what `shadowed` is about, so it does not take the place over.
    if (!bound.has(name.text)) bound.set(name.text, name.getStart(source));
  }

  const walk = (node: ts.Node): void => {
    // A workbook made and thrown away in the one line is used nowhere
    // else, so there is nothing left to leave behind.
    if (ts.isExpressionStatement(node)) claim(node.expression);
    if (ts.isVariableDeclaration(node) && ts.isIdentifier(node.name)) {
      const made = node.initializer;
      ts.forEachChild(node, walk);
      if (made === undefined) {
        // `let wb;` on its own ties nothing. The assignment that fills
        // it is the tie, and this is the same name, not a second one.
        empty.set(node.name.text, node.name.getStart(source));
      } else {
        const kind = kindOf(made);
        if (kind !== undefined) {
          bind(node.name, kind);
          claim(made);
        }
      }
      return;
    }
    // `wb = new Workbook()` ties the name just as `const wb =` does. A
    // name left untied here would carry a native workbook under its old
    // name, and its calls would go by unmoved and unmentioned.
    if (
      ts.isBinaryExpression(node) &&
      node.operatorToken.kind === ts.SyntaxKind.EqualsToken &&
      ts.isIdentifier(node.left)
    ) {
      ts.forEachChild(node, walk);
      const kind = kindOf(node.right);
      if (kind === undefined) {
        // A name being followed, given something this mode cannot see
        // into: every later call on it would be moved on a guess.
        if (kinds.has(node.left.text)) {
          note(node.left, 'unfollowed', node.left.text);
          blocked = true;
        }
      } else {
        claim(node.right);
        if (kinds.get(node.left.text) !== kind) bind(node.left, kind);
      }
      return;
    }
    if (
      ts.isVariableStatement(node) &&
      node.modifiers?.some(
        (one) => one.kind === ts.SyntaxKind.ExportKeyword,
      ) === true
    )
      for (const one of node.declarationList.declarations)
        if (ts.isIdentifier(one.name)) exported.set(one.name.text, one.name);
    if (ts.isNewExpression(node) && isWorkbookCtor(node)) {
      if (!makesWorkbook(node)) {
        note(node, 'uncovered', 'new Workbook(…)');
        blocked = true;
        ts.forEachChild(node, walk);
        return;
      }
      fresh.push(node);
      edits.push({
        start: node.expression.getStart(source),
        end: node.expression.getEnd(),
        text: 'Workbook',
      });
      changed += 1;
      ts.forEachChild(node, walk);
      return;
    }
    if (ts.isCallExpression(node)) {
      ts.forEachChild(node, walk);
      const kind = calledKind(node);
      gave.set(node, kind);
      // A sheet is a value like any other: handed on, it is used where
      // it lands. The `new` is not the only way one is made here.
      if (kind !== undefined) fresh.push(node);
      return;
    }
    ts.forEachChild(node, walk);
  };

  ts.forEachChild(source, walk);

  // A workbook made here that no name of this file's took up — handed
  // straight back out of a function, dropped into a call, left where
  // only another file can reach it — is used somewhere this mode never
  // reads. Moving the `new` alone would leave those uses behind.
  for (const at of fresh)
    if (!claimed.has(at)) {
      note(at, 'unfollowed', at.getText(source));
      blocked = true;
    }
  // The same thing by another door: the name itself goes out.
  for (const [name, at] of exported)
    if (kinds.has(name)) {
      note(at, 'unfollowed', name);
      blocked = true;
    }

  // A workbook or a sheet the file only names the type of is one it
  // did not make. This mode does not follow those, and says so rather
  // than moving the import out from under them.
  const typed = (node: ts.Node): void => {
    if (
      (ts.isParameter(node) ||
        ts.isVariableDeclaration(node) ||
        ts.isPropertyDeclaration(node)) &&
      node.type !== undefined &&
      ts.isIdentifier(node.name) &&
      !kinds.has(node.name.text) &&
      namesKind(node.type, entry)
    ) {
      note(node.name, 'unfollowed', node.name.text);
      blocked = true;
    }
    ts.forEachChild(node, typed);
  };
  ts.forEachChild(source, typed);

  // Nothing of the package's was touched: the file may name it in a
  // type or bring it in for its own sake, and neither is this mode's.
  // Asked before the rest, so a file this mode is not moving at all is
  // not told about names it was never going to take away.
  if (edits.length === 0) return nothing();

  // Every other mention of a followed value. A call this mode wrote a
  // native name for is accounted for; anything else — a member it did
  // not move, or the value handed to someone else, where it could go
  // anywhere — is a use this mode cannot answer for.
  const seen = new Set(edits.map((edit) => edit.start));
  /** Every name the file took from the package, as it wrote them. */
  const locals = new Set([...entry.namespaces, ...entry.named.keys()]);
  const inImport = (node: ts.Node): boolean =>
    entry.at.some(
      (one) =>
        node.getStart(source) >= one.getStart(source) &&
        node.getEnd() <= one.getEnd(),
    );

  // A type written in a comment is no child of anything the walk sees,
  // but it names the import just the same, and `checkJs` reads it.
  const look = (node: ts.Node): void => {
    if (namesSource(node)) {
      // The name after it is this one's own; there is nothing under
      // here to say a second word about.
      note(node, 'imported', node.getText(source));
      blocked = true;
      return;
    }
    if (ts.isIdentifier(node) && locals.has(node.text)) {
      note(node, 'imported', node.text);
      blocked = true;
    }
    ts.forEachChild(node, look);
  };
  const inDoc = (node: ts.Node): void => {
    const docs = (node as { readonly jsDoc?: readonly ts.Node[] }).jsDoc;
    if (docs !== undefined) for (const doc of docs) look(doc);
    ts.forEachChild(node, inDoc);
  };
  ts.forEachChild(source, inDoc);

  // The line this mode writes binds the name `Workbook`. Where the
  // file has one already — its own, or one this mode wrote on an
  // earlier run over a file that brings the package in twice — the two
  // would collide, and the file would not even parse as a whole.
  const owns = (node: ts.Node, parent: ts.Node | undefined): void => {
    if (
      ts.isIdentifier(node) &&
      node.text === 'Workbook' &&
      !inImport(node) &&
      parent !== undefined &&
      (declares(node, parent) ||
        ((ts.isImportSpecifier(parent) ||
          ts.isNamespaceImport(parent) ||
          ts.isImportClause(parent)) &&
          parent.name === node))
    ) {
      note(node, 'taken', node.text);
      blocked = true;
    }
    ts.forEachChild(node, (child) => {
      owns(child, node);
    });
  };
  ts.forEachChild(source, (child) => {
    owns(child, undefined);
  });

  const check = (node: ts.Node, parent: ts.Node | undefined): void => {
    if (inImport(node)) {
      // The import itself is about to be written over whole.
    } else if (told.has(node.getStart(source))) {
      // Spoken for, with the reason that is true. A second word here
      // would send the reader after a different one.
    } else if (namesSource(node)) {
      // `import('exceljs').Workbook` reaches the package without any
      // name of the file's, so taking the import away leaves it where
      // it was — on a value that is no longer compat's. The name after
      // it is this one's own, so there is no need to go under it.
      note(node, 'imported', node.getText(source));
      blocked = true;
      return;
    } else if (
      ts.isPropertyAccessExpression(node) &&
      kindOf(node.expression) !== undefined &&
      !seen.has(node.name.getStart(source))
    ) {
      note(node, 'uncovered', node.getText(source));
      blocked = true;
    } else if (
      ts.isIdentifier(node) &&
      parent !== undefined &&
      declares(node, parent) &&
      kinds.has(node.text) &&
      bound.get(node.text) !== node.getStart(source) &&
      empty.get(node.text) !== node.getStart(source)
    ) {
      // The name this mode follows, tied again somewhere of its own —
      // a parameter, an inner `const`, a caught error. Which one a
      // later line means is a question this mode will not answer.
      note(node, 'shadowed', node.text);
      blocked = true;
    } else if (
      ts.isIdentifier(node) &&
      locals.has(node.text) &&
      !seen.has(node.getStart(source))
    ) {
      // A name taken from the package, somewhere this mode did not
      // write the native one in. The import is going; this would stay.
      note(node, 'imported', node.text);
      blocked = true;
    } else if (
      ts.isIdentifier(node) &&
      kinds.has(node.text) &&
      !(parent !== undefined && isOwnPlace(node, parent))
    ) {
      note(node, 'unfollowed', node.text);
      blocked = true;
    }
    ts.forEachChild(node, (child) => {
      check(child, node);
    });
  };
  ts.forEachChild(source, (child) => {
    check(child, undefined);
  });

  if (blocked) return { code, changed: 0, notes };

  // The imports last, now that the file is known to move as a whole:
  // the first makes way for the native one, and the rest, whose names
  // the native one now covers, go with the line they are on.
  const [first, ...rest] = entry.at;
  edits.push({
    start: first!.getStart(source),
    end: first!.getEnd(),
    text: `import { Workbook } from '${NATIVE}';`,
  });
  for (const one of rest) {
    const end = one.getEnd();
    // Taking the line away can join what stood above it to what
    // stands below: `a.addSheet('S')` and `(() => 42)()`, each on its
    // own line, read as one call once nothing is between them. The
    // import was holding the two apart. Where the statement before it
    // does not end in a `;` of its own, one is left standing here.
    const was = source.statements[source.statements.indexOf(one) - 1];
    const apart = was === undefined || code.endsWith(';', was.getEnd());
    edits.push({
      start: one.getStart(source),
      end: apart && code.startsWith('\n', end) ? end + 1 : end,
      text: apart ? '' : ';',
    });
  }
  return { code: splice(code, edits), changed, notes };
}

/**
 * The expression itself, with what stands around it only to say
 * something about its type read through: brackets, and the `!` that
 * takes `undefined` off it. Neither changes what the value is.
 */
function withoutBrackets(node: ts.Expression): ts.Expression {
  let at = node;
  while (ts.isParenthesizedExpression(at) || ts.isNonNullExpression(at))
    at = at.expression;
  return at;
}

/** Whether this is an `import('…')` type reaching for the package. */
function namesSource(node: ts.Node): boolean {
  return (
    ts.isImportTypeNode(node) &&
    ts.isLiteralTypeNode(node.argument) &&
    ts.isStringLiteral(node.argument.literal) &&
    // A path inside the package counts here as much as the package
    // itself: leaving a type pointing into `exceljs` after the values
    // have moved is TS2307 the moment `exceljs` is uninstalled.
    saysPackage(node.argument.literal.text)
  );
}

/** Whether a type names the package's `Workbook` or `Worksheet`. */
function namesKind(type: ts.TypeNode, entry: Entry): boolean {
  if (!ts.isTypeReferenceNode(type)) return false;
  const name = type.typeName;
  if (ts.isIdentifier(name)) return isKind(entry.named.get(name.text));
  return (
    ts.isIdentifier(name.left) &&
    entry.namespaces.has(name.left.text) &&
    isKind(name.right.text)
  );
}

function isKind(what: string | undefined): what is Kind {
  return what !== undefined && Object.hasOwn(RULES, what);
}

/** Whether this name is being tied to something right here. */
function declares(node: ts.Identifier, parent: ts.Node): boolean {
  return (
    ((ts.isVariableDeclaration(parent) ||
      ts.isParameter(parent) ||
      ts.isBindingElement(parent)) &&
      parent.name === node) ||
    // A named function or class expression binds its own name inside
    // its own body, where a `new Workbook()` would then find it.
    ((ts.isFunctionDeclaration(parent) ||
      ts.isClassDeclaration(parent) ||
      ts.isFunctionExpression(parent) ||
      ts.isClassExpression(parent)) &&
      parent.name === node)
  );
}

/**
 * Whether this is the one place a followed name belongs: where it is
 * tied to something, or the thing a call is being made on. Anywhere
 * else the value is going somewhere this mode cannot see.
 */
function isOwnPlace(node: ts.Identifier, parent: ts.Node): boolean {
  if (ts.isVariableDeclaration(parent)) return parent.name === node;
  if (ts.isPropertyAccessExpression(parent)) return parent.expression === node;
  // Being given something, and only that: `wb || other` hands the value
  // on to whatever is on the left of the `=` further out.
  if (ts.isBinaryExpression(parent))
    return (
      parent.left === node &&
      parent.operatorToken.kind === ts.SyntaxKind.EqualsToken
    );
  return false;
}

/** Whether this name is the package's `what`, brought in by name. */
function isNamed(node: ts.Expression, entry: Entry, what: string): boolean {
  return ts.isIdentifier(node) && entry.named.get(node.text) === what;
}

/** Whether this is `X.what` on a name the package came in under. */
function isMember(node: ts.Expression, entry: Entry, what: string): boolean {
  return (
    ts.isPropertyAccessExpression(node) &&
    ts.isIdentifier(node.expression) &&
    entry.namespaces.has(node.expression.text) &&
    node.name.text === what
  );
}

/**
 * Whether a written-out path reaches the package at all: the package
 * itself, or something inside it. A path inside it is a way in like
 * any other, and the one the path step cannot rewrite — moving the
 * `import` half around it would leave the file holding `@xcelljs/core` and
 * `exceljs` itself at the same time.
 */
function saysPackage(path: string): boolean {
  return SOURCES.some((one) => path === one || path.startsWith(`${one}/`));
}

/**
 * The package named somewhere other than an `import` this mode reads —
 * a `require`, an `import =`, an `import()`, a path inside it — where
 * it is.
 */
function broughtInOtherwise(
  source: ts.SourceFile,
  except: readonly ts.ImportDeclaration[] = [],
): ts.StringLiteralLike | undefined {
  const theirs = new Set<ts.Node>(except);
  let found: ts.StringLiteralLike | undefined;
  const look = (node: ts.Node): void => {
    if (found !== undefined || theirs.has(node)) return;
    // `import('exceljs').Workbook` in a type names the package without
    // bringing anything in at run time, and has a note of its own.
    if (except.length > 0 && ts.isImportTypeNode(node)) return;
    if (ts.isStringLiteralLike(node) && saysPackage(node.text)) {
      found = node;
      return;
    }
    ts.forEachChild(node, look);
  };
  ts.forEachChild(source, look);
  return found;
}

/** How the file brings the package in, where it does at all. */
function entryOf(source: ts.SourceFile): Entry | undefined {
  const namespaces = new Set<string>();
  const named = new Map<string, string>();
  const at: ts.ImportDeclaration[] = [];
  // Every import of it, not just the first. Reading one and leaving
  // the others would move what that one brought in and say nothing
  // about the rest, which is half a file moved either way.
  for (const node of source.statements) {
    if (
      !ts.isImportDeclaration(node) ||
      !ts.isStringLiteral(node.moduleSpecifier) ||
      // Exact, not `saysPackage`: this is the import the mode moves,
      // and a path inside the package is not one it can rewrite.
      !SOURCES.includes(node.moduleSpecifier.text)
    )
      continue;
    at.push(node);
    // `import 'exceljs'` binds nothing, so there is nothing to follow —
    // but it is still an import, and not a shape this mode balks at.
    const clause = node.importClause;
    if (clause === undefined) continue;
    if (clause.name !== undefined) namespaces.add(clause.name.text);
    if (clause.namedBindings !== undefined) {
      if (ts.isNamespaceImport(clause.namedBindings))
        namespaces.add(clause.namedBindings.name.text);
      else
        for (const one of clause.namedBindings.elements)
          named.set(one.name.text, (one.propertyName ?? one.name).text);
    }
  }
  return at.length === 0 ? undefined : { namespaces, named, at };
}
