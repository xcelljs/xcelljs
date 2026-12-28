import ts from 'typescript';

/** The package the codemod moves away from. */
export const FROM = 'exceljs';

/** The package `compat` mode moves to. */
export const TO = '@xcelljs/compat';

/** What `jest` and `vi` call to stand something else in a module's place. */
const DOUBLES = new Set([
  'mock',
  'doMock',
  'unmock',
  'requireMock',
  'requireActual',
  'importActual',
]);

/** What a note is about. */
export type NoteKind =
  /** An import of a path inside the package, not the package itself. */
  | 'deep'
  /** A `require` or `import()` whose path is not written out. */
  | 'computed'
  /** A test double standing in for the package. */
  | 'mock'
  /** A `declare module` adding to the package's types. */
  | 'augment'
  /** The file does not parse, so nothing in it can be moved safely. */
  | 'broken'
  /** `require` is something this file made, so it loads nothing. */
  | 'shadowed'
  /** `import X = require(…)`, which only holds in a CommonJS build. */
  | 'construct'
  /** The name in a place the codemod does not know. */
  | 'unknown';

/** One place the codemod left alone, and why. */
export interface Note {
  /** 1-based line of the path, or of the call for a computed one. */
  readonly line: number;
  /** 1-based column, counted in UTF-16 units as an editor counts them. */
  readonly column: number;
  readonly kind: NoteKind;
  /** The source text the note is about, as it stands. */
  readonly text: string;
  /** Why it was left alone, in one sentence. */
  readonly why: string;
}

/** What one file's rewrite came to. */
export interface Rewrite {
  /** The file's text, rewritten. The same text when nothing changed. */
  readonly code: string;
  /** How many paths were rewritten. */
  readonly changed: number;
  /** The places left alone, in the order they were met. */
  readonly notes: readonly Note[];
}

const WHY: Record<NoteKind, string> = {
  deep: `@xcelljs/compat does not stand in for ${FROM}'s inner paths; see https://xcelljs.github.io/xcelljs/migration`,
  computed: `the path is worked out while the program runs, so it cannot be read here`,
  mock: `a test double is a choice about the test, not an import path`,
  augment: `adding to a package's types is a choice about the types, not an import path`,
  broken: `this file does not parse, and a guessed-at tree gives spans that would splice the wrong bytes`,
  shadowed: `this file gives \`require\` a meaning of its own, so the call loads nothing by this name`,
  construct: `whether this may name an ESM package like ${TO} is your \`module\` setting's to say: \`nodenext\` takes it, \`node16\` turns it down (TS1471), and under \`commonjs\` nothing resolves ${TO} at all (TypeScript 6.0.3, measured)`,
  unknown: `the name is in a place this codemod does not know; look at it yourself`,
};

/** One replacement, by where it sits in the text. */
export interface Edit {
  readonly start: number;
  readonly end: number;
  readonly text: string;
}

/** Whether a written-out path names the package itself. */
function isPackage(path: string): boolean {
  return path === FROM;
}

/** Whether a written-out path reaches inside the package. */
function isDeep(path: string): boolean {
  return path.startsWith(`${FROM}/`);
}

/** The call's name, where it is one of `jest`'s or `vi`'s doubles. */
function doubleName(call: ts.CallExpression): string | undefined {
  const target = call.expression;
  if (!ts.isPropertyAccessExpression(target)) return undefined;
  if (!DOUBLES.has(target.name.text)) return undefined;
  if (!ts.isIdentifier(target.expression)) return undefined;
  const object = target.expression.text;
  if (object !== 'jest' && object !== 'vi') return undefined;
  return `${object}.${target.name.text}`;
}

/** Whether the call brings a module in by path: `require` or `import`. */
function bringsIn(call: ts.CallExpression): string | undefined {
  if (call.expression.kind === ts.SyntaxKind.ImportKeyword) return 'import';
  if (ts.isIdentifier(call.expression) && call.expression.text === 'require')
    return 'require';
  // `require.resolve(…)` asks the same question of the same path.
  if (
    ts.isPropertyAccessExpression(call.expression) &&
    call.expression.name.text === 'resolve' &&
    ts.isIdentifier(call.expression.expression) &&
    call.expression.expression.text === 'require'
  )
    return 'require.resolve';
  return undefined;
}

/**
 * Rewrites every `exceljs` path in one file to `@xcelljs/compat`, and says
 * where it did not. Only the path changes: what the code calls and the
 * names it uses are left as they were, and so is every space and comment —
 * the text is cut and spliced where the paths are, never reprinted.
 *
 * Nothing goes by in silence. A place the codemod does not know, but where
 * the package is named, comes back as an `unknown` note rather than being
 * skipped, so the next shape no one thought of is seen and not lost.
 */
/** Reads a file the one way both modes read it. */
export function read(code: string, fileName: string): ts.SourceFile {
  return ts.createSourceFile(
    fileName,
    code,
    ts.ScriptTarget.Latest,
    /* setParentNodes */ false,
    scriptKind(fileName),
  );
}

export function rewriteSource(code: string, fileName = 'input.ts'): Rewrite {
  const source = read(code, fileName);
  // A file that does not parse is left exactly as it is. TypeScript
  // recovers and hands back a tree either way, but a recovered tree's
  // spans are guesses, and splicing on a guess writes over the wrong
  // bytes. Said out loud rather than attempted.
  const broken = parseTrouble(source);
  if (broken !== undefined) {
    const { line, character } = source.getLineAndCharacterOfPosition(broken);
    return {
      code,
      changed: 0,
      notes: [
        {
          line: line + 1,
          column: character + 1,
          kind: 'broken',
          text: fileName,
          why: WHY.broken,
        },
      ],
    };
  }
  const edits: Edit[] = [];
  const notes: Note[] = [];
  /** Where a literal naming the package was dealt with, by its start. */
  const met = new Set<number>();
  /**
   * A file that gives `require` a meaning of its own — a parameter, a
   * variable, an import — is not calling the loader, whatever the call
   * looks like. Worked out for the whole file rather than scope by
   * scope: a file that does this at all is rare, and taking the whole
   * file costs a note where a rewrite would have been wrong.
   */
  const ownRequire = declaresRequire(source);
  /** Spans a test double owns, where nothing below is this codemod's. */
  const sealed: { start: number; end: number }[] = [];
  const isSealed = (node: ts.Node): boolean =>
    sealed.some(
      (span) =>
        node.getStart(source) >= span.start && node.getEnd() <= span.end,
    );
  const at = (node: ts.Node): { line: number; column: number } => {
    const { line, character } = source.getLineAndCharacterOfPosition(
      node.getStart(source),
    );
    return { line: line + 1, column: character + 1 };
  };
  const note = (node: ts.Node, kind: NoteKind, text: string): void => {
    notes.push({ ...at(node), kind, text, why: WHY[kind] });
  };
  /** Takes a written-out path: rewrites it, or says why it stays. */
  const path = (literal: ts.StringLiteralLike): void => {
    if (isSealed(literal)) return;
    const start = literal.getStart(source);
    if (isPackage(literal.text)) {
      met.add(start);
      const quote = code[start]!;
      edits.push({
        start,
        end: literal.getEnd(),
        text: `${quote}${TO}${quote}`,
      });
      return;
    }
    if (isDeep(literal.text)) {
      met.add(start);
      note(literal, 'deep', literal.text);
    }
  };
  /** Whether any path written under this node says the package. */
  const names = (node: ts.Node): boolean => {
    let said = false;
    const look = (child: ts.Node): void => {
      if (said) return;
      if (saysPackage(child)) {
        said = true;
        return;
      }
      ts.forEachChild(child, look);
    };
    look(node);
    return said;
  };

  /** Marks a literal as dealt with by a note about the whole thing. */
  const held = (literal: ts.StringLiteralLike): boolean => {
    if (!isPackage(literal.text) && !isDeep(literal.text)) return false;
    met.add(literal.getStart(source));
    return true;
  };

  /** `require(…)`, `import(…)` and the doubles that name a module. */
  const call = (node: ts.CallExpression): void => {
    const [first] = node.arguments;
    if (first === undefined) return;
    const double = doubleName(node);
    if (double !== undefined) {
      // What a double is given is the double's, down to the last node:
      // an `import('exceljs')` in there says what is being stood in for,
      // not what the file imports.
      sealed.push({ start: first.getStart(source), end: first.getEnd() });
      const text = first.getText(source);
      // By what the strings in there **say**, not by how they are
      // spelled: `import('ex\u0063eljs')` names the package as surely as
      // the plain spelling does, and Vitest stands in for it all the same.
      if (ts.isStringLiteralLike(first) ? held(first) : names(first))
        note(node, 'mock', `${double}(${text})`);
      return;
    }
    const how = bringsIn(node);
    if (how === undefined) return;
    if (ownRequire && how !== 'import') {
      // Not the loader. Say so where the package is named, so the call
      // is looked at rather than quietly left as it is.
      if (ts.isStringLiteralLike(first) && held(first))
        note(node, 'shadowed', `${how}(${first.getText(source)})`);
      return;
    }
    if (ts.isStringLiteralLike(first)) {
      path(first);
      return;
    }
    // A path put together while the program runs cannot be read here. Only
    // the ones that say the name are worth a word; the rest are some other
    // module's business. Not a word inside a double, which has already
    // been spoken for as a whole: a second one there would give the
    // reader a different, wrong reason for the same place.
    if (!isSealed(node) && first.getText(source).includes(FROM))
      note(node, 'computed', `${how}(${first.getText(source)})`);
  };

  /** The one string a node names a module with, where it has one. */
  const named = (node: ts.Node): ts.StringLiteralLike | undefined => {
    if (
      (ts.isImportDeclaration(node) || ts.isExportDeclaration(node)) &&
      node.moduleSpecifier !== undefined &&
      ts.isStringLiteral(node.moduleSpecifier)
    )
      return node.moduleSpecifier;
    // `import ExcelJS = require('exceljs')`.
    if (
      ts.isImportEqualsDeclaration(node) &&
      ts.isExternalModuleReference(node.moduleReference) &&
      ts.isStringLiteral(node.moduleReference.expression)
    )
      return node.moduleReference.expression;
    // `import('exceljs').Workbook`, in TypeScript and in JSDoc alike.
    if (
      ts.isImportTypeNode(node) &&
      ts.isLiteralTypeNode(node.argument) &&
      ts.isStringLiteral(node.argument.literal)
    )
      return node.argument.literal;
    return undefined;
  };

  const walk = (node: ts.Node): void => {
    const literal = named(node);
    if (literal !== undefined) {
      if (
        ts.isImportEqualsDeclaration(node) &&
        (isPackage(literal.text) || isDeep(literal.text))
      )
        note(node, 'construct', node.getText(source));
      path(literal);
    } else if (ts.isCallExpression(node)) call(node);
    else if (
      ts.isModuleDeclaration(node) &&
      ts.isStringLiteral(node.name) &&
      held(node.name)
    )
      note(node.name, 'augment', node.name.text);
    else if (
      ts.isStringLiteralLike(node) &&
      !met.has(node.getStart(source)) &&
      !isSealed(node) &&
      held(node)
    )
      // Nothing above knew this one, and it names the package.
      note(node, 'unknown', node.text);
    else if (
      ts.isTemplateExpression(node) &&
      !isSealed(node) &&
      saysPackage(node)
    )
      // A path the file builds up. Where it starts with the name it
      // reaches the package however it ends, and no rewrite can follow
      // it — `require(mod)` elsewhere would say nothing at all.
      note(node, 'unknown', node.getText(source));
    ts.forEachChild(node, walk);
    // JSDoc hangs off a node rather than being one of its children, and a
    // checked-JS file keeps its types there — `/** @type {import('…')} */`
    // holds a real `ImportTypeNode` with a span of its own.
    for (const doc of jsDocOf(node)) walk(doc);
  };

  ts.forEachChild(source, walk);
  return { code: splice(code, edits), changed: edits.length, notes };
}

/**
 * The JSDoc hanging off a node. The parser puts it there, and the one
 * reader for it that the public API offers wants parent links the parse
 * above does not set, so the property is read straight.
 */
function jsDocOf(node: ts.Node): readonly ts.Node[] {
  return (node as { jsDoc?: readonly ts.Node[] }).jsDoc ?? [];
}

/**
 * Whether the file gives `require` a meaning of its own — a parameter, a
 * variable, a function or an import binding. Any one of them and no call
 * named `require` in the file is the loader.
 */
function declaresRequire(source: ts.SourceFile): boolean {
  let own = false;
  const look = (node: ts.Node): void => {
    if (own) return;
    if (
      (ts.isParameter(node) ||
        ts.isVariableDeclaration(node) ||
        ts.isFunctionDeclaration(node) ||
        ts.isImportSpecifier(node) ||
        ts.isImportClause(node) ||
        // `function run({ require })` and `const { require } = deps`
        // bind the name just as plainly, through a pattern.
        ts.isBindingElement(node)) &&
      node.name !== undefined &&
      ts.isIdentifier(node.name) &&
      node.name.text === 'require'
    ) {
      own = true;
      return;
    }
    ts.forEachChild(node, look);
  };
  ts.forEachChild(source, look);
  return own;
}

/**
 * Where the parser first gave up, or `undefined` where it did not. The
 * parser keeps its own complaints on the tree; the public API offers no
 * reader for them, so the property is read straight.
 */
function parseTrouble(source: ts.SourceFile): number | undefined {
  const said = (source as { parseDiagnostics?: readonly ts.Diagnostic[] })
    .parseDiagnostics;
  const first = said?.[0];
  return first?.start ?? undefined;
}

/**
 * Whether this node spells out a path into the package: a string, or a
 * template the file builds up from the name. A template reaches the
 * package however it ends, so its head is enough.
 */
function saysPackage(node: ts.Node): boolean {
  const said = ts.isStringLiteralLike(node)
    ? node.text
    : ts.isTemplateExpression(node)
      ? node.head.text
      : undefined;
  return said !== undefined && (isPackage(said) || isDeep(said));
}

/** How TypeScript should read the file, by its name. */
function scriptKind(fileName: string): ts.ScriptKind {
  if (fileName.endsWith('.tsx')) return ts.ScriptKind.TSX;
  if (fileName.endsWith('.jsx')) return ts.ScriptKind.JSX;
  if (
    fileName.endsWith('.js') ||
    fileName.endsWith('.mjs') ||
    fileName.endsWith('.cjs')
  )
    return ts.ScriptKind.JS;
  return ts.ScriptKind.TS;
}

/** Puts the edits in, back to front, so earlier ones keep their places. */
export function splice(code: string, edits: readonly Edit[]): string {
  let out = code;
  for (const edit of [...edits].sort((a, b) => b.start - a.start))
    out = out.slice(0, edit.start) + edit.text + out.slice(edit.end);
  return out;
}
