/**
 * @xcelljs/codemod — moves ExcelJS code to xcelljs.
 *
 * `compat` mode is here: it changes the package path of an `import`,
 * `export … from`, `require` or `import()` and nothing else, so the calls
 * and type names stay as they are. Places it will not touch come back as
 * notes with a line and column.
 *
 * `xcell-codemod` is the same thing at the command line, over a folder.
 */
export { FROM, TO, rewriteSource } from './rewrite';
export type { Note, NoteKind, Rewrite } from './rewrite';
export { NATIVE, rewriteNative, WHY_NATIVE } from './native';
export type { NativeNote, NativeNoteKind, NativeRewrite } from './native';
export { run } from './run';
export type { Disk, Entry } from './run';
