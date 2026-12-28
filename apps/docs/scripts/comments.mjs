/** Text in quotes, which is matched first so that a mark inside it is no comment. */
const QUOTED =
  String.raw`"(?:\\.|[^"\\\n])*"|'(?:\\.|[^'\\\n])*'|` +
  '`(?:\\\\.|[^`\\\\])*`';

const COMMENTS = {
  '//': new RegExp(String.raw`(${QUOTED})|([ \t]*)//[ \t]*(.*)`, 'g'),
  // A shell's `#` starts a comment only where a word would start.
  '#': new RegExp(String.raw`(${QUOTED})|(^|[ \t]+)#[ \t]*(.*)`, 'gm'),
};

/**
 * Code with each comment replaced, along with the space before it.
 *
 * @param {string} code
 * @param {'//' | '#'} mark What starts a comment in the code's language.
 * @param {(comment: string, space: string) => string} replace
 * @returns {string}
 */
export function withComments(code, mark, replace) {
  return code.replace(COMMENTS[mark], (all, quoted, space, comment) =>
    quoted === undefined ? replace(comment, space) : all,
  );
}
