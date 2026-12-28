import { SaxParser } from '../xml';
import { Spelling } from './namespace';

/**
 * Reads a worksheet's markup without its rows: everything but the content of
 * `<sheetData>`, which is left empty. The part before the rows is parsed (it
 * is small) to find `<sheetData>` by namespace; the rows are then skipped by
 * searching for its end tag, stepping over CDATA sections, comments and
 * processing instructions (where it could appear as text) and counting
 * elements of the same name nested inside (an unknown extension could hold
 * one). So the cost is about inflating the part, and memory holds only what is not rows (merges,
 * hyperlinks, validations, settings).
 */
export async function skimSheet(
  chunks: AsyncIterable<string>,
): Promise<string> {
  let head = '';
  let sheetData: { start: number; end: number; name: string } | undefined;
  let selfClosing = false;
  let ns: Spelling | undefined;
  let depth = 0;
  const parser = new SaxParser({
    openTag(name, attributes, isSelfClosing, span) {
      if (depth === 0) ns = Spelling.fromRoot(name, attributes);
      else if (depth === 1 && ns!.is(name, 'sheetData')) {
        sheetData = { start: span.start, end: span.end, name };
        selfClosing = isSelfClosing;
        throw FOUND; // stop parsing: the rows are only scanned
      }
      depth++;
    },
    // Reported for self-closing tags too.
    closeTag() {
      depth--;
    },
  });

  let mode: 'head' | 'rows' | 'tail' = 'head';
  let state: RowScan = { mode: 'rows', depth: 1 };
  /** Rows not yet scanned. */
  let pending = '';
  /**
   * How long they must be to be looked at again: twice what they were, so
   * that all the looks together are in proportion to a tag's length. It
   * holds nothing back, as the text is given only once all of it is read.
   */
  let retryAt = 0;
  let tail = '';
  let name = '';
  const advance = () => {
    const scanned = scanRows(pending, state, name);
    state = scanned.state;
    if (scanned.done) {
      mode = 'tail';
      tail = scanned.rest;
    } else {
      pending = scanned.rest;
      retryAt = pending.length > 4096 ? 2 * pending.length : 0;
    }
  };
  for await (const chunk of chunks) {
    if (mode === 'tail') {
      tail += chunk;
      continue;
    }
    if (mode === 'head') {
      head += chunk;
      try {
        parser.write(chunk);
        continue;
      } catch (error) {
        if (error !== FOUND) throw error;
      }
      const found = sheetData!;
      pending = head.slice(found.end);
      head = head.slice(0, found.start);
      name = found.name;
      if (selfClosing) {
        mode = 'tail';
        tail = pending;
        continue;
      }
      mode = 'rows';
    } else {
      pending += chunk;
    }
    if (pending.length >= retryAt) advance();
  }
  if (mode === 'head') return head;
  // What a tag still open was waiting for may have come since.
  if (retryAt > 0) advance();
  return `${head}<${sheetData!.name}/>${tail}`;
}

const FOUND = Symbol('sheetData found');

/** Where a scan of the rows is: inside markup to step over, and how deep. */
export interface RowScan {
  readonly mode: 'rows' | 'cdata' | 'comment' | 'pi';
  /** Open elements named like `<sheetData>`, itself included. */
  readonly depth: number;
}

const SKIPPED_END = { cdata: ']]>', comment: '-->', pi: '?>' } as const;
const SKIPPED_START: ReadonlyMap<string, 'cdata' | 'comment' | 'pi'> = new Map([
  ['<![CDATA[', 'cdata'],
  ['<!--', 'comment'],
  ['<?', 'pi'],
]);

/**
 * Scans row markup for the end tag of `<name>`. Returns the state to go on
 * with and the text to keep: what follows the end tag once found (`done`),
 * else the end of the text that may begin a token split across chunks.
 */
export function scanRows(
  text: string,
  state: RowScan,
  name: string,
): { done: boolean; state: RowScan; rest: string } {
  let { mode, depth } = state;
  const open = `<${name}`;
  const close = `</${name}`;
  /** Keeps `text` from `at` on until more arrives. */
  const wait = (at: number) => ({
    done: false,
    state: { mode, depth },
    rest: text.slice(at),
  });
  // One search for whichever comes next. Asking after each in turn read
  // the whole piece again, at every comment, for those that are not there.
  const tokens = new RegExp(
    `<!\\[CDATA\\[|<!--|<\\?|</?${name.replace(/[^\w]/g, '\\$&')}`,
    'g',
  );
  let pos = 0;
  for (;;) {
    if (mode !== 'rows') {
      const end = text.indexOf(SKIPPED_END[mode], pos);
      if (end === -1) return wait(Math.max(pos, text.length - 2));
      pos = end + SKIPPED_END[mode].length;
      mode = 'rows';
    }
    tokens.lastIndex = pos;
    const found = tokens.exec(text);
    if (!found)
      // Keep enough to match a token split across chunks.
      return wait(Math.max(pos, text.length - Math.max(close.length, 9)));
    const [token] = found;
    const first = found.index;
    const skipped = SKIPPED_START.get(token);
    if (skipped) {
      pos = first + token.length;
      mode = skipped;
      continue;
    }
    if (token === open) {
      // `<x:sheetData` then space, `/` or `>`; a longer name is another element.
      const tag = START_TAG.exec(text.slice(first + open.length));
      if (!tag) {
        // A longer name is another element; otherwise the tag is incomplete.
        const next = text[first + open.length];
        if (next === undefined || /[\s/>]/.test(next)) return wait(first);
        pos = first + 1;
        continue;
      }
      if (!tag[1]) depth++; // not self-closing
      pos = first + open.length + tag[0].length;
      continue;
    }
    // `</x:sheetData` then optional space and `>`.
    const after = /^\s*(>?)/.exec(text.slice(first + close.length))!;
    const next = first + close.length + after[0].length;
    if (!after[1]) {
      if (next === text.length) return wait(first);
      pos = first + 1; // `</x:sheetDataX`
      continue;
    }
    depth--;
    pos = next;
    if (depth === 0)
      return { done: true, state: { mode, depth }, rest: text.slice(pos) };
  }
}

/** The rest of a start tag after its name: attributes, then `>` or `/>` (group 1). */
const START_TAG = /^(?:\s+[^\s=/>]+\s*=\s*(?:"[^"]*"|'[^']*'))*\s*(\/?)>/;
