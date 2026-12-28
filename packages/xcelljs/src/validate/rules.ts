/**
 * What `validate` looks for, and why it is allowed to look for it.
 *
 * Every rule here carries the measurement that earned it: what Excel did
 * with a file written that way, which Excel, and when it was measured. A
 * validator that flags something Excel opens quite happily turns a green
 * build red over nothing, so a rule without a measurement does not go in.
 * None of these is a guess at the schema — the schema says a great many
 * things Excel forgives.
 */
export interface Rule {
  /** What is wrong with the file, in general. */
  readonly says: string;
  /** What Excel did with it, and when that was seen. */
  readonly measured: string;
  /**
   * Text that must be somewhere in the part's bytes for this rule to
   * have anything to say about it. A part holding none of them is left
   * unread before a save, which is what keeps the check off the big
   * parts: a sheet of 60,000 formula rows and its shared strings hold
   * no marker between them (8.6 MB, 2026-12-22).
   *
   * These are sound, not a guess, and for two different reasons:
   *
   * - An element or attribute **name** is literal in XML — there is no
   *   writing `<table` as `&#60;table`. A rule that turns on a name may
   *   look for that name.
   * - **Text** may be escaped, so a rule that reads text looks for
   *   `&#` as well, which is the only escape that can stand for an
   *   arbitrary character; the five named entities XML has without a
   *   DTD spell only `& < > " '`.
   *
   * - Text may also be **split**, by a comment or a CDATA section
   *   (`<!`) or a processing instruction (`<?`). The `<?xml` a part
   *   opens with is not counted: no text comes before it.
   *
   * `merges-overlap`, `empty-list` and `validation-string-too-long` ask for
   * more than their markers: sheets that hold merges, column widths and
   * validations are common and big, so those are glanced at first.
   *
   * The markers are searched as ASCII over the raw bytes, which is
   * exact for UTF-8: a continuation byte is never ASCII. A part in
   * another encoding holds no marker and is left — it is also a part
   * nothing here could have walked.
   */
  readonly needs: readonly string[];
}

export const RULES = {
  'table-range-backwards': {
    says: 'a table whose range ends before it starts',
    needs: ['table'],
    measured:
      'Excel does not open the file (16.115, 2026-11-27), measured on `ref="A2:B1"`. ExcelJS 4.4.0 writes the end one row above the start when a table has no data rows and both its header row and its totals row are off: `A2:B1` from a top-left of `A2`, `A1:B0` from `A1` (both measured 2026-12-21). With either row on it writes `A1:B1`, which is not this. Only the first was opened in Excel; the second is that same file with its top-left corner moved.',
  },
  'flag-with-space': {
    says: 'a true/false attribute written with space around it, in a drawing or in the metadata part',
    needs: ['flipH', 'flipV', 'copy', 'pasteAll'],
    measured:
      'Excel does not open the file at all (16.115, 2026-11-25): a group with `flipH=" true "` or `flipV=" 1 "`, and `copy=" 1 "` or `pasteAll=" 1 "` on a `metadataType`, each on its own. Written without the space, the same files opened. A sheet forgives this and ignores the value; a drawing and the metadata part do not.',
  },
  'ref-error-keeps-address': {
    says: 'a formula that names the sheet `#REF!` and keeps a reference against it',
    needs: ['#REF!', '&#', '<!', '<?'],
    measured:
      'Excel does not open the file (16.115.2, 2026-12-01): `#REF!A1+1` sent it back to the start screen, and the same package with that one place reading `#REF!` opened. A deleted sheet takes the whole reference with it. Asked for the formula of such a cell, Excel 16.118 gave back only the cached number — the formula was gone — for `#REF!A1`, `#REF!Foo`, `#REF!B2:B4`, `#REF!A:A` and `#REF!1:1` alike, where the untouched file gave `=SUM(B2:B4)` (2026-12-22, macOS): a name fares no better than an address. The same number came back when a comment or a CDATA section split the text (`#REF<!--x-->!A1+SUM(B2:B4)` and `<![CDATA[#REF!A1]]>+SUM(B2:B4)`, both opened), so how the text is spelled changes nothing; a processing instruction in the same place did the same (16.118, 2026-12-22). `#REF!` with nothing against it, a sheet of that name in quotes, and `#REF!` inside a string all came back whole and are left alone. A table keeps its own copy of two formulas, and one there is lost on its own, however well the cell reads: with `#REF!A1+1` in `totalsRowFormula` 16.118 showed the table with no totals row, and with it in `calculatedColumnFormula` a row put into the table was left empty; with `#REF!+1` the totals row was there and the new row was filled (2026-12-22, macOS).',
  },
  'gradient-stop-without-color': {
    says: 'a gradient fill holding a stop that names no color',
    needs: ['gradientFill'],
    measured:
      'Excel goes back to the start screen without even offering to repair (16.115.2, 2026-12-02). ExcelJS 4.4.0 writes `<stop position="0"/>` when a stop it read with an automatic color is handed back to it.',
  },
  'gradient-out-of-range': {
    says: 'a cell\u2019s gradient fill with a stop or a side placed outside 0 to 1',
    needs: ['gradientFill'],
    measured:
      'Excel takes the whole fill away: the cell came back with no pattern at all, its value and the other cells\u2019 formats untouched (16.118, 2026-12-23, macOS). Seen for a stop at `-1`, `2`, `1.001` and `1.0000000000000002`, for `left`, `right`, `top` and `bottom` at `1.5` and `left` at `-0.5` in a `path` gradient, and for `left="1.5"` in one that is not a `path`; the same file with the numbers at 0, 0.5 and 1 kept its gradient. An earlier Excel did not open such a file at all (16.115.2, 2026-12-02). A gradient in a conditional format was not measured and is left alone.',
  },
  'merges-overlap': {
    says: 'a merged range that shares a cell with one before it',
    needs: ['mergeCell'],
    measured:
      'Excel drops the later of the two (16.118, 2026-12-23): with `A1:B2` and then `B2:C3` the first was merged and `C3` was not, and the workbook was marked as changed the moment it opened. `A1:B2` written twice, and `A1:B2` followed by `B2:B2`, were marked as changed too, where `A1:B2` beside `C1:D2` was not. A merge of one cell that touches no other (`A1:A1`, `A1`) opened as it was written, so that alone is not this.',
  },
  'empty-list': {
    says: 'a list in a worksheet with nothing in it',
    needs: [
      'cols',
      'mergeCells',
      'dataValidations',
      'hyperlinks',
      'conditionalFormatting',
      'protectedRanges',
      'ignoredErrors',
      'sheetViews',
    ],
    measured:
      'Excel keeps the cells of that sheet and drops what stands around them (16.118, macOS, 2026-12-23): its table, its conditional formats and its data validation were all gone, and the other sheet was whole. Seen with `<cols/>`, `<mergeCells/>` with a count of 0 and without one, `<dataValidations count="0"/>`, `<hyperlinks/>`, `<protectedRanges/>`, `<ignoredErrors/>`, `<sheetViews/>` and a `<conditionalFormatting>` with no rule, each on its own; the same file without the one element kept everything. An empty `<rowBreaks>` cost nothing and is left alone.',
  },
  'cells-out-of-order': {
    says: 'a row or a cell written after one with a higher number, or a cell written twice',
    needs: ['row', 'c'],
    measured:
      'Excel leaves out the ones that come too late (16.118, macOS, 2026-12-28): of the rows 1, 5, 2, 3, 6 it showed 1, 5 and 6, and of `D3`, `C3`, `E3` it showed `D3` and `E3`. Of a cell written twice in one row it kept the first. A row or a cell with no `r` counts on from the one before it, and is left out in the same way. Two rows of one number, one right after the other, are not this: Excel showed the cells of both, whichever came first, and of a cell in both the later.',
  },
  'table-id-repeated': {
    says: 'a table with the id of another table in the workbook',
    needs: ['table'],
    measured:
      'Excel opens the file without the later table, leaving its cells (16.118, macOS, 2026-12-28): seen for `id="1"` on two sheets, there on 2026-12-23 as well, and for `id="2"` and `id="02"`, which are the same number to it.',
  },
  'table-columns-mismatch': {
    says: 'a table that lists more or fewer columns than its range is wide, or two of one id',
    needs: ['tableColumn'],
    measured:
      'Excel opens the file without the table, leaving its cells (16.118, macOS, 2026-12-28): seen for the range `A1:B3` with one column and with three, and with two of the ids `1` and `1`, and `1` and `01`. The ids `2` and `1`, and a `count` of 5 over two columns, cost nothing.',
  },
  'validation-string-too-long': {
    says: 'a data validation that compares with a string of more than 255 characters',
    needs: ['formula1'],
    measured:
      'Excel opens the file without the validation (16.118, macOS, 2026-12-28): a list of 256 characters between its quotes was gone and one of 255 was there. A quote written `""` counts once and an emoji twice. A `custom` formula with a string of 256 in it was gone as well, and a formula of 415 characters with no string over 200 was there.',
  },
  'autofilter-without-header-row': {
    says: 'a table with no header row that still holds a filter',
    needs: ['autoFilter'],
    measured:
      'Excel asks to repair the file (16.115.2, 2026-12-15). The buttons are drawn on the header cells, and there are none. `headerRowCount` is read the way Excel reads it: asked what it made of each spelling, 16.118 showed no header row for `0` and for `00`, and a header row for `0` written with a space on each side, which it does not strip (2026-12-22). The spaced spelling was then opened with this very filter on it and Excel asked to repair nothing, keeping the table whole, so only the bare digits are this. `00` with a filter is not opened separately: it is this because Excel reads it as the no-header-row case that was.',
  },
} as const satisfies Record<string, Rule>;

export type RuleName = keyof typeof RULES;

/**
 * What a save should do about a pattern Excel refuses.
 *
 * `refuse` is the default, because handing back a file that will not
 * open whole is the one thing a writer must not do. `report` writes the
 * file and tells {@link WriteOptions.onFindings} what is in it, for a
 * caller that would rather see the file than the error. `off` does not
 * look; so does `skip`, one rule at a time.
 *
 * `fix` puts right what has one right answer, and refuses the rest. A
 * flag with space around it loses the space. A list with nothing in it goes, and a
 * comment in it stays; one holding words, or an attribute of somebody
 * else's, is refused. Rows and cells are put in order, unless a cell is
 * written twice, one does not say where it is, or the sheet shares a formula
 * between cells. A table with another's id gets one of its own, unless the
 * workbook has slicers, which find a table by it. A reference against
 * `#REF!` loses what stands against it, and Excel is asked to recalculate on open. The
 * other rules, and a formula too tangled to take one reference out of,
 * would need a guess. Only the bytes written are put right: the open
 * workbook still holds what it read. Signatures in the file go, as they
 * do for any edit.
 */
export type CheckBeforeWriting = 'refuse' | 'report' | 'fix' | 'off';

/** What to do about what a save finds in the workbook. */
export interface WriteOptions {
  /** See {@link CheckBeforeWriting}; `refuse` unless said otherwise. */
  readonly check?: CheckBeforeWriting;
  /**
   * Told everything found, before the refusal or the write. Required
   * by `check: 'report'`, which would otherwise say nothing at all.
   * With `check: 'fix'` the ones put right say {@link Finding.fixed}.
   */
  readonly onFindings?: (findings: readonly Finding[]) => void;
  /** Rules to leave out, by name. */
  readonly skip?: readonly RuleName[];
}

/** One place a file says something Excel will not read, or not keep. */
export interface Finding {
  readonly rule: RuleName;
  /** The part it is in, as the package names it. */
  readonly part: string;
  /** Where in the part, in that part's own terms: a range, an attribute. */
  readonly where: string;
  /** What is wrong here, in this file's own words. */
  readonly message: string;
  /**
   * Put right in the bytes being written. Said only by a save with
   * `check: 'fix'`, and to no avail where another finding stops it.
   */
  readonly fixed?: true;
}
