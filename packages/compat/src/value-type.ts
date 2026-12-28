/**
 * The numbers ExcelJS 4.4.0 gives its value kinds (`lib/doc/enums.js`).
 * A cell's model and `cell.type` both speak in these.
 */
export const ValueType = {
  Null: 0,
  Merge: 1,
  Number: 2,
  String: 3,
  Date: 4,
  Hyperlink: 5,
  Formula: 6,
  SharedString: 7,
  RichText: 8,
  Boolean: 9,
  Error: 10,
} as const;

export type ValueTypeValue = (typeof ValueType)[keyof typeof ValueType];

/** ExcelJS 4.4.0 `FormulaType`, by the numbers it uses. */
export const FormulaType = {
  None: 0,
  Master: 1,
  Shared: 2,
} as const;

export type FormulaTypeValue = (typeof FormulaType)[keyof typeof FormulaType];

/**
 * ExcelJS 4.4.0 `ErrorValue`: the seven error codes, spelled as the file
 * spells them. Its own `excel.js` hands this out at run time, so code
 * that moved over can go on writing `ExcelJS.ErrorValue.Ref`.
 */
export const ErrorValue = {
  NotApplicable: '#N/A',
  Ref: '#REF!',
  Name: '#NAME?',
  DivZero: '#DIV/0!',
  Null: '#NULL!',
  Value: '#VALUE!',
  Num: '#NUM!',
} as const;

export type ErrorValueValue = (typeof ErrorValue)[keyof typeof ErrorValue];

/** ExcelJS 4.4.0 `ReadingOrder`, by the numbers the file uses. */
export const ReadingOrder = {
  LeftToRight: 1,
  RightToLeft: 2,
} as const;

export type ReadingOrderValue =
  (typeof ReadingOrder)[keyof typeof ReadingOrder];

/**
 * ExcelJS 4.4.0 `RelationshipType` and `DocumentType`. Both are handed
 * out at run time there, and both are ExcelJS's own plumbing: compat
 * reads neither. They are here so a file that names one still compiles
 * and still says the same number.
 */
export const RelationshipType = {
  None: 0,
  OfficeDocument: 1,
  Worksheet: 2,
  CalcChain: 3,
  SharedStrings: 4,
  Styles: 5,
  Theme: 6,
  Hyperlink: 7,
} as const;

export type RelationshipTypeValue =
  (typeof RelationshipType)[keyof typeof RelationshipType];

export const DocumentType = { Xlsx: 1 } as const;

export type DocumentTypeValue =
  (typeof DocumentType)[keyof typeof DocumentType];
