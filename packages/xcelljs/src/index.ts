/**
 * xcelljs — public entry point.
 */

declare global {
  // The types of the web the declarations name. TypeScript has them from its
  // `dom` library, `@types/node` or a runtime's own types; a project with none
  // would find errors in ours. One method each, as the others have it: a second
  // declaration of a method is an overload, while one of a property is an error
  // wherever theirs is a getter (`@cloudflare/workers-types`).
  interface Blob {
    arrayBuffer(): Promise<ArrayBuffer>;
  }
  // eslint-disable-next-line @typescript-eslint/no-explicit-any, unused-imports/no-unused-vars -- has to be written as theirs is
  interface ReadableStream<R = any> {
    // eslint-disable-next-line @typescript-eslint/no-explicit-any -- as theirs is
    cancel(reason?: any): Promise<void>;
  }
}

/** This version of xcelljs. Before 1.0 the API may change in minor versions. */
export const VERSION = '0.4.0';

export {
  CELL_OPERATORS,
  Cell,
  CsvWriter,
  Column,
  ICON_SETS,
  ICON_SETS_2010,
  imageInfo,
  FALLBACK_COLUMN_WIDTH,
  MAX_COLUMN_WIDTH,
  MAX_LIST_LENGTH,
  MAX_MESSAGE_LENGTH,
  MAX_TITLE_LENGTH,
  MAX_SPIN_COUNT,
  MAX_VALIDATIONS,
  MAX_ROW_HEIGHT,
  MAX_PAGE_BREAKS,
  SPIN_COUNT,
  TIME_PERIODS,
  VALIDATION_OPERATORS,
  VALIDATION_TYPES,
  Row,
  SheetReader,
  SheetWriter,
  StreamedCell,
  StreamedRow,
  Workbook,
  WorkbookReader,
  WorkbookWriter,
  Worksheet,
  readCsvStream,
} from './api';
// The CSV surface is `Workbook.readCsv` and `Worksheet.toCsv` for a whole
// file, `readCsvStream` and `CsvWriter` for a row at a time. The parser and
// `writeCsvBytes` are out here for @xcelljs/compat, which reads fields its
// own way and fills a merged block across its cells, and has to reach the
// same CSV text.
export {
  CsvParser,
  canWriteEncoding,
  decodeCsv,
  detectCsvEncoding,
  writeCsvBytes,
} from './csv';
export type {
  CsvEncoding,
  CsvParserOptions,
  CsvReadOptions,
  CsvWriteEncoding,
  CsvWriteOptions,
} from './csv';
export type {
  CellInput,
  CsvRowOptions,
  CsvStreamInput,
  CellSpec,
  CfExtensionColor,
  CfExtensionRule,
  CfRule,
  ExtendedBar,
  ExtendedRule,
  ImageInfo,
  ImageType,
  ConditionalFormat,
  ConditionalFormatCellType,
  ConditionalFormatEntry,
  ConditionalFormatOptions,
  ConditionalFormatTextType,
  ConditionalStyle,
  CustomIcon,
  IconSetName,
  DataValidation,
  DataValidationEntry,
  CellState,
  ColumnState,
  DifferentialStyle,
  DocumentProperties,
  PropertiesPatch,
  Freeze,
  FreezeInput,
  HeaderFooter,
  HeaderFooterInput,
  Hyperlink,
  PictureLink,
  PageMargins,
  CellPosition,
  GroupedImageAnchor,
  ImageAnchor,
  TopImageAnchor,
  ImageEntry,
  ImageInput,
  PointInput,
  Note,
  NoteBox,
  NoteBoxInput,
  NoteEntry,
  NoteInput,
  PageBreak,
  PageBreakInput,
  PageSetup,
  PageSetupInput,
  Patch,
  PrintTitles,
  ProtectOptions,
  RecordedPassword,
  PaneCorner,
  SheetLayout,
  SheetPane,
  SheetPermissions,
  SheetProtection,
  SheetView,
  SheetViewLike,
  RandomAccessSource,
  ReadLimits,
  ReadOptions,
  SheetInfo,
  RowOptions,
  StyleInput,
  TableColumnInput,
  TableEntry,
  TableInput,
  TableStyleEntry,
  TableStyleInput,
  TableTotal,
  TableTotalInput,
  TotalsFunction,
  Threshold,
  BarThresholdInput,
  ThresholdInput,
  ValidationOperator,
  ValidationType,
  ValidationValue,
  DefinedName,
  SheetState,
  SheetWriterOptions,
  WindowVisibility,
  WorkbookView,
  WorkbookViewLike,
  WorkbookWriterOptions,
  XmlAttribute,
  ZipInput,
} from './api';

export {
  MAX_COLUMNS,
  MAX_ROWS,
  columnIndex,
  columnName,
  formatAddress,
  formatRange,
  parseAddress,
  parseRange,
} from './model/address';
export type { CellAddress, CellRange } from './model/address';
export {
  dateToSerial,
  formatDate,
  fromJsDate,
  serialToDate,
  toJsDate,
} from './model/date';
export type { DateSystem, ExcelDate } from './model/date';
export {
  BUILTIN_NUMBER_FORMATS,
  isDateFormatCode,
} from './model/number-format';
export type {
  Alignment,
  Border,
  BorderEdge,
  BorderStyle,
  CellStyle,
  Color,
  Fill,
  Font,
  GradientStop,
  PatternType,
  Protection,
  UnderlineStyle,
} from './model/style';
export { ERROR_CODES } from './model/value';
export type {
  CellValue,
  CellValueKind,
  ErrorCode,
  FormulaValue,
  RichTextRun,
  SharedFormula,
} from './model/value';

// Says what a file holds: tabs, the range each covers, how many cell
// formats it lists, every part it carries, and what `validate` says.
export { inspect } from './inspect';
export type { Inspection, PartFacts, SheetFacts, SheetKind } from './inspect';

// Says where a file tells Excel something Excel will not read. It reads
// the parts as written, not the model: the reader tidies on the way in,
// so a file Excel would balk at can come through it looking well.
export { RULES, validate } from './validate';
export type {
  CheckBeforeWriting,
  Finding,
  Rule,
  RuleName,
  ValidateOptions,
  WriteOptions,
} from './validate';

export {
  OpcError,
  SpreadsheetError,
  WriteError,
  XcellError,
  XmlError,
  ZipError,
} from './util/errors';
