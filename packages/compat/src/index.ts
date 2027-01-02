/**
 * @xcelljs/compat — the ExcelJS surface over the xcelljs core. The core
 * API stays free of ExcelJS design constraints; this package adapts it. What is implemented and what is not is listed in
 * apps/docs/migration.md, which `src/readme.integration.test.ts` keeps honest by
 * running the ExcelJS README's own examples.
 */
import type * as Names from './exceljs';

import { Cell, FormulaType, ValueType } from './cell';
import { Column } from './column';
import { Row } from './row';
import { stream } from './stream';
import {
  DocumentType,
  ErrorValue,
  ReadingOrder,
  RelationshipType,
} from './value-type';
import { Workbook } from './workbook';
import { Worksheet } from './worksheet';

export { Cell, FormulaType, PENDING_CELL, ValueType } from './cell';
// The names ExcelJS's own types hand out, mapped onto compat's.
export type * from './exceljs';
export {
  DocumentType,
  ErrorValue,
  ReadingOrder,
  RelationshipType,
} from './value-type';
export type {
  DocumentTypeValue,
  ErrorValueValue,
  ReadingOrderValue,
  RelationshipTypeValue,
} from './value-type';
export type { FormulaTypeValue, ValueTypeValue } from './cell';
export { Column, DEFAULT_COLUMN_WIDTH, PENDING_COLUMN } from './column';
export type { CompatColumnDefn } from './column-defn';
export type { ColumnDefinition } from './column';
export { Range } from './range';
export { PENDING_ROW, Row } from './row';
export type { CompatRowModel } from './row-model';
export type { EachCellOptions, RowInput, RowValues } from './row';
export { DefinedNames, PENDING_DEFINED_NAMES } from './defined-names';
export { DataValidations, MAX_VALIDATION_CELLS } from './data-validations';
export type { ValidationModel, ValidationModelInput } from './data-validations';
export type { DefinedNameRanges, Location, NameCell } from './defined-names';
export { PENDING_WORKBOOK, Workbook } from './workbook';
export { modelOfWorkbook } from './workbook-model';
export type { CompatWorkbookModel } from './workbook-model';
export type { Csv, Xlsx } from './workbook';
export type { CsvInput, CsvReadOptionsLike, CsvWriteOptionsLike } from './csv';
export { PENDING_WORKSHEET, Worksheet } from './worksheet';
export type {
  CompatBackgroundModel,
  CompatColumnModel,
  CompatMediaModel,
  CompatWorksheetModel,
} from './worksheet-model';
export {
  PENDING_STREAM_WORKBOOK,
  PENDING_STREAM_WORKSHEET,
  stream,
  WorkbookWriter,
  WorksheetWriter,
} from './stream';
export type { StreamBufLike, WorkbookWriterOptionsLike } from './stream';
export type { WritableLike } from './outlet';
export {
  PENDING_STREAM_READ_WORKBOOK,
  PENDING_STREAM_READ_WORKSHEET,
  WorkbookReader,
  WorksheetReader,
} from './stream-reader';
export type { ReaderInput } from './input';
export type {
  HyperlinkReader,
  SheetLink,
  WorkbookReaderEvent,
  WorkbookReaderOptionsLike,
  WorksheetReaderEvent,
} from './stream-reader';
export { fromCoreColor, fromCoreFont, toCoreColor, toCoreFont } from './font';
export type { CompatColor, CompatFont } from './font';
export { deepFreeze } from './frozen';
export type { DeepReadonly } from './frozen';
export { fromCoreNote, toCoreNote } from './note';
export type {
  CompatNote,
  CompatNoteMargins,
  CompatNoteRead,
  CompatNoteObject,
  CompatNoteProtection,
} from './note';
export {
  corner,
  fromCoreTable,
  PENDING_TABLE,
  planTable,
  Table,
  TableColumn,
} from './table';
export type {
  TableColumnLike,
  TableColumnModel,
  TableLike,
  TableModel,
  TableStyleLike,
  TablePlan,
  TotalsRowFunction,
} from './table';
export {
  fromCoreConditionalFormats,
  planConditionalFormatting,
  refRanges,
} from './conditional-format';
export type {
  CfRuleLike,
  CfRuleModel,
  CfStyleLike,
  CfvoLike,
  ConditionalFormattingLike,
  ConditionalFormattingModel,
} from './conditional-format';
export { fromCoreImage, planImage, planPlacement } from './image';
export type {
  AnchorLike,
  HeldImage,
  ImageLike,
  ImageModel,
  ImageRangeLike,
  MediaModel,
  SheetMetrics,
} from './image';
export { applyProperties, SheetProperties } from './sheet-properties';
export type {
  OutlinePropertiesLike,
  SheetPropertiesLike,
  SheetPropertyName,
} from './sheet-properties';
export { fromCoreValue, isHyperlinkValue, toCoreValue } from './value';
export type {
  CompatCellValue,
  CompatErrorValue,
  CompatFormulaValue,
  CompatHyperlinkValue,
  CompatRichText,
  CompatRichTextValue,
} from './value';

/**
 * The names the default import answers to in a **type**, so that
 * `const wb: ExcelJS.Workbook = new ExcelJS.Workbook()` reads as it does
 * with ExcelJS. ExcelJS's own types are a namespace merged with its
 * default export; compat's default export is an object, and a namespace
 * of types merges with it the same way. Each one is written out: a
 * namespace takes no `export *` (TS1194).
 */
// eslint-disable-next-line @typescript-eslint/no-namespace -- merging a namespace onto the default export is the only way to give it the names ExcelJS's own types give theirs
declare namespace bundle {
  export type AboveAverageRuleType = Names.AboveAverageRuleType;
  export type AddWorksheetOptions = Names.AddWorksheetOptions;
  export type Alignment = Names.Alignment;
  export type Anchor = Names.Anchor;
  export type AutoFilter = Names.AutoFilter;
  export type Border = Names.Border;
  export type BorderDiagonal = Names.BorderDiagonal;
  export type BorderStyle = Names.BorderStyle;
  export type Borders = Names.Borders;
  export type Buffer = Names.Buffer;
  export type CalculationProperties = Names.CalculationProperties;
  export type Cell = Names.Cell;
  export type CellErrorValue = Names.CellErrorValue;
  export type CellFormulaValue = Names.CellFormulaValue;
  export type CellHyperlinkValue = Names.CellHyperlinkValue;
  export type CellIsOperators = Names.CellIsOperators;
  export type CellIsRuleType = Names.CellIsRuleType;
  export type CellModel = Names.CellModel;
  export type CellRichTextValue = Names.CellRichTextValue;
  export type CellSharedFormulaValue = Names.CellSharedFormulaValue;
  export type CellValue = Names.CellValue;
  export type CfvoTypes = Names.CfvoTypes;
  export type Color = Names.Color;
  export type ColorScaleRuleType = Names.ColorScaleRuleType;
  export type Column = Names.Column;
  export type Comment = Names.Comment;
  export type CommentEditAs = Names.CommentEditAs;
  export type CommentMargins = Names.CommentMargins;
  export type CommentProtection = Names.CommentProtection;
  export type ConditionalFormattingBaseRule =
    Names.ConditionalFormattingBaseRule;
  export type ConditionalFormattingOptions = Names.ConditionalFormattingOptions;
  export type ConditionalFormattingRule = Names.ConditionalFormattingRule;
  export type ContainsTextOperators = Names.ContainsTextOperators;
  export type ContainsTextRuleType = Names.ContainsTextRuleType;
  export type Csv = Names.Csv;
  export type CsvReadOptions = Names.CsvReadOptions;
  export type CsvWriteOptions = Names.CsvWriteOptions;
  export type Cvfo = Names.Cvfo;
  export type DataBarRuleType = Names.DataBarRuleType;
  export type DataValidation = Names.DataValidation;
  export type DataValidationOperator = Names.DataValidationOperator;
  export type DefinedNames = Names.DefinedNames;
  export type DefinedNamesModel = Names.DefinedNamesModel;
  export type DefinedNamesRanges = Names.DefinedNamesRanges;
  export type DocumentType = Names.DocumentType;
  export type ErrorValue = Names.ErrorValue;
  export type ExpressionRuleType = Names.ExpressionRuleType;
  export type Fill = Names.Fill;
  export type FillGradientAngle = Names.FillGradientAngle;
  export type FillGradientPath = Names.FillGradientPath;
  export type FillPattern = Names.FillPattern;
  export type FillPatterns = Names.FillPatterns;
  export type Font = Names.Font;
  export type FormulaType = Names.FormulaType;
  export type GradientStop = Names.GradientStop;
  export type HeaderFooter = Names.HeaderFooter;
  export type IAnchor = Names.IAnchor;
  export type IconSetRuleType = Names.IconSetRuleType;
  export type IconSetTypes = Names.IconSetTypes;
  export type Image = Names.Image;
  export type ImageHyperlinkValue = Names.ImageHyperlinkValue;
  export type ImagePosition = Names.ImagePosition;
  export type ImageRange = Names.ImageRange;
  export type Location = Names.Location;
  export type Margins = Names.Margins;
  export type Media = Names.Media;
  export type PageSetup = Names.PageSetup;
  export type PaperSize = Names.PaperSize;
  export type Protection = Names.Protection;
  export type Range = Names.Range;
  export type ReadingOrder = Names.ReadingOrder;
  export type RelationshipType = Names.RelationshipType;
  export type RichText = Names.RichText;
  export type Row = Names.Row;
  export type RowBreak = Names.RowBreak;
  export type RowModel = Names.RowModel;
  export type RowValues = Names.RowValues;
  export type Style = Names.Style;
  export type Table = Names.Table;
  export type TableColumn = Names.TableColumn;
  export type TableColumnProperties = Names.TableColumnProperties;
  export type TableProperties = Names.TableProperties;
  export type TableStyleProperties = Names.TableStyleProperties;
  export type TimePeriodRuleType = Names.TimePeriodRuleType;
  export type TimePeriodTypes = Names.TimePeriodTypes;
  export type Top10RuleType = Names.Top10RuleType;
  export type ValueType = Names.ValueType;
  export type Workbook = Names.Workbook;
  export type WorkbookModel = Names.WorkbookModel;
  export type WorkbookProperties = Names.WorkbookProperties;
  export type WorkbookView = Names.WorkbookView;
  export type Worksheet = Names.Worksheet;
  export type WorksheetModel = Names.WorksheetModel;
  export type WorksheetProperties = Names.WorksheetProperties;
  export type WorksheetProtection = Names.WorksheetProtection;
  export type WorksheetState = Names.WorksheetState;
  export type WorksheetView = Names.WorksheetView;
  export type WorksheetViewCommon = Names.WorksheetViewCommon;
  export type WorksheetViewFrozen = Names.WorksheetViewFrozen;
  export type WorksheetViewNormal = Names.WorksheetViewNormal;
  export type WorksheetViewSplit = Names.WorksheetViewSplit;
  export type Xlsx = Names.Xlsx;
  export type XlsxReadOptions = Names.XlsxReadOptions;
  export type XlsxWriteOptions = Names.XlsxWriteOptions;
}

/**
 * The namespace ExcelJS code imports as one object, so that
 * `import ExcelJS from '@xcelljs/compat'` and `new ExcelJS.Workbook()`
 * read as they do in the ExcelJS README.
 */
const bundle = {
  Cell,
  Column,
  DocumentType,
  ErrorValue,
  FormulaType,
  ReadingOrder,
  RelationshipType,
  Row,
  stream,
  ValueType,
  Workbook,
  Worksheet,
};

export default bundle;
