/**
 * The names ExcelJS's own `index.d.ts` hands out, mapped onto the types
 * compat really uses.
 *
 * Code that moved over by changing its import path keeps writing
 * `const f: Fill = …` and `function take(v: CellValue)`, so the names have
 * to be here or the file stops compiling. Every one of them is an **alias
 * for a type compat already holds** — read off compat's own API with an
 * indexed access wherever there is no name for it — so none of them can
 * drift away from what compat accepts. Where compat takes less than
 * ExcelJS does, the name is the narrower type on purpose: the compile
 * error is the loud form of a refusal compat would make anyway.
 *
 * The names left out are listed in apps/docs/migration.md, with the reason.
 */
import type { BorderStyle, PatternType, Protection } from '@xcelljs/core';

import type { CompatCellModel } from './cell-model';
import type {
  CfRuleLike,
  CfStyleLike,
  CfvoLike,
  ConditionalFormattingLike,
} from './conditional-format';
import type { CsvReadOptionsLike, CsvWriteOptionsLike } from './csv';
import type { DefinedNameRanges } from './defined-names';
import type { CompatColor, CompatFont } from './font';
import type {
  AnchorLike,
  ImageLike,
  ImageRangeLike,
  MediaModel,
} from './image';
import type { AutoFilter as CompatAutoFilter } from './merge';
import type {
  CompatNoteMargins,
  CompatNoteObject,
  CompatNoteProtection,
} from './note';
import type { HeaderFooterLike, PageSetupLike } from './page-setup';
import type { XlsxReadOptionsLike } from './read-options';
import type { CompatRowModel } from './row-model';
import type { SheetPropertiesLike } from './sheet-properties';
import type { CompatSheetProtection } from './sheet-protection';
import type { WorkbookWriterOptionsLike } from './stream';
import type {
  CompatAlignment,
  CompatBorderEdge,
  CompatBorders,
  CompatDiagonal,
  CompatFillGradient,
  CompatFillLike,
  CompatFillPattern,
  CompatGradientStop,
  CompatStyle,
} from './style';
import type { TableColumnLike, TableLike, TableStyleLike } from './table';
import type { CompatDataValidation } from './validation';
import type {
  CompatCellValue,
  CompatErrorValue,
  CompatFormulaValue,
  CompatHyperlinkValue,
  CompatRichText,
  CompatRichTextValue,
  CompatSharedFormulaValue,
} from './value';
import type {
  BookViewModel,
  ViewCommon,
  ViewFrozen,
  ViewModel,
  ViewNormal,
  ViewSplit,
} from './view';
import type { Workbook as CompatWorkbook, SheetOptions } from './workbook';
import type { CompatWorkbookModel } from './workbook-model';
import type {
  RowBreak as CompatRowBreak,
  Worksheet as CompatWorksheet,
} from './worksheet';
import type { CompatWorksheetModel } from './worksheet-model';

/* The look of a cell. */
export type Style = CompatStyle;
export type Alignment = CompatAlignment;
export type Borders = CompatBorders;
export type Border = CompatBorderEdge;
export type BorderDiagonal = CompatDiagonal;
export type Fill = CompatFillLike;
export type FillPattern = CompatFillPattern;
/**
 * ExcelJS keeps the two gradients apart by their `gradient` word; compat
 * holds them in one shape, so both names point at it.
 */
export type FillGradientAngle = CompatFillGradient;
export type FillGradientPath = CompatFillGradient;
export type GradientStop = CompatGradientStop;
export type Color = CompatColor;
export type Font = CompatFont;
export type { BorderStyle, Protection };
export type FillPatterns = PatternType;

/* What a cell holds. */
export type CellValue = CompatCellValue;
export type CellErrorValue = CompatErrorValue;
export type RichText = CompatRichText;
export type CellRichTextValue = CompatRichTextValue;
export type CellHyperlinkValue = CompatHyperlinkValue;
export type CellFormulaValue = CompatFormulaValue;
export type CellSharedFormulaValue = CompatSharedFormulaValue;

/* Notes, which ExcelJS calls comments. */
export type Comment = CompatNoteObject;
export type CommentMargins = CompatNoteMargins;
export type CommentProtection = CompatNoteProtection;
export type CommentEditAs = NonNullable<CompatNoteObject['editAs']>;

/* Pictures. */
export type Image = ImageLike;
export type IAnchor = AnchorLike;
export type ImageRange = ImageRangeLike;
export type Media = MediaModel;
export type ImagePosition = {
  tl: { col: number; row: number };
  ext: { width: number; height: number };
};
export type ImageHyperlinkValue = { hyperlink: string; tooltip?: string };

/* The page, as it prints. */
export type PageSetup = PageSetupLike;
export type HeaderFooter = HeaderFooterLike;
export type Margins = NonNullable<PageSetupLike['margins']>;
export type PaperSize = NonNullable<PageSetupLike['paperSize']>;

/* How a sheet shows itself. */
export type WorksheetView = ViewModel;
export type WorksheetViewCommon = ViewCommon;
export type WorksheetViewNormal = ViewNormal;
export type WorksheetViewFrozen = ViewFrozen;
export type WorksheetViewSplit = ViewSplit;
export type WorkbookView = BookViewModel;
export type WorksheetProperties = SheetPropertiesLike;
export type WorksheetProtection = CompatSheetProtection;
export type WorksheetState = CompatWorksheet['state'];
export type AutoFilter = CompatAutoFilter;

/* Conditional formatting. */
export type ConditionalFormattingOptions = ConditionalFormattingLike;
export type ConditionalFormattingRule = CfRuleLike;
export type ConditionalFormattingBaseRule = CfRuleLike;
export type ExpressionRuleType = CfRuleLike;
export type CellIsRuleType = CfRuleLike;
export type Top10RuleType = CfRuleLike;
export type AboveAverageRuleType = CfRuleLike;
export type ColorScaleRuleType = CfRuleLike;
export type IconSetRuleType = CfRuleLike;
export type ContainsTextRuleType = CfRuleLike;
export type TimePeriodRuleType = CfRuleLike;
export type DataBarRuleType = CfRuleLike;
export type Cvfo = CfvoLike;
export type CfvoTypes = NonNullable<CfvoLike['type']>;
export type CellIsOperators = NonNullable<CfRuleLike['operator']>;
export type ContainsTextOperators = NonNullable<CfRuleLike['operator']>;
export type TimePeriodTypes = NonNullable<CfRuleLike['timePeriod']>;
export type IconSetTypes = NonNullable<CfRuleLike['iconSet']>;

/* Validation. */
export type DataValidation = CompatDataValidation;
export type DataValidationOperator = NonNullable<
  CompatDataValidation['operator']
>;

/* Tables. */
export type TableProperties = TableLike;
export type TableColumnProperties = TableColumnLike;
export type TableStyleProperties = TableStyleLike;

/* The models a workbook hands out. */
export type WorkbookModel = CompatWorkbookModel;
export type WorksheetModel = CompatWorksheetModel;
export type RowModel = CompatRowModel;
export type CellModel = CompatCellModel;
export type DefinedNamesRanges = DefinedNameRanges;
export type DefinedNamesModel = DefinedNameRanges[];
export type WorkbookProperties = CompatWorkbook['properties'];
export type CalculationProperties = CompatWorkbook['calcProperties'];

export type RowBreak = CompatRowBreak;
export type AddWorksheetOptions = SheetOptions;
/**
 * ExcelJS declares `Anchor` as a class and hands out no such thing at run
 * time (4.4.0, measured 2026-12-20) — it is a type there too.
 */
export type Anchor = AnchorLike;

/* Reading and writing. */
/**
 * ExcelJS's own declaration of `Buffer`, which its types give away without
 * meaning to: typed code says `file as ExcelJS.Buffer` to have `load` take
 * what it has. Here it is the bytes `writeBuffer` gives.
 */
export type Buffer = Uint8Array<ArrayBuffer>;
export type CsvReadOptions = CsvReadOptionsLike;
export type CsvWriteOptions = CsvWriteOptionsLike;
export type XlsxReadOptions = XlsxReadOptionsLike;
/**
 * ExcelJS's own adds a `zip` of JSZip's options on top; compat does not
 * use JSZip, so naming one here would promise what nothing reads. Code
 * that passes `zip` stops compiling, which is the refusal said out loud.
 */
export type XlsxWriteOptions = WorkbookWriterOptionsLike;

/** The style a conditional-format rule puts on a cell. */
export type DifferentialStyle = CfStyleLike;

/*
 * The classes, the enums and the handles, under the names ExcelJS gives
 * them in a type. A class is its instance type there as it is here; an
 * enum is the set of values it holds.
 */
export type {
  Cell,
  Column,
  DefinedNames,
  Range,
  Row,
  RowValues,
  Table,
  TableColumn,
  Workbook,
  Worksheet,
} from './index';
export type { Location } from './defined-names';
export type { Csv, Xlsx } from './workbook';
export type {
  DocumentTypeValue as DocumentType,
  ErrorValueValue as ErrorValue,
  FormulaTypeValue as FormulaType,
  ReadingOrderValue as ReadingOrder,
  RelationshipTypeValue as RelationshipType,
  ValueTypeValue as ValueType,
} from './value-type';
