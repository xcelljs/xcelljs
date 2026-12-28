import { describe, expect, it } from 'vitest';

import ExcelJS, {
  Cell,
  Column,
  DocumentType,
  ErrorValue,
  FormulaType,
  ReadingOrder,
  RelationshipType,
  Row,
  ValueType,
  Workbook,
  WorkbookReader,
  WorkbookWriter,
  Worksheet,
  stream,
} from './index';

describe('the package entry point', () => {
  it('is the namespace ExcelJS code imports as one object', () => {
    // `import ExcelJS from 'exceljs'; new ExcelJS.Workbook()` is how the
    // ExcelJS README writes it, so the default export carries the same names.
    expect(ExcelJS).toEqual({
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
    });
    // `new ExcelJS.stream.xlsx.WorkbookWriter(…)`, as the README writes it.
    expect(ExcelJS.stream.xlsx.WorkbookWriter).toBe(WorkbookWriter);
    expect(ExcelJS.stream.xlsx.WorkbookReader).toBe(WorkbookReader);
    expect(new ExcelJS.Workbook().addWorksheet('S')).toBeInstanceOf(Worksheet);
  });
});
