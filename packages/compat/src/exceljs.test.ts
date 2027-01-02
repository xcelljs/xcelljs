import type {
  Alignment,
  Border,
  Borders,
  CellValue,
  Color,
  Comment,
  ConditionalFormattingOptions,
  Csv,
  DataValidation,
  Fill,
  Font,
  HeaderFooter,
  Image,
  Location,
  Margins,
  PageSetup,
  RichText,
  Style,
  TableProperties,
  WorksheetProperties,
  WorksheetView,
  Xlsx,
} from './index';

import { describe, expect, it } from 'vitest';

import ExcelJS, {
  DocumentType,
  ErrorValue,
  ReadingOrder,
  RelationshipType,
  ValueType,
  Workbook,
} from './index';

/**
 * This is a **type** test as much as a running one. Every line below is
 * written the way ExcelJS code is written — the same file compiles
 * against ExcelJS 4.4.0 itself (checked 2026-12-20) — so if a name goes
 * missing or an alias drifts from what compat accepts, `tsc` says so.
 */
describe('the names ExcelJS hands out', () => {
  it('takes rows of objects with a type of their own', async () => {
    // ExcelJS's types say `any` for a row. An `interface` has no index
    // signature, so anything tighter turns typed rows down.
    interface Order {
      id: number;
      who?: string;
    }
    const orders: Order[] = [{ id: 1, who: 'a' }, { id: 2 }];
    const cells: unknown[] = ['x', 1];
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('S');
    ws.columns = [{ key: 'id' }, { key: 'who' }];
    ws.addRow(orders[0]);
    ws.addRows(orders);
    ws.insertRow(1, orders[1]);
    ws.insertRows(1, orders);
    ws.spliceRows(1, 1, cells);
    ws.spliceColumns(3, 0, cells);
    ws.getRow(1).splice(4, 1, ...cells);
    expect(ws.getSheetValues()).toHaveLength(7);

    const other = wb.addWorksheet('T');
    const rows: unknown[][] = orders.map((order) => [order.id]);
    const table = other.addTable({
      name: 'Orders',
      ref: 'A1',
      headerRow: true,
      columns: [{ name: 'n' }],
      rows,
    });
    table.addRow(cells.slice(1));
    table.addColumn({ name: 'm' }, cells);
    table.commit();
    expect(other.getCell('A4').value).toBe(1);

    const errorStyle: string = 'warning';
    ws.getCell('J1').dataValidation = {
      type: 'list',
      formulae: ['"a"'],
      errorStyle,
    };
    ws.getCell('J2').value = { formula: '1+1', result: 2, date1904: false };
    expect(ws.getCell('J2').value).toEqual({ formula: '1+1', result: 2 });
    const bytes: ExcelJS.Buffer = await wb.xlsx.writeBuffer();
    await new Workbook().xlsx.load(bytes);
  });

  it('takes a sheet built the way ExcelJS code builds one', async () => {
    const colour: Partial<Color> = { argb: 'FFFF0000' };
    const font: Partial<Font> = { bold: true, color: colour };
    const edge: Partial<Border> = { style: 'thin', color: colour };
    const borders: Partial<Borders> = { top: edge, left: edge };
    const alignment: Partial<Alignment> = {
      horizontal: 'right',
      wrapText: true,
    };
    const fill: Fill = { type: 'pattern', pattern: 'solid', fgColor: colour };
    const style: Partial<Style> = {
      font,
      border: borders,
      alignment,
      fill,
      numFmt: '0.00',
    };
    const value: CellValue = 42;
    const rich: RichText = { text: 'a', font };

    const wb: ExcelJS.Workbook = new Workbook();
    const ws = wb.addWorksheet('S');
    ws.getCell('A1').value = value;
    ws.getCell('A1').font = style.font!;
    ws.getCell('A1').border = borders;
    ws.getCell('A1').alignment = alignment;
    ws.getCell('A1').fill = fill;
    ws.getCell('A2').value = { richText: [rich] };

    const note: Comment = { texts: [rich] };
    ws.getCell('A3').note = note;

    const view: Partial<WorksheetView> = {
      state: 'frozen',
      xSplit: 1,
      ySplit: 1,
    };
    ws.views = [view as WorksheetView];
    const props: Partial<WorksheetProperties> = { tabColor: colour };
    // compat refuses a whole new `properties` bucket (see
    // apps/docs/migration.md); the names go on one at a time.
    ws.properties.tabColor = props.tabColor;
    const page: Partial<PageSetup> = { orientation: 'landscape' };
    ws.pageSetup = { ...ws.pageSetup, ...page };
    const margins: Margins = {
      top: 1,
      left: 1,
      bottom: 1,
      right: 1,
      header: 1,
      footer: 1,
    };
    ws.pageSetup.margins = margins;
    const hf: Partial<HeaderFooter> = { oddHeader: '&Cx' };
    ws.headerFooter = { ...ws.headerFooter, ...hf };

    const table: TableProperties = {
      name: 'T',
      ref: 'C1',
      headerRow: true,
      columns: [{ name: 'n' }],
      rows: [[1]],
    };
    ws.addTable(table);

    const validation: DataValidation = {
      type: 'list',
      allowBlank: true,
      formulae: ['"a,b"'],
    };
    ws.getCell('E1').dataValidation = validation;

    const cf: ConditionalFormattingOptions = {
      ref: 'F1:F9',
      rules: [
        {
          type: 'expression',
          priority: 1,
          formulae: ['TRUE'],
          style: { font },
        },
      ],
    };
    ws.addConditionalFormatting(cf);

    const image: Image = {
      extension: 'png',
      base64:
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
    };
    const id = wb.addImage(image);
    ws.addImage(id, 'H1:I5');

    const where: Location = { top: 1, left: 1, bottom: 2, right: 2 };
    const xlsx: Xlsx = wb.xlsx;
    const csv: Csv = wb.csv;

    expect(ws.getCell('A1').value).toBe(42);
    expect(ws.getCell('A1').font).toEqual(font);
    expect(ws.getCell('A1').alignment).toEqual(alignment);
    expect(ws.getCell('A2').value).toEqual({ richText: [rich] });
    expect(ws.getTable('T')).toBeDefined();
    expect(where.top).toBe(1);
    expect(xlsx).toBeDefined();
    expect(csv).toBeDefined();
    expect(style.numFmt).toBe('0.00');
    expect(edge.style).toBe('thin');
    expect(colour.argb).toBe('FFFF0000');
    expect(view.state).toBe('frozen');
    expect(props.tabColor).toEqual(colour);
    expect(page.orientation).toBe('landscape');
    expect(hf.oddHeader).toBe('&Cx');
    expect(margins.top).toBe(1);
    expect(validation.type).toBe('list');
    expect(cf.ref).toBe('F1:F9');
    expect(image.extension).toBe('png');
    expect(id).toBe(0);
    expect(fill.type).toBe('pattern');
    expect(borders.top).toEqual(edge);
    expect(value).toBe(42);
    expect(table.name).toBe('T');
    expect(note.texts).toEqual([rich]);
    // And the file it writes is a file.
    expect((await wb.xlsx.writeBuffer()).byteLength).toBeGreaterThan(0);
  });

  it('hands out the enums ExcelJS hands out at run time', () => {
    // ExcelJS's own `excel.js` exports these five (4.4.0, measured
    // 2026-12-20), so code that moved over can still read them.
    expect(ErrorValue.Ref).toBe('#REF!');
    expect(ReadingOrder.RightToLeft).toBe(2);
    expect(RelationshipType.Worksheet).toBe(2);
    expect(DocumentType.Xlsx).toBe(1);
    expect(ValueType.Number).toBe(2);
    // And the default import carries them, as `ExcelJS.ErrorValue` does.
    expect(ExcelJS.ErrorValue).toBe(ErrorValue);
    expect(ExcelJS.ReadingOrder).toBe(ReadingOrder);
    expect(ExcelJS.RelationshipType).toBe(RelationshipType);
    expect(ExcelJS.DocumentType).toBe(DocumentType);
  });

  it('answers to its names in a type, as ExcelJS does', () => {
    // ExcelJS's types are a namespace merged with its default export;
    // compat's default export is an object with a namespace of types
    // merged onto it, so the README's own form reads the same.
    const book: ExcelJS.Workbook = new Workbook();
    const kind: ExcelJS.ValueType = ValueType.Number;
    const paint: ExcelJS.Fill = { type: 'pattern', pattern: 'solid' };
    expect(book).toBeInstanceOf(Workbook);
    expect(kind).toBe(2);
    expect(paint.type).toBe('pattern');
  });
});
