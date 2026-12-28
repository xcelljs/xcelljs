/** Base class for every error thrown by xcelljs. */
export class XcellError extends Error {
  constructor(message: string, options?: ErrorOptions) {
    super(message, options);
    this.name = new.target.name;
  }
}

/** The ZIP container is malformed, unsupported, or exceeds a safety limit. */
export class ZipError extends XcellError {}

/** The XML is not well-formed or uses a construct xcelljs refuses (e.g. DOCTYPE). */
export class XmlError extends XcellError {
  constructor(
    message: string,
    /** Zero-based character offset into the parsed text, when known. */
    readonly offset?: number,
    options?: ErrorOptions,
  ) {
    super(
      offset === undefined ? message : `${message} (at offset ${offset})`,
      options,
    );
  }
}

/** The OPC package structure (content types, relationships, part names) is invalid. */
export class OpcError extends XcellError {}

/** A spreadsheet part (workbook, sheet, styles, shared strings) is malformed or unsupported. */
export class SpreadsheetError extends XcellError {}

/** A value or edit cannot be written without producing a file Excel would repair. */
export class WriteError extends XcellError {}
