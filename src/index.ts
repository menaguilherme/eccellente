// Public API

export { Cell } from './api/cell.js';
export {
  type AlignmentStyle,
  type BorderEdgeInput,
  type BorderInput,
  type CellStyle,
  type ColorInput,
  type FillStyle,
  type FontStyle,
  StyleRegistry,
} from './api/style.js';
export {
  CellError,
  type CellType,
  type CellValue,
  type CfRule,
  type ColRange,
  type ConditionalFormatting,
  type DataValidation,
  type DxfStyle,
  type HeaderFooter,
  type Hyperlink,
  type PageMargins,
  type PageSetup,
  type PrintOptions,
  type RowProps,
  type SheetProtection,
  type WorksheetTable,
} from './api/values.js';
export { Workbook } from './api/workbook.js';
export { Worksheet } from './api/worksheet.js';
export { EccellenteError } from './errors.js';
export { ContentTypes } from './opc/contentTypes.js';
// OPC container
export { OpcPackage } from './opc/package.js';
export {
  parseRelationships,
  REL_TYPE,
  type Relationship,
  writeRelationships,
} from './opc/relationships.js';
export { readArchive, writeArchive } from './opc/zip.js';
export { readWorkbook, readWorkbookSync } from './read/readWorkbook.js';
export { openWorkbookStream, type StreamRow, WorkbookStream } from './read/streamRead.js';
export {
  BUILTIN_FORMATS,
  isDateFormat,
  isDurationFormat,
  NumberFormats,
} from './sml/numberFormats.js';
// SpreadsheetML parts
export {
  parseSharedStrings,
  plainText,
  type SharedStrings,
  SPREADSHEET_NS,
  type StringItem,
  writeSharedStrings,
} from './sml/sharedStrings.js';
export {
  type Border,
  type BorderStyle,
  type Color,
  type Fill,
  type Font,
  parseStyleSheet,
  type StyleSheet,
  writeFont,
  type Xf,
} from './sml/styles.js';
export { dateToSerial, serialToDate } from './utils/datetime.js';
export { hashPassword } from './utils/protection.js';
export {
  cellRef,
  columnIndex,
  columnLetter,
  MAX_COL,
  MAX_ROW,
  parseCellRef,
  parseRange,
} from './utils/ref.js';
export {
  type StreamingRowOpts,
  StreamingWorkbookWriter,
  StreamingWorksheet,
} from './write/streamWrite.js';
export { parseXml } from './xml/parse.js';
export { type SaxHandlers, SaxParser, XmlSyntaxError } from './xml/sax.js';
// XML schema engine
export {
  type AttrType,
  attr,
  Bool,
  child,
  ElementSchema,
  element,
  Float,
  flagChild,
  fromXml,
  type Infer,
  Int,
  oneOf,
  Str,
  seq,
  text,
  textChild,
  toXml,
  toXmlDocument,
  valChild,
  wrappedSeq,
  XmlSchemaError,
} from './xml/schema.js';
export type { XmlElement } from './xml/types.js';
