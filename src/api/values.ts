/** An Excel error value (`#DIV/0!`, `#N/A`, ...) held by a cell. */
export class CellError {
  constructor(readonly code: string) {}
  toString(): string {
    return this.code;
  }
}

/** Everything a cell can hold. `null` is an empty cell. */
export type CellValue = string | number | boolean | Date | CellError | null;

export type CellType = 'empty' | 'string' | 'number' | 'boolean' | 'date' | 'error' | 'formula';

export interface Hyperlink {
  /** External URL, or "#Sheet2!A1"-style internal location. */
  target: string;
  tooltip?: string;
}

/** Internal per-cell storage. Kept small: millions of these may exist. */
export interface CellData {
  value: CellValue;
  /** Formula text without the leading "=". `value` is then the cached result. */
  formula?: string;
  /** Index into the styles part's cellXfs. */
  styleIndex?: number;
  hyperlink?: Hyperlink;
  /** Cell note (classic comment) as plain text. */
  note?: string;
}

/** Sparse cell storage for one worksheet: row → (col → data). */
export type RowsMap = Map<number, Map<number, CellData>>;

export interface RowProps {
  height?: number;
  hidden?: boolean;
}

/** One <col> definition covering columns min..max (1-based, inclusive). */
export interface ColRange {
  min: number;
  max: number;
  width?: number;
  customWidth?: boolean;
  hidden?: boolean;
  bestFit?: boolean;
  styleIndex?: number;
}

export interface PageMargins {
  left?: number;
  right?: number;
  top?: number;
  bottom?: number;
  header?: number;
  footer?: number;
}

export interface PageSetup {
  /** ECMA-376 paper size code (9 = A4, 1 = Letter). */
  paperSize?: number;
  orientation?: 'portrait' | 'landscape';
  /** Print scale percent (10–400). Ignored when fitTo* is set. */
  scale?: number;
  fitToWidth?: number;
  fitToHeight?: number;
}

export interface PrintOptions {
  gridLines?: boolean;
  headings?: boolean;
  horizontalCentered?: boolean;
  verticalCentered?: boolean;
}

export interface HeaderFooter {
  /** Raw Excel header/footer codes (&L, &C, &R, &P, &N, ...). */
  oddHeader?: string;
  oddFooter?: string;
}

/**
 * Sheet protection. Flags mirror the format's semantics: `true` means the
 * action is BLOCKED for users (Excel's defaults block everything except
 * selecting cells). `passwordHash` is the legacy 16-bit hash — set a
 * password via `ws.protect({ password })`.
 */
export interface SheetProtection {
  enabled: boolean;
  passwordHash?: string;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  objects?: boolean;
  scenarios?: boolean;
}

/** A differential style, as used by conditional formatting. */
export interface DxfStyle {
  font?: { bold?: boolean; italic?: boolean; strike?: boolean; color?: string };
  /** Solid fill color. */
  fill?: string;
  numberFormat?: string;
}

export interface CfRule {
  /** 'cellIs' | 'expression' | 'containsText' | 'colorScale' | 'dataBar' | 'iconSet' | 'top10' | 'duplicateValues' | ... */
  type: string;
  operator?: string;
  formulas?: string[];
  text?: string;
  /** Style to apply (resolved into the shared dxfs table on save). */
  style?: DxfStyle;
  /** Raw dxf index, for rules read from a file. Ignored when `style` is set. */
  dxfId?: number;
  stopIfTrue?: boolean;
  /** Lower = evaluated first. Auto-assigned when omitted. */
  priority?: number;
  /** Raw structures for graphical rules, passed through as parsed. */
  colorScale?: unknown;
  dataBar?: unknown;
  iconSet?: unknown;
}

export interface ConditionalFormatting {
  range: string;
  rules: CfRule[];
}

export interface WorksheetTable {
  /** Table name (letters, digits, underscore — no spaces). */
  name: string;
  ref: string;
  /** Column header names; must match the header row's cell values. */
  columns: string[];
  /** e.g. "TableStyleMedium9". */
  styleName?: string;
  showRowStripes?: boolean;
}

export interface DataValidation {
  /** Target range(s): "A1:A10", or space-separated "A1:A10 C1:C10". */
  range: string;
  type?: 'whole' | 'decimal' | 'list' | 'date' | 'time' | 'textLength' | 'custom';
  operator?:
    | 'between'
    | 'notBetween'
    | 'equal'
    | 'notEqual'
    | 'lessThan'
    | 'lessThanOrEqual'
    | 'greaterThan'
    | 'greaterThanOrEqual';
  formula1?: string;
  formula2?: string;
  allowBlank?: boolean;
  /** Excel quirk kept as-is: true HIDES the in-cell dropdown for lists. */
  showDropDown?: boolean;
  showInputMessage?: boolean;
  showErrorMessage?: boolean;
  promptTitle?: string;
  prompt?: string;
  errorTitle?: string;
  error?: string;
  errorStyle?: 'stop' | 'warning' | 'information';
}
