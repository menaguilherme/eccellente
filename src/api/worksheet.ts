import { EccellenteError } from '../errors.js';
import { validateTableName } from '../sml/tables.js';
import type { SheetState } from '../sml/workbook.js';
import type { FilterColumn } from '../sml/worksheetXml.js';
import { hashPassword } from '../utils/protection.js';
import { cellRef, columnIndex, MAX_COL, MAX_ROW, parseCellRef, parseRange } from '../utils/ref.js';
import { Cell } from './cell.js';
import { displayColor, normalizeColor, StyleRegistry } from './style.js';
import type {
  ColRange,
  ConditionalFormatting,
  DataValidation,
  HeaderFooter,
  PageMargins,
  PageSetup,
  PrintOptions,
  RowProps,
  RowsMap,
  SheetProtection,
  WorksheetTable,
} from './values.js';

const FORBIDDEN_NAME_CHARS = /[\\/?*[\]:]/;

export function validateSheetName(name: string): void {
  if (name.length === 0) {
    throw new EccellenteError('Sheet name cannot be empty');
  }
  if (name.length > 31) {
    throw new EccellenteError(
      `Sheet name exceeds 31 characters (Excel limit): "${name}" has ${name.length}`,
    );
  }
  const bad = name.match(FORBIDDEN_NAME_CHARS);
  if (bad) {
    throw new EccellenteError(
      `Sheet name "${name}" contains "${bad[0]}" which Excel does not allow (\\ / ? * [ ] :)`,
    );
  }
  if (name.startsWith("'") || name.endsWith("'")) {
    throw new EccellenteError(`Sheet name "${name}" cannot start or end with an apostrophe`);
  }
}

export class Worksheet {
  /** Internal sparse storage (row → col → data). Not part of the public API. */
  readonly _rows: RowsMap;
  readonly state: SheetState;
  /** sheetId from the workbook part; stable across load/save. */
  readonly _sheetId: number;
  /** The owning workbook's style tables. */
  readonly _styles: StyleRegistry;
  /** Per-row height/hidden settings. */
  readonly _rowProps: Map<number, RowProps>;
  /** <col> definitions (ranges, as stored in the format). */
  _cols: ColRange[];
  private _merges: string[] = [];
  private _tabColor: string | undefined; // ARGB
  private _freezePanes: string | undefined;
  private _name: string;

  /** Grid lines visibility in the UI (not printing). */
  showGridLines = true;
  /** AutoFilter range like "A1:D10", or undefined. */
  autoFilter: string | undefined;
  /** Raw per-column autofilter conditions (preserved from read; see setAutoFilterValues). */
  _autoFilterColumns: FilterColumn[] = [];
  /** Data validation rules. Mutate freely or use addDataValidation(). */
  dataValidations: DataValidation[] = [];
  /** Conditional formatting blocks (use addConditionalFormatting()). */
  conditionalFormattings: ConditionalFormatting[] = [];
  /** Tables (ListObjects); use addTable(). */
  tables: WorksheetTable[] = [];
  /** Sheet protection; use protect()/unprotect(). */
  protection: SheetProtection | undefined;
  pageSetup: PageSetup | undefined;
  pageMargins: PageMargins | undefined;
  printOptions: PrintOptions | undefined;
  headerFooter: HeaderFooter | undefined;

  constructor(
    name: string,
    opts?: {
      rows?: RowsMap;
      state?: SheetState;
      sheetId?: number;
      styles?: StyleRegistry;
      rowProps?: Map<number, RowProps>;
      cols?: ColRange[];
    },
  ) {
    validateSheetName(name);
    this._name = name;
    this._rows = opts?.rows ?? new Map();
    this.state = opts?.state ?? 'visible';
    this._sheetId = opts?.sheetId ?? 0;
    this._styles = opts?.styles ?? new StyleRegistry();
    this._rowProps = opts?.rowProps ?? new Map();
    this._cols = opts?.cols ?? [];
  }

  get name(): string {
    return this._name;
  }

  /**
   * Cell view by "A1"-style reference or (row, col) pair, both 1-based.
   * Always succeeds within sheet bounds — empty cells read as value null.
   */
  cell(ref: string): Cell;
  cell(row: number, col: number): Cell;
  cell(refOrRow: string | number, col?: number): Cell {
    if (typeof refOrRow === 'string') {
      const addr = parseCellRef(refOrRow);
      return new Cell(this, addr.row, addr.col);
    }
    if (col === undefined) {
      throw new EccellenteError('cell(row, col) needs both coordinates — or use cell("A1")');
    }
    if (!Number.isInteger(refOrRow) || refOrRow < 1 || refOrRow > MAX_ROW) {
      throw new EccellenteError(`Invalid row ${refOrRow} (rows go from 1 to ${MAX_ROW})`);
    }
    if (!Number.isInteger(col) || col < 1 || col > MAX_COL) {
      throw new EccellenteError(`Invalid column ${col} (columns go from 1 to ${MAX_COL})`);
    }
    return new Cell(this, refOrRow, col);
  }

  /** Highest row number containing data, or 0 when the sheet is empty. */
  get maxRow(): number {
    let max = 0;
    for (const r of this._rows.keys()) if (r > max) max = r;
    return max;
  }

  /** Highest column number containing data, or 0 when the sheet is empty. */
  get maxColumn(): number {
    let max = 0;
    for (const row of this._rows.values()) {
      for (const c of row.keys()) if (c > max) max = c;
    }
    return max;
  }

  /** Used range like "A1:C3", or undefined for an empty sheet. */
  get dimensions(): string | undefined {
    let minRow = Infinity;
    let maxRow = 0;
    let minCol = Infinity;
    let maxCol = 0;
    for (const [r, row] of this._rows) {
      if (row.size === 0) continue;
      if (r < minRow) minRow = r;
      if (r > maxRow) maxRow = r;
      for (const c of row.keys()) {
        if (c < minCol) minCol = c;
        if (c > maxCol) maxCol = c;
      }
    }
    if (maxRow === 0) return undefined;
    return `${cellRef(minRow, minCol)}:${cellRef(maxRow, maxCol)}`;
  }

  /** Iterate rows that contain data, in order. */
  *rows(): IterableIterator<{ number: number; cells: Cell[] }> {
    const numbers = [...this._rows.keys()].sort((a, b) => a - b);
    for (const n of numbers) {
      const row = this._rows.get(n)!;
      const cols = [...row.keys()].sort((a, b) => a - b);
      yield { number: n, cells: cols.map((c) => new Cell(this, n, c)) };
    }
  }

  /** Rename the sheet (validated; uniqueness is checked by the workbook). */
  rename(name: string): void {
    validateSheetName(name);
    this._name = name;
  }

  // -------------------------------------------------------------------------
  // Merges
  // -------------------------------------------------------------------------

  get merges(): readonly string[] {
    return this._merges;
  }

  /** Merge a range like "A1:C3". Overlapping merges are rejected, as in Excel. */
  mergeCells(range: string): void {
    const next = parseRange(range);
    if (next.start.row === next.end.row && next.start.col === next.end.col) {
      throw new EccellenteError(`Cannot merge "${range}": a merge needs at least two cells`);
    }
    for (const existing of this._merges) {
      const cur = parseRange(existing);
      const disjoint =
        next.end.row < cur.start.row ||
        next.start.row > cur.end.row ||
        next.end.col < cur.start.col ||
        next.start.col > cur.end.col;
      if (!disjoint) {
        throw new EccellenteError(
          `Cannot merge "${range}": it overlaps existing merge "${existing}"`,
        );
      }
    }
    this._merges.push(range.toUpperCase());
  }

  /** Remove a merge previously added with the exact same range. */
  unmergeCells(range: string): void {
    const target = range.toUpperCase();
    const idx = this._merges.indexOf(target);
    if (idx === -1) {
      throw new EccellenteError(
        `No merge "${range}" to remove. Current merges: ${this._merges.join(', ') || '(none)'}`,
      );
    }
    this._merges.splice(idx, 1);
  }

  // -------------------------------------------------------------------------
  // Column widths / row heights
  // -------------------------------------------------------------------------

  /** Width in Excel's character units (like the column-header drag in Excel). */
  setColumnWidth(col: number | string, width: number): void {
    if (!(width > 0)) {
      throw new EccellenteError(`Invalid column width ${width} (must be > 0)`);
    }
    this.setColProps(this.colIndexOf(col), { width, customWidth: true });
  }

  columnWidth(col: number | string): number | undefined {
    return this.colRangeFor(this.colIndexOf(col))?.width;
  }

  setColumnHidden(col: number | string, hidden = true): void {
    this.setColProps(this.colIndexOf(col), { hidden });
  }

  isColumnHidden(col: number | string): boolean {
    return this.colRangeFor(this.colIndexOf(col))?.hidden ?? false;
  }

  /** Height in points. */
  setRowHeight(row: number, height: number): void {
    if (!(height > 0)) {
      throw new EccellenteError(`Invalid row height ${height} (must be > 0)`);
    }
    this.rowPropsFor(row).height = height;
  }

  rowHeight(row: number): number | undefined {
    return this._rowProps.get(row)?.height;
  }

  setRowHidden(row: number, hidden = true): void {
    this.rowPropsFor(row).hidden = hidden;
  }

  isRowHidden(row: number): boolean {
    return this._rowProps.get(row)?.hidden ?? false;
  }

  // -------------------------------------------------------------------------
  // View: freeze panes, grid lines, tab color
  // -------------------------------------------------------------------------

  /**
   * First unfrozen cell: "B2" freezes row 1 and column A; "A2" freezes only
   * row 1. Set to undefined to unfreeze.
   */
  get freezePanes(): string | undefined {
    return this._freezePanes;
  }

  set freezePanes(ref: string | undefined) {
    if (ref === undefined) {
      this._freezePanes = undefined;
      return;
    }
    const addr = parseCellRef(ref);
    if (addr.row === 1 && addr.col === 1) {
      this._freezePanes = undefined; // A1 = nothing frozen
      return;
    }
    this._freezePanes = cellRef(addr.row, addr.col);
  }

  /** Sheet tab color as "#RRGGBB", or undefined. */
  get tabColor(): string | undefined {
    return this._tabColor === undefined ? undefined : displayColor(this._tabColor);
  }

  set tabColor(color: string | undefined) {
    this._tabColor = color === undefined ? undefined : normalizeColor(color);
  }

  // -------------------------------------------------------------------------
  // Data validation
  // -------------------------------------------------------------------------

  /** Add a validation rule, checking the range parses. */
  addDataValidation(dv: DataValidation): void {
    for (const part of dv.range.split(' ')) parseRange(part);
    this.dataValidations.push(dv);
  }

  // -------------------------------------------------------------------------
  // Conditional formatting, tables, protection, autofilter values
  // -------------------------------------------------------------------------

  /**
   * Add conditional formatting:
   * `ws.addConditionalFormatting({ range: 'B2:B99', rules: [{ type: 'cellIs',
   *  operator: 'lessThan', formulas: ['0'], style: { font: { color: '#9C0006' },
   *  fill: '#FFC7CE' } }] })`
   */
  addConditionalFormatting(cf: ConditionalFormatting): void {
    for (const part of cf.range.split(' ')) parseRange(part);
    if (cf.rules.length === 0) {
      throw new EccellenteError('Conditional formatting needs at least one rule');
    }
    this.conditionalFormattings.push(cf);
  }

  /**
   * Add a table over `ref`. Column names default to the header row's cell
   * values (or "Column1..N"); they must match what is in the cells, or Excel
   * will repair the file.
   */
  addTable(opts: { name: string; ref: string; columns?: string[]; styleName?: string }): void {
    validateTableName(opts.name);
    if (this.tables.some((t) => t.name.toLowerCase() === opts.name.toLowerCase())) {
      throw new EccellenteError(`Sheet already has a table named "${opts.name}"`);
    }
    const { start, end } = parseRange(opts.ref);
    const width = end.col - start.col + 1;
    let columns = opts.columns;
    if (columns === undefined) {
      columns = [];
      for (let c = start.col; c <= end.col; c++) {
        const v = this.cell(start.row, c).value;
        columns.push(typeof v === 'string' && v !== '' ? v : `Column${c - start.col + 1}`);
      }
    }
    if (columns.length !== width) {
      throw new EccellenteError(
        `Table "${opts.name}" spans ${width} columns but ${columns.length} names were given`,
      );
    }
    if (new Set(columns.map((c) => c.toLowerCase())).size !== columns.length) {
      throw new EccellenteError(`Table "${opts.name}" has duplicate column names`);
    }
    const table: WorksheetTable = { name: opts.name, ref: opts.ref.toUpperCase(), columns };
    if (opts.styleName !== undefined) table.styleName = opts.styleName;
    this.tables.push(table);
  }

  /** Protect the sheet. Flags follow the format: true = blocked for users. */
  protect(
    opts?: { password?: string } & Partial<Omit<SheetProtection, 'enabled' | 'passwordHash'>>,
  ): void {
    const { password, ...flags } = opts ?? {};
    const protection: SheetProtection = { enabled: true, ...flags };
    if (password !== undefined) protection.passwordHash = hashPassword(password);
    this.protection = protection;
  }

  unprotect(): void {
    this.protection = undefined;
  }

  /**
   * Filter a column of the autofilter range to a set of values. `colId` is
   * 0-based within the autofilter range. Note: Excel stores the *criteria*;
   * rows are not hidden automatically — Excel applies them on open.
   */
  setAutoFilterValues(colId: number, values: string[]): void {
    if (this.autoFilter === undefined) {
      throw new EccellenteError('Set ws.autoFilter to a range before adding filter criteria');
    }
    this._autoFilterColumns = this._autoFilterColumns.filter((c) => c.colId !== colId);
    this._autoFilterColumns.push({
      colId,
      filters: { items: values.map((val) => ({ val })) },
    });
  }

  // -------------------------------------------------------------------------

  private colIndexOf(col: number | string): number {
    if (typeof col === 'string') return columnIndex(col);
    if (!Number.isInteger(col) || col < 1 || col > MAX_COL) {
      throw new EccellenteError(`Invalid column ${col} (columns go from 1 to ${MAX_COL})`);
    }
    return col;
  }

  private colRangeFor(col: number): ColRange | undefined {
    return this._cols.find((r) => r.min <= col && col <= r.max);
  }

  /** Apply props to one column, splitting any range that covers it. */
  private setColProps(col: number, props: Partial<ColRange>): void {
    const idx = this._cols.findIndex((r) => r.min <= col && col <= r.max);
    if (idx === -1) {
      this._cols.push({ min: col, max: col, ...props });
      return;
    }
    const range = this._cols[idx]!;
    const single: ColRange = { ...range, min: col, max: col, ...props };
    const replacement: ColRange[] = [];
    if (range.min < col) replacement.push({ ...range, max: col - 1 });
    replacement.push(single);
    if (range.max > col) replacement.push({ ...range, min: col + 1 });
    this._cols.splice(idx, 1, ...replacement);
  }

  private rowPropsFor(row: number): RowProps {
    if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) {
      throw new EccellenteError(`Invalid row ${row} (rows go from 1 to ${MAX_ROW})`);
    }
    let props = this._rowProps.get(row);
    if (!props) {
      props = {};
      this._rowProps.set(row, props);
    }
    return props;
  }
}
