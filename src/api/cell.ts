import { EccellenteError } from '../errors.js';
import { cellRef } from '../utils/ref.js';
import type { CellStyle } from './style.js';
import { type CellData, CellError, type CellType, type CellValue } from './values.js';
import type { Worksheet } from './worksheet.js';

/**
 * A lightweight view over one cell position. Cells are created on demand by
 * `worksheet.cell(...)` and hold no data themselves — reading and writing
 * goes straight to the worksheet's compact storage.
 */
export class Cell {
  constructor(
    private readonly ws: Worksheet,
    readonly row: number,
    readonly col: number,
  ) {}

  /** "B3"-style reference of this cell. */
  get ref(): string {
    return cellRef(this.row, this.col);
  }

  get value(): CellValue {
    return this.data?.value ?? null;
  }

  /**
   * Set the cell's value. Clears any formula (the value becomes literal);
   * to set a formula, assign `cell.formula` instead.
   */
  set value(v: CellValue) {
    if (typeof v === 'number' && !Number.isFinite(v)) {
      throw new EccellenteError(
        `Cannot set ${this.ref} to ${v}: Excel has no representation for it (use new CellError("#NUM!") if you mean an error)`,
      );
    }
    const data = this.ensureData();
    data.value = v;
    delete data.formula;
    this.pruneIfEmpty(data);
  }

  /** Formula text without the leading "=" (e.g. "SUM(A1:A3)"), if any. */
  get formula(): string | undefined {
    return this.data?.formula;
  }

  /** Set a formula. The current value, if any, is kept as the cached result. */
  set formula(f: string | undefined) {
    if (f === undefined) {
      const data = this.data;
      if (data) {
        delete data.formula;
        this.pruneIfEmpty(data);
      }
      return;
    }
    const text = f.startsWith('=') ? f.slice(1) : f;
    this.ensureData().formula = text;
  }

  /**
   * The cell's style as a plain object, decoded from the workbook's shared
   * style tables. Undefined for unstyled cells.
   */
  get style(): CellStyle | undefined {
    const idx = this.data?.styleIndex;
    return idx === undefined ? undefined : this.ws._styles.styleAt(idx);
  }

  /**
   * Style the cell: `cell.style = { font: { bold: true }, fill: '#FFE0B2' }`.
   * The object is resolved and deduplicated into the workbook's style tables
   * immediately; later mutation of the assigned object has no effect.
   */
  set style(style: CellStyle | undefined) {
    if (style === undefined) {
      const data = this.data;
      if (data) {
        delete data.styleIndex;
        this.pruneIfEmpty(data);
      }
      return;
    }
    this.ensureData().styleIndex = this.ws._styles.indexFor(style);
  }

  /**
   * Hyperlink target: an external URL, or "#Sheet2!A1"-style for internal
   * links. Independent of the cell's value (set both for a labeled link).
   */
  get hyperlink(): string | undefined {
    return this.data?.hyperlink?.target;
  }

  set hyperlink(target: string | undefined) {
    if (target === undefined) {
      const data = this.data;
      if (data) {
        delete data.hyperlink;
        this.pruneIfEmpty(data);
      }
      return;
    }
    this.ensureData().hyperlink = { target };
  }

  /** Like `cell.hyperlink = target`, with a hover tooltip. */
  setHyperlink(target: string, opts?: { tooltip?: string }): void {
    const link: { target: string; tooltip?: string } = { target };
    if (opts?.tooltip !== undefined) link.tooltip = opts.tooltip;
    this.ensureData().hyperlink = link;
  }

  /** The cell's note (classic comment) as plain text. */
  get note(): string | undefined {
    return this.data?.note;
  }

  set note(text: string | undefined) {
    if (text === undefined) {
      const data = this.data;
      if (data) {
        delete data.note;
        this.pruneIfEmpty(data);
      }
      return;
    }
    this.ensureData().note = text;
  }

  get type(): CellType {
    const data = this.data;
    if (!data) return 'empty';
    if (data.formula !== undefined) return 'formula';
    const v = data.value;
    if (v === null) return 'empty';
    if (typeof v === 'string') return 'string';
    if (typeof v === 'number') return 'number';
    if (typeof v === 'boolean') return 'boolean';
    if (v instanceof Date) return 'date';
    if (v instanceof CellError) return 'error';
    return 'empty';
  }

  private get data(): CellData | undefined {
    return this.ws._rows.get(this.row)?.get(this.col);
  }

  private ensureData(): CellData {
    let row = this.ws._rows.get(this.row);
    if (!row) {
      row = new Map();
      this.ws._rows.set(this.row, row);
    }
    let data = row.get(this.col);
    if (!data) {
      data = { value: null };
      row.set(this.col, data);
    }
    return data;
  }

  private pruneIfEmpty(data: CellData): void {
    if (
      data.value === null &&
      data.formula === undefined &&
      data.styleIndex === undefined &&
      data.hyperlink === undefined &&
      data.note === undefined
    ) {
      const row = this.ws._rows.get(this.row);
      row?.delete(this.col);
      if (row?.size === 0) this.ws._rows.delete(this.row);
    }
  }
}
