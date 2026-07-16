/**
 * Dedicated string-building writer for worksheet parts. sheetData (the hot
 * path — see docs/performance.md) is built by hand; the cold sections reuse
 * the section schemas, emitted in CT_Worksheet order.
 */
import {
  type CellData,
  CellError,
  type ColRange,
  type DataValidation,
  type HeaderFooter,
  type PageMargins,
  type PageSetup,
  type PrintOptions,
  type RowProps,
  type RowsMap,
  type SheetProtection,
} from '../api/values.js';
import { EccellenteError } from '../errors.js';
import type { Relationship } from '../opc/relationships.js';
import { dateToSerial } from '../utils/datetime.js';
import { cellRef, columnLetter, parseRange } from '../utils/ref.js';
import { type Infer, toXml } from '../xml/schema.js';
import { escapeText, XML_DECLARATION } from '../xml/write.js';
import { SPREADSHEET_NS } from './sharedStrings.js';
import { OFFICE_REL_NS } from './workbook.js';
import {
  autoFilterSchema,
  type colSchema,
  colsSchema,
  conditionalFormattingSchema,
  dataValidationsSchema,
  dataValidationToSml,
  type FilterColumn,
  freezeToPane,
  headerFooterSchema,
  type hyperlinkSchema,
  hyperlinksSchema,
  legacyDrawingSchema,
  mergeCellsSchema,
  pageMarginsSchema,
  pageSetupSchema,
  printOptionsSchema,
  type SmlCfRule,
  sheetProtectionSchema,
  sheetPrSchema,
  type sheetViewSchema,
  sheetViewsSchema,
  tablePartsSchema,
} from './worksheetXml.js';

type SheetView = Infer<typeof sheetViewSchema>;
type ColItem = Infer<typeof colSchema>;
type HyperlinkItem = Infer<typeof hyperlinkSchema>;
type SmlProtection = Infer<typeof sheetProtectionSchema>;

const HYPERLINK_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink';

/** Per-sheet relationship id allocator, deduplicating identical targets. */
export class SheetRels {
  readonly rels: Relationship[] = [];
  private readonly byKey = new Map<string, string>();

  add(type: string, target: string, targetMode?: 'External'): string {
    const key = `${type}|${target}`;
    let id = this.byKey.get(key);
    if (id === undefined) {
      id = `rId${this.rels.length + 1}`;
      this.byKey.set(key, id);
      const rel: Relationship = { id, type, target };
      if (targetMode !== undefined) rel.targetMode = targetMode;
      this.rels.push(rel);
    }
    return id;
  }
}

/** Deduplicating shared-strings table builder. */
export class SharedStringsBuilder {
  private readonly index = new Map<string, number>();
  readonly items: string[] = [];
  private refs = 0;

  add(text: string): number {
    this.refs++;
    let idx = this.index.get(text);
    if (idx === undefined) {
      idx = this.items.length;
      this.items.push(text);
      this.index.set(text, idx);
    }
    return idx;
  }

  get isEmpty(): boolean {
    return this.items.length === 0;
  }

  toXml(): string {
    let out = `${XML_DECLARATION}<sst xmlns="${SPREADSHEET_NS}" count="${this.refs}" uniqueCount="${this.items.length}">`;
    for (const item of this.items) {
      const preserve = /^\s|\s$/.test(item) ? ' xml:space="preserve"' : '';
      out += `<si><t${preserve}>${escapeText(item)}</t></si>`;
    }
    return `${out}</sst>`;
  }
}

export interface WriteWorksheetOpts {
  sst: SharedStringsBuilder;
  epoch1904: boolean;
  /**
   * Provides the cellXfs index of the default date format for Date cells
   * without an explicit style. Called lazily so workbooks without dates
   * don't grow an unused xf.
   */
  getDateStyle: () => number;
}

export interface WorksheetWriteInput {
  rows: RowsMap;
  rowProps: ReadonlyMap<number, RowProps>;
  cols: readonly ColRange[];
  merges: readonly string[];
  freezePanes?: string | undefined;
  showGridLines: boolean;
  /** ARGB. */
  tabColor?: string | undefined;
  autoFilter?: string | undefined;
  autoFilterColumns: readonly FilterColumn[];
  dataValidations: readonly DataValidation[];
  /** With dxfIds already resolved and priorities assigned. */
  conditionalFormattings: ReadonlyArray<{ sqref: string; rules: SmlCfRule[] }>;
  protection?: SheetProtection | undefined;
  pageSetup?: PageSetup | undefined;
  pageMargins?: PageMargins | undefined;
  printOptions?: PrintOptions | undefined;
  headerFooter?: HeaderFooter | undefined;
  /** rIds (in this sheet's rels) of table parts, for <tableParts>. */
  tablePartRIds: readonly string[];
  /** rId of the VML part carrying note shapes, for <legacyDrawing>. */
  legacyDrawingRId?: string | undefined;
  /** Allocator for this sheet's relationships (hyperlinks are added here). */
  rels: SheetRels;
}

export interface WorksheetWriteResult {
  xml: string;
}

export function writeWorksheetXml(
  input: WorksheetWriteInput,
  opts: WriteWorksheetOpts,
): WorksheetWriteResult {
  const { rows, rowProps } = input;
  let body = '';
  let minRow = Infinity;
  let maxRow = 0;
  let minCol = Infinity;
  let maxCol = 0;

  const hyperlinks: Array<{ ref: string; target: string; tooltip?: string }> = [];

  const rowNumbers = [...new Set([...rows.keys(), ...rowProps.keys()])].sort((a, b) => a - b);
  for (const rowNum of rowNumbers) {
    const row = rows.get(rowNum);
    const props = rowProps.get(rowNum);
    let rowXml = '';
    for (const col of row ? [...row.keys()].sort((a, b) => a - b) : []) {
      const data = row!.get(col)!;
      const cellXml = writeCell(rowNum, col, data, opts);
      if (data.hyperlink) {
        hyperlinks.push({ ref: cellRef(rowNum, col), ...data.hyperlink });
      }
      if (cellXml === '') continue;
      rowXml += cellXml;
      if (col < minCol) minCol = col;
      if (col > maxCol) maxCol = col;
    }
    let attrs = '';
    if (props?.height !== undefined) attrs += ` ht="${props.height}" customHeight="1"`;
    if (props?.hidden) attrs += ' hidden="1"';
    if (rowXml === '' && attrs === '') continue;
    body +=
      rowXml === '' ? `<row r="${rowNum}"${attrs}/>` : `<row r="${rowNum}"${attrs}>${rowXml}</row>`;
    if (rowXml !== '') {
      if (rowNum < minRow) minRow = rowNum;
      if (rowNum > maxRow) maxRow = rowNum;
    }
  }

  const dimension =
    maxRow === 0
      ? '<dimension ref="A1"/>'
      : `<dimension ref="${cellRef(minRow, minCol)}:${cellRef(maxRow, maxCol)}"/>`;

  // Cold sections via schemas, in CT_Worksheet order.
  let head = '';
  if (input.tabColor !== undefined) {
    head += toXml(sheetPrSchema, { tabColor: { rgb: input.tabColor } });
  }
  head += dimension;
  {
    const view: SheetView = { workbookViewId: 0 };
    if (!input.showGridLines) view.showGridLines = false;
    if (input.freezePanes !== undefined) view.pane = freezeToPane(input.freezePanes);
    head += toXml(sheetViewsSchema, { views: [view] });
  }
  if (input.cols.length > 0) {
    const items: ColItem[] = [...input.cols]
      .sort((a, b) => a.min - b.min)
      .map(({ styleIndex, ...rest }) =>
        styleIndex === undefined ? rest : { ...rest, style: styleIndex },
      );
    head += toXml(colsSchema, { items });
  }

  // Order below follows CT_Worksheet: sheetProtection, autoFilter,
  // mergeCells, conditionalFormatting, dataValidations, hyperlinks,
  // printOptions, pageMargins, pageSetup, headerFooter, legacyDrawing,
  // tableParts.
  let tail = '';
  if (input.protection?.enabled) {
    const { enabled, passwordHash, ...flags } = input.protection;
    const sml: SmlProtection = { sheet: true, ...flags };
    if (passwordHash !== undefined) sml.password = passwordHash;
    tail += toXml(sheetProtectionSchema, sml);
  }
  if (input.autoFilter !== undefined) {
    parseRange(input.autoFilter);
    tail += toXml(autoFilterSchema, {
      ref: input.autoFilter,
      columns: [...input.autoFilterColumns],
    });
  }
  if (input.merges.length > 0) {
    const mc = toXml(mergeCellsSchema, { items: input.merges.map((ref) => ({ ref })) });
    tail += mc.replace('<mergeCells>', `<mergeCells count="${input.merges.length}">`);
  }
  for (const cf of input.conditionalFormattings) {
    tail += toXml(conditionalFormattingSchema, { sqref: cf.sqref, rules: cf.rules });
  }
  if (input.dataValidations.length > 0) {
    const dv = toXml(dataValidationsSchema, {
      items: input.dataValidations.map(dataValidationToSml),
    });
    tail += dv.replace(
      '<dataValidations>',
      `<dataValidations count="${input.dataValidations.length}">`,
    );
  }

  if (hyperlinks.length > 0) {
    const items: HyperlinkItem[] = hyperlinks.map((h) => {
      const item: HyperlinkItem = { ref: h.ref };
      if (h.tooltip !== undefined) item.tooltip = h.tooltip;
      if (h.target.startsWith('#')) {
        item.location = h.target.slice(1);
      } else {
        item.rId = input.rels.add(HYPERLINK_REL_TYPE, h.target, 'External');
      }
      return item;
    });
    tail += toXml(hyperlinksSchema, { items });
  }

  if (input.printOptions !== undefined) {
    tail += toXml(printOptionsSchema, input.printOptions);
  }
  if (
    input.pageMargins !== undefined ||
    input.pageSetup !== undefined ||
    input.headerFooter !== undefined
  ) {
    const m = input.pageMargins ?? {};
    tail += toXml(pageMarginsSchema, {
      left: m.left ?? 0.7,
      right: m.right ?? 0.7,
      top: m.top ?? 0.75,
      bottom: m.bottom ?? 0.75,
      header: m.header ?? 0.3,
      footer: m.footer ?? 0.3,
    });
  }
  if (input.pageSetup !== undefined) {
    tail += toXml(pageSetupSchema, input.pageSetup);
  }
  if (input.headerFooter !== undefined) {
    tail += toXml(headerFooterSchema, input.headerFooter);
  }
  if (input.legacyDrawingRId !== undefined) {
    tail += toXml(legacyDrawingSchema, { rId: input.legacyDrawingRId });
  }
  if (input.tablePartRIds.length > 0) {
    const tp = toXml(tablePartsSchema, { items: input.tablePartRIds.map((rId) => ({ rId })) });
    tail += tp.replace('<tableParts>', `<tableParts count="${input.tablePartRIds.length}">`);
  }

  const xml =
    `${XML_DECLARATION}<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${OFFICE_REL_NS}">` +
    head +
    `<sheetData>${body}</sheetData>` +
    tail +
    '</worksheet>';
  return { xml };
}

export function writeCell(
  row: number,
  col: number,
  data: CellData,
  opts: WriteWorksheetOpts,
): string {
  const { value, formula, styleIndex } = data;
  const ref = columnLetter(col) + row;

  let t = '';
  let body = formula !== undefined ? `<f>${escapeText(formula)}</f>` : '';
  let s = styleIndex;

  if (value === null) {
    if (body === '' && s === undefined) return '';
  } else if (typeof value === 'number') {
    if (!Number.isFinite(value)) {
      throw new EccellenteError(
        `Cell ${ref} has a non-finite number (${value}); Excel cannot store it — use a CellError instead`,
      );
    }
    body += `<v>${value}</v>`;
  } else if (typeof value === 'string') {
    if (formula !== undefined) {
      t = ' t="str"';
      body += `<v>${escapeText(value)}</v>`;
    } else {
      t = ' t="s"';
      body += `<v>${opts.sst.add(value)}</v>`;
    }
  } else if (typeof value === 'boolean') {
    t = ' t="b"';
    body += `<v>${value ? '1' : '0'}</v>`;
  } else if (value instanceof Date) {
    body += `<v>${dateToSerial(value, opts.epoch1904)}</v>`;
    if (s === undefined) s = opts.getDateStyle();
  } else if (value instanceof CellError) {
    t = ' t="e"';
    body += `<v>${escapeText(value.code)}</v>`;
  }

  const sAttr = s !== undefined ? ` s="${s}"` : '';
  return body === '' ? `<c r="${ref}"${sAttr}${t}/>` : `<c r="${ref}"${sAttr}${t}>${body}</c>`;
}
