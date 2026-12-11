/**
 * Schemas for the cold (non-sheetData) sections of a worksheet part, plus
 * conversions between them and the public worksheet model.
 */

import type { DataValidation } from '../api/values.js';
import { cellRef, parseCellRef } from '../utils/ref.js';
import {
  attr,
  Bool,
  child,
  element,
  Float,
  type Infer,
  Int,
  oneOf,
  Str,
  seq,
  text,
  textChild,
} from '../xml/schema.js';
import { colorSchema } from './styles.js';

export const sheetPrSchema = element('sheetPr', {
  tabColor: child(element('tabColor', colorSchema.shape)).optional(),
});

export const paneSchema = element('pane', {
  xSplit: attr(Float).optional(),
  ySplit: attr(Float).optional(),
  topLeftCell: attr(Str).optional(),
  activePane: attr(oneOf('bottomRight', 'topRight', 'bottomLeft', 'topLeft')).optional(),
  state: attr(oneOf('split', 'frozen', 'frozenSplit')).optional(),
});

export type Pane = Infer<typeof paneSchema>;

export const sheetViewSchema = element('sheetView', {
  tabSelected: attr(Bool).optional(),
  showGridLines: attr(Bool).optional(),
  workbookViewId: attr(Int).default(0),
  pane: child(paneSchema).optional(),
});

export const sheetViewsSchema = element('sheetViews', {
  views: seq(sheetViewSchema),
});

export const colSchema = element('col', {
  min: attr(Int),
  max: attr(Int),
  width: attr(Float).optional(),
  customWidth: attr(Bool).optional(),
  hidden: attr(Bool).optional(),
  bestFit: attr(Bool).optional(),
  style: attr(Int).optional(),
});

export const colsSchema = element('cols', { items: seq(colSchema) });

const filterColumnSchema = element('filterColumn', {
  colId: attr(Int),
  hiddenButton: attr(Bool).optional(),
  filters: child(
    element('filters', {
      blank: attr(Bool).optional(),
      items: seq(element('filter', { val: attr(Str) })),
    }),
  ).optional(),
  customFilters: child(
    element('customFilters', {
      and: attr(Bool).optional(),
      items: seq(
        element('customFilter', { operator: attr(Str).optional(), val: attr(Str).optional() }),
      ),
    }),
  ).optional(),
});

export type FilterColumn = Infer<typeof filterColumnSchema>;

export const autoFilterSchema = element('autoFilter', {
  ref: attr(Str).optional(),
  columns: seq(filterColumnSchema),
});

export const sheetProtectionSchema = element('sheetProtection', {
  sheet: attr(Bool).optional(),
  password: attr(Str).optional(),
  algorithmName: attr(Str).optional(),
  hashValue: attr(Str).optional(),
  saltValue: attr(Str).optional(),
  spinCount: attr(Int).optional(),
  objects: attr(Bool).optional(),
  scenarios: attr(Bool).optional(),
  formatCells: attr(Bool).optional(),
  formatColumns: attr(Bool).optional(),
  formatRows: attr(Bool).optional(),
  insertColumns: attr(Bool).optional(),
  insertRows: attr(Bool).optional(),
  insertHyperlinks: attr(Bool).optional(),
  deleteColumns: attr(Bool).optional(),
  deleteRows: attr(Bool).optional(),
  selectLockedCells: attr(Bool).optional(),
  sort: attr(Bool).optional(),
  autoFilter: attr(Bool).optional(),
  pivotTables: attr(Bool).optional(),
  selectUnlockedCells: attr(Bool).optional(),
});

export const printOptionsSchema = element('printOptions', {
  horizontalCentered: attr(Bool).optional(),
  verticalCentered: attr(Bool).optional(),
  headings: attr(Bool).optional(),
  gridLines: attr(Bool).optional(),
});

export const pageMarginsSchema = element('pageMargins', {
  left: attr(Float),
  right: attr(Float),
  top: attr(Float),
  bottom: attr(Float),
  header: attr(Float),
  footer: attr(Float),
});

export const pageSetupSchema = element('pageSetup', {
  paperSize: attr(Int).optional(),
  scale: attr(Int).optional(),
  fitToWidth: attr(Int).optional(),
  fitToHeight: attr(Int).optional(),
  orientation: attr(oneOf('default', 'portrait', 'landscape')).optional(),
});

export const headerFooterSchema = element('headerFooter', {
  oddHeader: textChild('oddHeader', Str).optional(),
  oddFooter: textChild('oddFooter', Str).optional(),
});

const cfvoSchema = element('cfvo', {
  type: attr(Str),
  val: attr(Str).optional(),
});

export const cfRuleSchema = element('cfRule', {
  type: attr(Str),
  dxfId: attr(Int).optional(),
  priority: attr(Int),
  stopIfTrue: attr(Bool).optional(),
  operator: attr(Str).optional(),
  text: attr(Str).optional(),
  percent: attr(Bool).optional(),
  bottom: attr(Bool).optional(),
  rank: attr(Int).optional(),
  formulas: seq(element('formula', { value: text(Str) })),
  colorScale: child(
    element('colorScale', { cfvos: seq(cfvoSchema), colors: seq(colorSchema) }),
  ).optional(),
  dataBar: child(
    element('dataBar', {
      minLength: attr(Int).optional(),
      maxLength: attr(Int).optional(),
      showValue: attr(Bool).optional(),
      cfvos: seq(cfvoSchema),
      color: child(colorSchema).optional(),
    }),
  ).optional(),
  iconSet: child(
    element('iconSet', {
      iconSet: attr(Str).optional(),
      showValue: attr(Bool).optional(),
      percent: attr(Bool).optional(),
      reverse: attr(Bool).optional(),
      cfvos: seq(cfvoSchema),
    }),
  ).optional(),
});

export type SmlCfRule = Infer<typeof cfRuleSchema>;

export const conditionalFormattingSchema = element('conditionalFormatting', {
  sqref: attr(Str),
  rules: seq(cfRuleSchema),
});

export const tablePartsSchema = element('tableParts', {
  items: seq(element('tablePart', { rId: attr(Str, { xmlName: 'r:id' }) })),
});

export const legacyDrawingSchema = element('legacyDrawing', {
  rId: attr(Str, { xmlName: 'r:id' }),
});

export const mergeCellsSchema = element('mergeCells', {
  items: seq(element('mergeCell', { ref: attr(Str) })),
});

export const dataValidationSchema = element('dataValidation', {
  type: attr(
    oneOf('none', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom'),
  ).optional(),
  operator: attr(
    oneOf(
      'between',
      'notBetween',
      'equal',
      'notEqual',
      'lessThan',
      'lessThanOrEqual',
      'greaterThan',
      'greaterThanOrEqual',
    ),
  ).optional(),
  allowBlank: attr(Bool).optional(),
  showDropDown: attr(Bool).optional(),
  showInputMessage: attr(Bool).optional(),
  showErrorMessage: attr(Bool).optional(),
  errorStyle: attr(oneOf('stop', 'warning', 'information')).optional(),
  errorTitle: attr(Str).optional(),
  error: attr(Str).optional(),
  promptTitle: attr(Str).optional(),
  prompt: attr(Str).optional(),
  sqref: attr(Str),
  formula1: textChild('formula1', Str).optional(),
  formula2: textChild('formula2', Str).optional(),
});

export const dataValidationsSchema = element('dataValidations', {
  items: seq(dataValidationSchema),
});

export const hyperlinkSchema = element('hyperlink', {
  ref: attr(Str),
  rId: attr(Str, { xmlName: 'r:id' }).optional(),
  location: attr(Str).optional(),
  tooltip: attr(Str).optional(),
  display: attr(Str).optional(),
});

export const hyperlinksSchema = element('hyperlinks', {
  items: seq(hyperlinkSchema),
});

type SmlDataValidation = Infer<typeof dataValidationSchema>;

export function dataValidationToSml(dv: DataValidation): SmlDataValidation {
  const { range, ...rest } = dv;
  const sml: SmlDataValidation = { sqref: range };
  Object.assign(sml, rest);
  return sml;
}

export function dataValidationFromSml(sml: SmlDataValidation): DataValidation {
  const { sqref, ...rest } = sml;
  // "none" (any value) is the default: same as an absent type.
  if (rest.type === 'none') delete rest.type;
  const dv: DataValidation = { range: sqref };
  for (const [k, v] of Object.entries(rest)) {
    if (v !== undefined) (dv as unknown as Record<string, unknown>)[k] = v;
  }
  return dv;
}

/** "B3" (first unfrozen cell) → the <pane> element for frozen panes. */
export function freezeToPane(ref: string): Pane {
  const { row, col } = parseCellRef(ref);
  const xSplit = col - 1;
  const ySplit = row - 1;
  const pane: Pane = { topLeftCell: cellRef(row, col), state: 'frozen' };
  if (xSplit > 0) pane.xSplit = xSplit;
  if (ySplit > 0) pane.ySplit = ySplit;
  pane.activePane =
    xSplit > 0 && ySplit > 0 ? 'bottomRight' : xSplit > 0 ? 'topRight' : 'bottomLeft';
  return pane;
}

/** Inverse of freezeToPane; undefined when the pane isn't a frozen split. */
export function paneToFreeze(pane: Pane): string | undefined {
  if (pane.state !== 'frozen' && pane.state !== 'frozenSplit') return undefined;
  if (pane.topLeftCell !== undefined) return pane.topLeftCell;
  const x = pane.xSplit ?? 0;
  const y = pane.ySplit ?? 0;
  if (x === 0 && y === 0) return undefined;
  return cellRef(y + 1, x + 1);
}
