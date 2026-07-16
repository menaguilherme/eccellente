/** Table (ListObject) parts: xl/tables/tableN.xml. */

import type { WorksheetTable } from '../api/values.js';
import { EccellenteError } from '../errors.js';
import { parseXml } from '../xml/parse.js';
import {
  attr,
  Bool,
  child,
  element,
  fromXml,
  Int,
  Str,
  toXmlDocument,
  wrappedSeq,
} from '../xml/schema.js';
import { SPREADSHEET_NS } from './sharedStrings.js';

const tableColumnSchema = element('tableColumn', {
  id: attr(Int),
  name: attr(Str),
});

const tableStyleInfoSchema = element('tableStyleInfo', {
  name: attr(Str).optional(),
  showFirstColumn: attr(Bool).optional(),
  showLastColumn: attr(Bool).optional(),
  showRowStripes: attr(Bool).optional(),
  showColumnStripes: attr(Bool).optional(),
});

export const tableSchema = element(
  'table',
  {
    id: attr(Int),
    name: attr(Str),
    displayName: attr(Str),
    ref: attr(Str),
    headerRowCount: attr(Int).optional(),
    totalsRowShown: attr(Bool).optional(),
    autoFilter: child(element('autoFilter', { ref: attr(Str).optional() })).optional(),
    tableColumns: wrappedSeq('tableColumns', tableColumnSchema, { count: true }),
    tableStyleInfo: child(tableStyleInfoSchema).optional(),
  },
  { xmlns: SPREADSHEET_NS },
);

const NAME_RE = /^[A-Za-z_][A-Za-z0-9._]*$/;

export function validateTableName(name: string): void {
  if (!NAME_RE.test(name)) {
    throw new EccellenteError(
      `Invalid table name "${name}" (letters, digits, "_" and "." only; must not start with a digit or contain spaces)`,
    );
  }
}

export function parseTablePart(xml: Uint8Array | string): WorksheetTable {
  const t = fromXml(tableSchema, parseXml(xml));
  const table: WorksheetTable = {
    name: t.displayName || t.name,
    ref: t.ref,
    columns: t.tableColumns.map((c) => c.name),
  };
  if (t.tableStyleInfo?.name !== undefined) table.styleName = t.tableStyleInfo.name;
  if (t.tableStyleInfo?.showRowStripes !== undefined) {
    table.showRowStripes = t.tableStyleInfo.showRowStripes;
  }
  return table;
}

export function writeTablePart(table: WorksheetTable, id: number): string {
  return toXmlDocument(tableSchema, {
    id,
    name: table.name,
    displayName: table.name,
    ref: table.ref,
    autoFilter: { ref: table.ref },
    tableColumns: table.columns.map((name, i) => ({ id: i + 1, name })),
    tableStyleInfo: {
      name: table.styleName ?? 'TableStyleMedium2',
      showFirstColumn: false,
      showLastColumn: false,
      showRowStripes: table.showRowStripes ?? true,
      showColumnStripes: false,
    },
  });
}
