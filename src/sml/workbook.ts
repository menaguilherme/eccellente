import { parseXml } from '../xml/parse.js';
import {
  attr,
  Bool,
  child,
  element,
  fromXml,
  type Infer,
  Int,
  oneOf,
  Str,
  text,
  wrappedSeq,
} from '../xml/schema.js';
import { SPREADSHEET_NS } from './sharedStrings.js';

export const OFFICE_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

export const sheetEntrySchema = element('sheet', {
  name: attr(Str),
  sheetId: attr(Int),
  state: attr(oneOf('visible', 'hidden', 'veryHidden')).default('visible'),
  rId: attr(Str, { xmlName: 'r:id' }),
});

export type SheetEntry = Infer<typeof sheetEntrySchema>;
export type SheetState = NonNullable<SheetEntry['state']>;

const workbookPrSchema = element('workbookPr', {
  date1904: attr(Bool).optional(),
});

export const definedNameSchema = element('definedName', {
  name: attr(Str),
  localSheetId: attr(Int).optional(),
  hidden: attr(Bool).optional(),
  ref: text(Str),
});

export type DefinedNameEntry = Infer<typeof definedNameSchema>;

const workbookProtectionSchema = element('workbookProtection', {
  workbookPassword: attr(Str).optional(),
  lockStructure: attr(Bool).optional(),
  lockWindows: attr(Bool).optional(),
});

// Child order follows CT_Workbook (workbookPr, workbookProtection, sheets, definedNames).
export const workbookSchema = element(
  'workbook',
  {
    workbookPr: child(workbookPrSchema).optional(),
    workbookProtection: child(workbookProtectionSchema).optional(),
    sheets: wrappedSeq('sheets', sheetEntrySchema),
    definedNames: wrappedSeq('definedNames', definedNameSchema),
  },
  { xmlns: SPREADSHEET_NS, nsDecls: { r: OFFICE_REL_NS } },
);

export type WorkbookPart = Infer<typeof workbookSchema>;

export function parseWorkbookPart(xml: Uint8Array | string): WorkbookPart {
  return fromXml(workbookSchema, parseXml(xml));
}
