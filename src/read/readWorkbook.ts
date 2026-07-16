import { displayColor, StyleRegistry } from '../api/style.js';
import type { CfRule, ColRange, SheetProtection } from '../api/values.js';
import { Workbook } from '../api/workbook.js';
import { Worksheet } from '../api/worksheet.js';
import { EccellenteError } from '../errors.js';
import { OpcPackage, relsPartFor } from '../opc/package.js';
import { parseRelationships, REL_TYPE } from '../opc/relationships.js';
import { parseComments } from '../sml/comments.js';
import { parseSharedStrings, plainText } from '../sml/sharedStrings.js';
import { parseTablePart } from '../sml/tables.js';
import { parseWorkbookPart } from '../sml/workbook.js';
import { readWorksheetXml, type WorksheetParse } from '../sml/worksheetReader.js';
import {
  autoFilterSchema,
  colsSchema,
  conditionalFormattingSchema,
  dataValidationFromSml,
  dataValidationsSchema,
  headerFooterSchema,
  hyperlinksSchema,
  mergeCellsSchema,
  pageMarginsSchema,
  pageSetupSchema,
  paneToFreeze,
  printOptionsSchema,
  sheetProtectionSchema,
  sheetPrSchema,
  sheetViewsSchema,
} from '../sml/worksheetXml.js';
import { nodeFsPromises } from '../utils/nodeFs.js';
import { parseCellRef, parseRange } from '../utils/ref.js';
import { fromXml } from '../xml/schema.js';

const OD_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TABLE_REL = `${OD_REL}/table`;
const COMMENTS_REL = `${OD_REL}/comments`;
const VML_REL = `${OD_REL}/vmlDrawing`;

/**
 * Read an xlsx/xlsm workbook from bytes, or from a file path on Node/Bun/Deno.
 */
export async function readWorkbook(source: Uint8Array | ArrayBuffer | string): Promise<Workbook> {
  return readWorkbookSync(await toBytes(source));
}

/** Synchronous variant for when the bytes are already in hand. */
export function readWorkbookSync(data: Uint8Array): Workbook {
  const pkg = OpcPackage.open(data);
  const wbPart = pkg.mainPart();
  const wbXml = parseWorkbookPart(pkg.part(wbPart));
  const rels = pkg.relationshipsOf(wbPart);

  // Parts regenerated on save; everything else is carried through verbatim.
  const owned = new Set<string>([
    '[Content_Types].xml',
    relsPartFor(),
    wbPart,
    relsPartFor(wbPart),
    'xl/calcChain.xml', // stale once values change; Excel rebuilds it
  ]);

  const sstRel = rels.find((r) => r.type === REL_TYPE.sharedStrings);
  let sharedStrings: string[] = [];
  if (sstRel) {
    const sstPart = pkg.resolveTarget(wbPart, sstRel);
    sharedStrings = parseSharedStrings(pkg.part(sstPart)).items.map(plainText);
    owned.add(sstPart);
  }

  const wb = new Workbook();
  wb.epoch1904 = wbXml.workbookPr?.date1904 ?? false;

  const stylesRel = rels.find((r) => r.type === REL_TYPE.styles);
  if (stylesRel) {
    const stylesPart = pkg.resolveTarget(wbPart, stylesRel);
    wb.styles = StyleRegistry.parse(pkg.part(stylesPart));
    owned.add(stylesPart);
  }
  const dateStyles = wb.styles.dateStyleIndices();

  for (const entry of wbXml.sheets) {
    const rel = rels.find((r) => r.id === entry.rId);
    if (!rel) {
      throw new EccellenteError(
        `Workbook lists sheet "${entry.name}" with relationship "${entry.rId}", but the relationship is missing`,
      );
    }
    const sheetPart = pkg.resolveTarget(wbPart, rel);
    owned.add(sheetPart);
    owned.add(relsPartFor(sheetPart));
    const parsed = readWorksheetXml(pkg.part(sheetPart), {
      sharedStrings,
      dateStyles,
      epoch1904: wb.epoch1904,
    });
    const ws = new Worksheet(entry.name, {
      rows: parsed.rows,
      rowProps: parsed.rowProps,
      state: entry.state ?? 'visible',
      sheetId: entry.sheetId,
      styles: wb.styles,
    });
    applySections(ws, parsed, pkg, sheetPart);
    readSheetParts(ws, pkg, sheetPart, owned);
    wb.sheets.push(ws);
  }

  if (wbXml.workbookProtection?.lockStructure) {
    wb._structureProtection = { lockStructure: true };
    if (wbXml.workbookProtection.workbookPassword !== undefined) {
      wb._structureProtection.passwordHash = wbXml.workbookProtection.workbookPassword;
    }
  }

  for (const dn of wbXml.definedNames) {
    if (dn.localSheetId === undefined) {
      wb.definedNames.set(dn.name, dn.ref);
    } else {
      const local: (typeof wb._localDefinedNames)[number] = {
        name: dn.name,
        ref: dn.ref,
        localSheetId: dn.localSheetId,
      };
      if (dn.hidden !== undefined) local.hidden = dn.hidden;
      wb._localDefinedNames.push(local);
    }
  }

  for (const [name, bytes] of pkg.parts) {
    if (owned.has(name)) continue;
    wb._preserved.set(name, bytes);
    const type = pkg.contentTypes.typeOf(name);
    if (type) wb._preservedTypes.set(name, type);
  }
  wb._hasVba = pkg.hasPart('xl/vbaProject.bin');

  return wb;
}

/** Decode the captured cold sections into the worksheet model. */
function applySections(
  ws: Worksheet,
  parsed: WorksheetParse,
  pkg: OpcPackage,
  sheetPart: string,
): void {
  const sections = new Map([...parsed.sections].map(([k, v]) => [k, v[0]!]));

  const sheetPr = sections.get('sheetPr');
  if (sheetPr) {
    const rgb = fromXml(sheetPrSchema, sheetPr).tabColor?.rgb;
    if (rgb !== undefined) ws.tabColor = displayColor(rgb);
  }

  const views = sections.get('sheetViews');
  if (views) {
    const view = fromXml(sheetViewsSchema, views).views[0];
    if (view) {
      if (view.showGridLines === false) ws.showGridLines = false;
      if (view.pane) {
        const freeze = paneToFreeze(view.pane);
        if (freeze !== undefined) ws.freezePanes = freeze;
      }
    }
  }

  const cols = sections.get('cols');
  if (cols) {
    ws._cols = fromXml(colsSchema, cols).items.map((item) => {
      const { style, ...rest } = item;
      const range: ColRange = rest;
      if (style !== undefined) range.styleIndex = style;
      return range;
    });
  }

  const protection = sections.get('sheetProtection');
  if (protection) {
    const sml = fromXml(sheetProtectionSchema, protection);
    if (sml.sheet) {
      const { sheet, password, algorithmName, hashValue, saltValue, spinCount, ...flags } = sml;
      const p: SheetProtection = { enabled: true };
      for (const [k, v] of Object.entries(flags)) {
        if (v !== undefined) (p as unknown as Record<string, unknown>)[k] = v;
      }
      if (password !== undefined) p.passwordHash = password;
      ws.protection = p;
    }
  }

  const autoFilter = sections.get('autoFilter');
  if (autoFilter) {
    const af = fromXml(autoFilterSchema, autoFilter);
    if (af.ref !== undefined) ws.autoFilter = af.ref;
    ws._autoFilterColumns = af.columns;
  }

  const mergeCells = sections.get('mergeCells');
  if (mergeCells) {
    for (const { ref } of fromXml(mergeCellsSchema, mergeCells).items) {
      ws.mergeCells(ref);
    }
  }

  for (const cfEl of parsed.sections.get('conditionalFormatting') ?? []) {
    const cf = fromXml(conditionalFormattingSchema, cfEl);
    ws.conditionalFormattings.push({
      range: cf.sqref,
      rules: cf.rules.map((r) => {
        const rule: CfRule = { type: r.type, priority: r.priority };
        if (r.formulas.length > 0) rule.formulas = r.formulas.map((f) => f.value);
        if (r.operator !== undefined) rule.operator = r.operator;
        if (r.text !== undefined) rule.text = r.text;
        if (r.dxfId !== undefined) rule.dxfId = r.dxfId;
        if (r.stopIfTrue !== undefined) rule.stopIfTrue = r.stopIfTrue;
        if (r.colorScale !== undefined) rule.colorScale = r.colorScale;
        if (r.dataBar !== undefined) rule.dataBar = r.dataBar;
        if (r.iconSet !== undefined) rule.iconSet = r.iconSet;
        return rule;
      }),
    });
  }

  const validations = sections.get('dataValidations');
  if (validations) {
    ws.dataValidations = fromXml(dataValidationsSchema, validations).items.map(
      dataValidationFromSml,
    );
  }

  const printOptions = sections.get('printOptions');
  if (printOptions) ws.printOptions = fromXml(printOptionsSchema, printOptions);
  const pageMargins = sections.get('pageMargins');
  if (pageMargins) ws.pageMargins = fromXml(pageMarginsSchema, pageMargins);
  const pageSetup = sections.get('pageSetup');
  if (pageSetup) {
    const { orientation, ...rest } = fromXml(pageSetupSchema, pageSetup);
    ws.pageSetup = rest;
    if (orientation === 'portrait' || orientation === 'landscape') {
      ws.pageSetup.orientation = orientation;
    }
  }
  const headerFooter = sections.get('headerFooter');
  if (headerFooter) ws.headerFooter = fromXml(headerFooterSchema, headerFooter);

  const hyperlinks = sections.get('hyperlinks');
  if (hyperlinks) {
    const relsPart = relsPartFor(sheetPart);
    const relMap = new Map(
      (pkg.hasPart(relsPart) ? parseRelationships(pkg.part(relsPart)) : []).map((r) => [
        r.id,
        r.target,
      ]),
    );
    for (const link of fromXml(hyperlinksSchema, hyperlinks).items) {
      const target =
        link.rId !== undefined
          ? relMap.get(link.rId)
          : link.location !== undefined
            ? `#${link.location}`
            : undefined;
      if (target === undefined) continue;
      const { start } = parseRange(link.ref);
      const cell = ws.cell(start.row, start.col);
      cell.hyperlink = target;
      if (link.tooltip !== undefined) {
        // Preserve tooltips read from files even though the setter API
        // only takes the target string.
        ws._rows.get(start.row)!.get(start.col)!.hyperlink!.tooltip = link.tooltip;
      }
    }
  }
}

/** Tables, comments and their VML: parts hanging off the sheet's rels. */
function readSheetParts(
  ws: Worksheet,
  pkg: OpcPackage,
  sheetPart: string,
  owned: Set<string>,
): void {
  const relsPart = relsPartFor(sheetPart);
  if (!pkg.hasPart(relsPart)) return;
  for (const rel of parseRelationships(pkg.part(relsPart))) {
    if (rel.targetMode === 'External') continue;
    const target = pkg.resolveTarget(sheetPart, rel);
    if (rel.type === TABLE_REL) {
      if (pkg.hasPart(target)) {
        ws.tables.push(parseTablePart(pkg.part(target)));
        owned.add(target);
      }
    } else if (rel.type === COMMENTS_REL) {
      if (pkg.hasPart(target)) {
        for (const note of parseComments(pkg.part(target))) {
          const { row, col } = parseCellRef(note.ref);
          ws.cell(row, col).note = note.text;
        }
        owned.add(target);
      }
    } else if (rel.type === VML_REL) {
      owned.add(target); // regenerated from notes on save
    }
  }
}

async function toBytes(source: Uint8Array | ArrayBuffer | string): Promise<Uint8Array> {
  if (typeof source === 'string') {
    const { readFile } = await nodeFsPromises();
    return new Uint8Array(await readFile(source));
  }
  return source instanceof ArrayBuffer ? new Uint8Array(source) : source;
}
