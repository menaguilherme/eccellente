import { normalizeColor } from '../api/style.js';
import type { Workbook } from '../api/workbook.js';
import { typesSchema } from '../opc/contentTypes.js';
import { REL_TYPE, type Relationship, writeRelationships } from '../opc/relationships.js';
import { type CellNote, writeComments, writeVmlForNotes } from '../sml/comments.js';
import { appProps, coreProps } from '../sml/staticParts.js';
import { writeTablePart } from '../sml/tables.js';
import { type DefinedNameEntry, type SheetEntry, workbookSchema } from '../sml/workbook.js';
import { SharedStringsBuilder, SheetRels, writeWorksheetXml } from '../sml/worksheetWriter.js';
import type { SmlCfRule } from '../sml/worksheetXml.js';
import { cellRef } from '../utils/ref.js';
import { toXmlDocument } from '../xml/schema.js';

const OD_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const TABLE_REL = `${OD_REL}/table`;
const COMMENTS_REL = `${OD_REL}/comments`;
const VML_REL = `${OD_REL}/vmlDrawing`;

const CT = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  workbookMacro: 'application/vnd.ms-excel.sheet.macroEnabled.main+xml',
  sheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sst: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
  xml: 'application/xml',
  vba: 'application/vnd.ms-office.vbaProject',
  table: 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml',
  comments: 'application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml',
  vml: 'application/vnd.openxmlformats-officedocument.vmlDrawing',
} as const;

const VBA_PART = 'xl/vbaProject.bin';

const encoder = new TextEncoder();

/** Assemble all package parts for a workbook. Pure: no I/O. */
export function buildPackage(wb: Workbook): Map<string, Uint8Array> {
  const parts = new Map<string, Uint8Array>();
  const put = (name: string, xml: string) => parts.set(name, encoder.encode(xml));

  // 1. Carried-through parts first; generated parts below overwrite by name.
  for (const [name, bytes] of wb._preserved) parts.set(name, bytes);

  // 2. Worksheets (fills the shared-strings table as it goes).
  const sst = new SharedStringsBuilder();
  const sheetPaths = wb.sheets.map((_, i) => `xl/worksheets/sheet${i + 1}.xml`);
  let nextTableId = 1;
  let cfPriority = 1;
  wb.sheets.forEach((ws, i) => {
    const rels = new SheetRels();

    // Table parts.
    const tablePartRIds = ws.tables.map((table) => {
      const id = nextTableId++;
      put(`xl/tables/table${id}.xml`, writeTablePart(table, id));
      return rels.add(TABLE_REL, `../tables/table${id}.xml`);
    });

    // Notes → comments part + legacy VML part.
    const notes: CellNote[] = [];
    const noteCells: Array<{ row: number; col: number }> = [];
    for (const [rowNum, row] of ws._rows) {
      for (const [colNum, data] of row) {
        if (data.note !== undefined) {
          notes.push({ ref: cellRef(rowNum, colNum), text: data.note });
          noteCells.push({ row: rowNum, col: colNum });
        }
      }
    }
    let legacyDrawingRId: string | undefined;
    if (notes.length > 0) {
      put(`xl/comments${i + 1}.xml`, writeComments(notes));
      put(`xl/drawings/vmlDrawing${i + 1}.vml`, writeVmlForNotes(noteCells));
      rels.add(COMMENTS_REL, `../comments${i + 1}.xml`);
      legacyDrawingRId = rels.add(VML_REL, `../drawings/vmlDrawing${i + 1}.vml`);
    }

    // Conditional formatting: resolve styles to dxfIds, assign priorities.
    const conditionalFormattings = ws.conditionalFormattings.map((cf) => ({
      sqref: cf.range,
      rules: cf.rules.map((rule): SmlCfRule => {
        const sml: SmlCfRule = {
          type: rule.type,
          priority: rule.priority ?? cfPriority++,
          formulas: (rule.formulas ?? []).map((value) => ({ value })),
        };
        const dxfId = rule.style !== undefined ? wb.styles.dxfIndexFor(rule.style) : rule.dxfId;
        if (dxfId !== undefined) sml.dxfId = dxfId;
        if (rule.operator !== undefined) sml.operator = rule.operator;
        if (rule.text !== undefined) sml.text = rule.text;
        if (rule.stopIfTrue !== undefined) sml.stopIfTrue = rule.stopIfTrue;
        if (rule.colorScale !== undefined)
          sml.colorScale = rule.colorScale as NonNullable<SmlCfRule['colorScale']>;
        if (rule.dataBar !== undefined)
          sml.dataBar = rule.dataBar as NonNullable<SmlCfRule['dataBar']>;
        if (rule.iconSet !== undefined)
          sml.iconSet = rule.iconSet as NonNullable<SmlCfRule['iconSet']>;
        return sml;
      }),
    }));

    const { xml } = writeWorksheetXml(
      {
        rows: ws._rows,
        rowProps: ws._rowProps,
        cols: ws._cols,
        merges: ws.merges,
        freezePanes: ws.freezePanes,
        showGridLines: ws.showGridLines,
        tabColor: ws.tabColor === undefined ? undefined : normalizeColor(ws.tabColor),
        autoFilter: ws.autoFilter,
        autoFilterColumns: ws._autoFilterColumns,
        dataValidations: ws.dataValidations,
        conditionalFormattings,
        protection: ws.protection,
        pageSetup: ws.pageSetup,
        pageMargins: ws.pageMargins,
        printOptions: ws.printOptions,
        headerFooter: ws.headerFooter,
        tablePartRIds,
        legacyDrawingRId,
        rels,
      },
      {
        sst,
        epoch1904: wb.epoch1904,
        getDateStyle: () => wb.styles.dateStyleIndex(),
      },
    );
    put(sheetPaths[i]!, xml);
    if (rels.rels.length > 0) {
      put(`xl/worksheets/_rels/sheet${i + 1}.xml.rels`, writeRelationships(rels.rels));
    }
  });

  // Styles are always regenerated from the registry (parsed from the
  // original file for loaded workbooks, so indices stay valid).
  put('xl/styles.xml', wb.styles.toXml());
  if (!sst.isEmpty) put('xl/sharedStrings.xml', sst.toXml());

  // 3. Workbook part + its relationships.
  const wbRels: Relationship[] = [];
  const sheetRelIds = wb.sheets.map((_, i) => {
    const id = `rId${wbRels.length + 1}`;
    wbRels.push({ id, type: REL_TYPE.worksheet, target: `worksheets/sheet${i + 1}.xml` });
    return id;
  });
  const addRel = (type: string, target: string) => {
    wbRels.push({ id: `rId${wbRels.length + 1}`, type, target });
  };
  addRel(REL_TYPE.styles, 'styles.xml');
  if (!sst.isEmpty) addRel(REL_TYPE.sharedStrings, 'sharedStrings.xml');
  if (parts.has('xl/theme/theme1.xml')) addRel(REL_TYPE.theme, 'theme/theme1.xml');
  if (wb._hasVba && parts.has(VBA_PART)) {
    addRel('http://schemas.microsoft.com/office/2006/relationships/vbaProject', 'vbaProject.bin');
  }

  const definedNames: DefinedNameEntry[] = [
    ...[...wb.definedNames].map(([name, ref]) => ({ name, ref })),
    ...wb._localDefinedNames,
  ];
  put(
    'xl/workbook.xml',
    toXmlDocument(workbookSchema, {
      ...(wb.epoch1904 ? { workbookPr: { date1904: true } } : {}),
      ...(wb._structureProtection
        ? {
            workbookProtection: {
              lockStructure: true,
              ...(wb._structureProtection.passwordHash !== undefined
                ? { workbookPassword: wb._structureProtection.passwordHash }
                : {}),
            },
          }
        : {}),
      sheets: wb.sheets.map((ws, i) => {
        const entry: SheetEntry = {
          name: ws.name,
          sheetId: ws._sheetId > 0 ? ws._sheetId : i + 1,
          rId: sheetRelIds[i]!,
        };
        if (ws.state !== 'visible') entry.state = ws.state;
        return entry;
      }),
      definedNames,
    }),
  );
  put('xl/_rels/workbook.xml.rels', writeRelationships(wbRels));

  // 4. docProps: keep originals when present, generate for new workbooks.
  if (!parts.has('docProps/core.xml')) put('docProps/core.xml', coreProps(new Date()));
  if (!parts.has('docProps/app.xml')) put('docProps/app.xml', appProps());

  // 5. Package-level relationships.
  put(
    '_rels/.rels',
    writeRelationships([
      { id: 'rId1', type: REL_TYPE.officeDocument, target: 'xl/workbook.xml' },
      { id: 'rId2', type: REL_TYPE.coreProperties, target: 'docProps/core.xml' },
      { id: 'rId3', type: REL_TYPE.extendedProperties, target: 'docProps/app.xml' },
    ]),
  );

  // 6. Content types, covering generated and carried-through parts alike.
  put('[Content_Types].xml', buildContentTypes(wb, parts, sheetPaths, !sst.isEmpty));

  return parts;
}

function buildContentTypes(
  wb: Workbook,
  parts: Map<string, Uint8Array>,
  sheetPaths: string[],
  hasSst: boolean,
): string {
  const defaults: Array<{ extension: string; contentType: string }> = [
    { extension: 'rels', contentType: CT.rels },
    { extension: 'xml', contentType: CT.xml },
  ];
  if (wb._hasVba && parts.has(VBA_PART)) {
    defaults.push({ extension: 'bin', contentType: CT.vba });
  }
  if ([...parts.keys()].some((p) => p.endsWith('.vml'))) {
    defaults.push({ extension: 'vml', contentType: CT.vml });
  }

  const overrides = new Map<string, string>();
  overrides.set('/xl/workbook.xml', wb._hasVba ? CT.workbookMacro : CT.workbook);
  for (const p of sheetPaths) overrides.set(`/${p}`, CT.sheet);
  overrides.set('/xl/styles.xml', CT.styles);
  if (hasSst) overrides.set('/xl/sharedStrings.xml', CT.sst);
  overrides.set('/docProps/core.xml', CT.core);
  overrides.set('/docProps/app.xml', CT.app);
  for (const p of parts.keys()) {
    if (p.startsWith('xl/tables/table')) overrides.set(`/${p}`, CT.table);
    else if (/^xl\/comments\d+\.xml$/.test(p)) overrides.set(`/${p}`, CT.comments);
  }

  // Carried-through parts keep their original content type when the
  // defaults above don't already produce it.
  const coveredByDefault = new Map(defaults.map((d) => [d.extension, d.contentType]));
  for (const [name, type] of wb._preservedTypes) {
    const partName = `/${name}`;
    if (overrides.has(partName)) continue;
    const ext = name.slice(name.lastIndexOf('.') + 1).toLowerCase();
    if (coveredByDefault.get(ext) === type) continue;
    overrides.set(partName, type);
  }

  return toXmlDocument(typesSchema, {
    defaults,
    overrides: [...overrides].map(([partName, contentType]) => ({ partName, contentType })),
  });
}
