/**
 * Streaming workbook reader: metadata (sheet list, shared strings, styles)
 * is loaded up front from the small parts; sheet rows are then iterated
 * with O(row) memory — the sheet's XML is never fully materialized.
 */

import { StyleRegistry } from '../api/style.js';
import type { CellValue } from '../api/values.js';
import { EccellenteError } from '../errors.js';
import { relsPartFor } from '../opc/package.js';
import { parseRelationships, REL_TYPE, type Relationship } from '../opc/relationships.js';
import {
  bytesSource,
  type ChunkSource,
  collectZipEntries,
  fileSource,
  streamZipEntry,
} from '../opc/zipStream.js';
import { parseSharedStrings, plainText } from '../sml/sharedStrings.js';
import { parseWorkbookPart } from '../sml/workbook.js';
import { iterateWorksheetRows } from '../sml/worksheetReader.js';

export interface StreamRow {
  /** 1-based row number (rows without content are skipped). */
  number: number;
  /** Dense values, index 0 = column A. Empty cells are null. */
  values: CellValue[];
  /** Formulas by 1-based column, present only when the row has any. */
  formulas?: Map<number, string>;
}

export class WorkbookStream {
  private constructor(
    private readonly source: ChunkSource,
    private readonly sheetParts: Map<string, string>,
    readonly sheetNames: string[],
    private readonly sharedStrings: string[],
    private readonly dateStyles: Set<number>,
    readonly epoch1904: boolean,
  ) {}

  /** Open from bytes or a file path (Node/Bun/Deno for paths). */
  static async open(input: Uint8Array | ArrayBuffer | string): Promise<WorkbookStream> {
    const source =
      typeof input === 'string'
        ? fileSource(input)
        : bytesSource(input instanceof ArrayBuffer ? new Uint8Array(input) : input);

    // Pass 1: small metadata parts only (worksheets/media are skipped).
    const parts = await collectZipEntries(
      source,
      (name) =>
        name === '_rels/.rels' ||
        name === 'xl/workbook.xml' ||
        name === relsPartFor('xl/workbook.xml') ||
        name === 'xl/sharedStrings.xml' ||
        name === 'xl/styles.xml' ||
        name.endsWith('workbook.xml') ||
        name.endsWith('workbook.xml.rels'),
    );

    const wbPart = findWorkbookPart(parts);
    const wbXml = parseWorkbookPart(parts.get(wbPart)!);
    const relsPart = relsPartFor(wbPart);
    const rels: Relationship[] = parts.has(relsPart)
      ? parseRelationships(parts.get(relsPart)!)
      : [];

    const baseDir = wbPart.split('/').slice(0, -1);
    const resolve = (target: string): string => {
      if (target.startsWith('/')) return target.slice(1);
      const segments = [...baseDir];
      for (const segment of target.split('/')) {
        if (segment === '' || segment === '.') continue;
        if (segment === '..') segments.pop();
        else segments.push(segment);
      }
      return segments.join('/');
    };

    let sharedStrings: string[] = [];
    const sstRel = rels.find((r) => r.type === REL_TYPE.sharedStrings);
    if (sstRel) {
      const sstPart = resolve(sstRel.target);
      const sstData = parts.get(sstPart);
      if (sstData) sharedStrings = parseSharedStrings(sstData).items.map(plainText);
    }

    let styles = new StyleRegistry();
    const stylesRel = rels.find((r) => r.type === REL_TYPE.styles);
    if (stylesRel) {
      const stylesData = parts.get(resolve(stylesRel.target));
      if (stylesData) styles = StyleRegistry.parse(stylesData);
    }

    const sheetParts = new Map<string, string>();
    const names: string[] = [];
    for (const entry of wbXml.sheets) {
      const rel = rels.find((r) => r.id === entry.rId);
      if (!rel) continue;
      sheetParts.set(entry.name.toLowerCase(), resolve(rel.target));
      names.push(entry.name);
    }

    return new WorkbookStream(
      source,
      sheetParts,
      names,
      sharedStrings,
      styles.dateStyleIndices(),
      wbXml.workbookPr?.date1904 ?? false,
    );
  }

  /** Iterate a sheet's rows with O(row) memory. */
  async *rows(sheet: string | number): AsyncGenerator<StreamRow> {
    const name = typeof sheet === 'number' ? this.sheetNames[sheet] : sheet;
    const part = name === undefined ? undefined : this.sheetParts.get(name.toLowerCase());
    if (part === undefined) {
      const available = this.sheetNames.map((n) => `"${n}"`).join(', ');
      throw new EccellenteError(
        `Workbook has no sheet "${String(sheet)}". Available: ${available}`,
      );
    }

    const chunks = streamZipEntry(this.source, part);
    for await (const row of iterateWorksheetRows(chunks, {
      sharedStrings: this.sharedStrings,
      dateStyles: this.dateStyles,
      epoch1904: this.epoch1904,
    })) {
      if (row.cells.size === 0) continue;
      let maxCol = 0;
      for (const col of row.cells.keys()) if (col > maxCol) maxCol = col;
      const values: CellValue[] = new Array(maxCol).fill(null);
      let formulas: Map<number, string> | undefined;
      for (const [col, data] of row.cells) {
        values[col - 1] = data.value;
        if (data.formula !== undefined) {
          if (!formulas) formulas = new Map();
          formulas.set(col, data.formula);
        }
      }
      const out: StreamRow = { number: row.number, values };
      if (formulas) out.formulas = formulas;
      yield out;
    }
  }
}

/** Open a workbook for streaming row access. */
export function openWorkbookStream(
  input: Uint8Array | ArrayBuffer | string,
): Promise<WorkbookStream> {
  return WorkbookStream.open(input);
}

function findWorkbookPart(parts: Map<string, Uint8Array>): string {
  const rootRels = parts.get('_rels/.rels');
  if (rootRels) {
    const rel = parseRelationships(rootRels).find((r) => r.type === REL_TYPE.officeDocument);
    if (rel) return rel.target.startsWith('/') ? rel.target.slice(1) : rel.target;
  }
  if (parts.has('xl/workbook.xml')) return 'xl/workbook.xml';
  throw new EccellenteError('Not a spreadsheet: no workbook part found');
}
