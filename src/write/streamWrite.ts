/**
 * Streaming workbook writer: rows are serialized and deflated into the zip
 * as they are appended, so memory stays O(row) plus the shared-strings and
 * style tables. The openpyxl `write_only` equivalent.
 *
 * Sheets are written one at a time: starting a new sheet finalizes the
 * previous one. Supporting parts (styles, shared strings, workbook, rels,
 * content types) are emitted at finish().
 */
import { Zip, ZipDeflate } from 'fflate';
import { type CellStyle, StyleRegistry } from '../api/style.js';
import type { CellData, CellValue } from '../api/values.js';
import { validateSheetName } from '../api/worksheet.js';
import { EccellenteError } from '../errors.js';
import { typesSchema } from '../opc/contentTypes.js';
import { REL_TYPE, type Relationship, writeRelationships } from '../opc/relationships.js';
import { SPREADSHEET_NS } from '../sml/sharedStrings.js';
import { appProps, coreProps } from '../sml/staticParts.js';
import { workbookSchema } from '../sml/workbook.js';
import { SharedStringsBuilder, writeCell } from '../sml/worksheetWriter.js';
import { nodeFs } from '../utils/nodeFs.js';
import { toXmlDocument } from '../xml/schema.js';
import { XML_DECLARATION } from '../xml/write.js';

const CT = {
  workbook: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
  sheet: 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
  styles: 'application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml',
  sst: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml',
  core: 'application/vnd.openxmlformats-package.core-properties+xml',
  app: 'application/vnd.openxmlformats-officedocument.extended-properties+xml',
  rels: 'application/vnd.openxmlformats-package.relationships+xml',
  xml: 'application/xml',
} as const;

const encoder = new TextEncoder();

export interface StreamingRowOpts {
  /** Styles by 0-based position in the values array. */
  styles?: (CellStyle | undefined)[];
  height?: number;
}

export class StreamingWorksheet {
  private rowNum = 0;
  private open = true;

  constructor(
    readonly name: string,
    private readonly file: ZipDeflate,
    private readonly writer: StreamingWorkbookWriter,
  ) {}

  /** Append one row. Index 0 of `values` is column A; null leaves a gap. */
  addRow(values: readonly CellValue[], opts?: StreamingRowOpts): void {
    if (!this.open) {
      throw new EccellenteError(
        `Sheet "${this.name}" was finalized (a later sheet was started or the workbook finished)`,
      );
    }
    this.rowNum++;
    let xml = '';
    for (let i = 0; i < values.length; i++) {
      const value = values[i]!;
      const style = opts?.styles?.[i];
      if (value === null && style === undefined) continue;
      const data: CellData = { value };
      if (style !== undefined) data.styleIndex = this.writer._styles.indexFor(style);
      xml += writeCell(this.rowNum, i + 1, data, this.writer._cellOpts);
    }
    const attrs = opts?.height !== undefined ? ` ht="${opts.height}" customHeight="1"` : '';
    this.push(
      xml === ''
        ? `<row r="${this.rowNum}"${attrs}/>`
        : `<row r="${this.rowNum}"${attrs}>${xml}</row>`,
    );
  }

  /** Rows appended so far. */
  get rowCount(): number {
    return this.rowNum;
  }

  private push(xml: string): void {
    this.file.push(encoder.encode(xml));
  }

  /** @internal */
  _finalize(): void {
    if (!this.open) return;
    this.open = false;
    this.push('</sheetData></worksheet>');
    this.file.push(new Uint8Array(0), true);
  }

  /** @internal */
  _start(): void {
    this.push(`${XML_DECLARATION}<worksheet xmlns="${SPREADSHEET_NS}"><sheetData>`);
  }
}

export class StreamingWorkbookWriter {
  /** @internal */ readonly _styles = new StyleRegistry();
  /** @internal */ readonly _cellOpts: {
    sst: SharedStringsBuilder;
    epoch1904: boolean;
    getDateStyle: () => number;
  };

  private readonly zip: Zip;
  private readonly chunks: Uint8Array[] = [];
  private fileHandle: { fd: number; writeSync: (fd: number, data: Uint8Array) => void } | undefined;
  private readonly sheets: StreamingWorksheet[] = [];
  private current: StreamingWorksheet | undefined;
  private finished = false;
  private zipError: Error | undefined;

  private constructor(onChunk: (chunk: Uint8Array) => void) {
    this.zip = new Zip((err, chunk, _final) => {
      if (err) this.zipError = err;
      else if (chunk.byteLength > 0) onChunk(chunk);
    });
    this._cellOpts = {
      sst: new SharedStringsBuilder(),
      epoch1904: false,
      getDateStyle: () => this._styles.dateStyleIndex(),
    };
  }

  /** Buffer the file in memory; finish() returns the bytes. */
  static create(): StreamingWorkbookWriter {
    const writer = new StreamingWorkbookWriter((chunk) => writer.chunks.push(chunk));
    return writer;
  }

  /** Stream straight to a file (Node/Bun/Deno). */
  static async createFile(path: string): Promise<StreamingWorkbookWriter> {
    const fs = await nodeFs();
    const fd = fs.openSync(path, 'w');
    const writer = new StreamingWorkbookWriter((chunk) => fs.writeSync(fd, chunk));
    writer.fileHandle = { fd, writeSync: fs.writeSync };
    return writer;
  }

  /** Start a sheet. The previous sheet, if any, is finalized. */
  addSheet(name?: string): StreamingWorksheet {
    if (this.finished) throw new EccellenteError('Workbook already finished');
    const sheetName = name ?? `Sheet${this.sheets.length + 1}`;
    validateSheetName(sheetName);
    if (this.sheets.some((s) => s.name.toLowerCase() === sheetName.toLowerCase())) {
      throw new EccellenteError(`Workbook already has a sheet named "${sheetName}"`);
    }
    this.current?._finalize();

    const file = new ZipDeflate(`xl/worksheets/sheet${this.sheets.length + 1}.xml`);
    this.zip.add(file);
    const sheet = new StreamingWorksheet(sheetName, file, this);
    sheet._start();
    this.sheets.push(sheet);
    this.current = sheet;
    this.checkZip();
    return sheet;
  }

  /** Finalize everything. Returns the file bytes for in-memory writers. */
  async finish(): Promise<Uint8Array> {
    if (this.finished) throw new EccellenteError('Workbook already finished');
    if (this.sheets.length === 0) {
      throw new EccellenteError('Cannot finish a workbook with no sheets — call addSheet() first');
    }
    this.finished = true;
    this.current?._finalize();

    const addPart = (name: string, xml: string) => {
      const file = new ZipDeflate(name);
      this.zip.add(file);
      file.push(encoder.encode(xml), true);
    };

    const sst = this._cellOpts.sst;
    if (!sst.isEmpty) addPart('xl/sharedStrings.xml', sst.toXml());
    addPart('xl/styles.xml', this._styles.toXml());

    const sheetRels = this.sheets.map((_, i) => ({
      id: `rId${i + 1}`,
      type: REL_TYPE.worksheet,
      target: `worksheets/sheet${i + 1}.xml`,
    }));
    const wbRels: Relationship[] = [...sheetRels];
    wbRels.push({ id: `rId${wbRels.length + 1}`, type: REL_TYPE.styles, target: 'styles.xml' });
    if (!sst.isEmpty) {
      wbRels.push({
        id: `rId${wbRels.length + 1}`,
        type: REL_TYPE.sharedStrings,
        target: 'sharedStrings.xml',
      });
    }

    addPart(
      'xl/workbook.xml',
      toXmlDocument(workbookSchema, {
        sheets: this.sheets.map((s, i) => ({
          name: s.name,
          sheetId: i + 1,
          rId: sheetRels[i]!.id,
        })),
        definedNames: [],
      }),
    );
    addPart('xl/_rels/workbook.xml.rels', writeRelationships(wbRels));
    addPart('docProps/core.xml', coreProps(new Date()));
    addPart('docProps/app.xml', appProps());
    addPart(
      '_rels/.rels',
      writeRelationships([
        { id: 'rId1', type: REL_TYPE.officeDocument, target: 'xl/workbook.xml' },
        { id: 'rId2', type: REL_TYPE.coreProperties, target: 'docProps/core.xml' },
        { id: 'rId3', type: REL_TYPE.extendedProperties, target: 'docProps/app.xml' },
      ]),
    );
    addPart(
      '[Content_Types].xml',
      toXmlDocument(typesSchema, {
        defaults: [
          { extension: 'rels', contentType: CT.rels },
          { extension: 'xml', contentType: CT.xml },
        ],
        overrides: [
          { partName: '/xl/workbook.xml', contentType: CT.workbook },
          ...this.sheets.map((_, i) => ({
            partName: `/xl/worksheets/sheet${i + 1}.xml`,
            contentType: CT.sheet,
          })),
          { partName: '/xl/styles.xml', contentType: CT.styles },
          ...(sst.isEmpty ? [] : [{ partName: '/xl/sharedStrings.xml', contentType: CT.sst }]),
          { partName: '/docProps/core.xml', contentType: CT.core },
          { partName: '/docProps/app.xml', contentType: CT.app },
        ],
      }),
    );

    this.zip.end();
    this.checkZip();

    if (this.fileHandle) {
      const fs = await nodeFs();
      fs.closeSync(this.fileHandle.fd);
      return new Uint8Array(0);
    }
    let total = 0;
    for (const c of this.chunks) total += c.byteLength;
    const out = new Uint8Array(total);
    let off = 0;
    for (const c of this.chunks) {
      out.set(c, off);
      off += c.byteLength;
    }
    return out;
  }

  private checkZip(): void {
    if (this.zipError) throw this.zipError;
  }
}
