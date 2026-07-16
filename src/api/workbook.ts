import { EccellenteError } from '../errors.js';
import { writeArchive } from '../opc/zip.js';
import { nodeFsPromises } from '../utils/nodeFs.js';
import { hashPassword } from '../utils/protection.js';
import { buildPackage } from '../write/writeWorkbook.js';
import { StyleRegistry } from './style.js';
import { validateSheetName, Worksheet } from './worksheet.js';

export class Workbook {
  readonly sheets: Worksheet[] = [];
  /** True when dates use the 1904 epoch (legacy Mac workbooks). */
  epoch1904 = false;
  /** Shared style tables (fonts, fills, borders, number formats, xfs). */
  styles = new StyleRegistry();
  /**
   * Workbook-scoped defined names: name → reference/formula
   * (e.g. "Prices" → "Sheet1!$A$1:$B$10").
   */
  readonly definedNames = new Map<string, string>();
  /** Sheet-scoped defined names, carried through as read. */
  _localDefinedNames: Array<{ name: string; ref: string; localSheetId: number; hidden?: boolean }> =
    [];
  /** Workbook structure protection (see protectStructure()). */
  _structureProtection: { lockStructure: true; passwordHash?: string } | undefined;

  /**
   * Block adding/removing/renaming sheets in Excel's UI. The optional
   * password uses the legacy hash — a deterrent, not encryption.
   */
  protectStructure(password?: string): void {
    this._structureProtection = { lockStructure: true };
    if (password !== undefined) this._structureProtection.passwordHash = hashPassword(password);
  }

  unprotectStructure(): void {
    this._structureProtection = undefined;
  }

  /** Parts carried through from a loaded file that this phase doesn't model. */
  _preserved = new Map<string, Uint8Array>();
  /** Original content types of preserved parts (part name → content type). */
  _preservedTypes = new Map<string, string>();
  /** True when the loaded file is macro-enabled (xlsm with vbaProject.bin). */
  _hasVba = false;

  /** Add a sheet at the end. Default names are Sheet1, Sheet2, ... */
  addSheet(name?: string): Worksheet {
    let sheetName = name;
    if (sheetName === undefined) {
      let n = this.sheets.length + 1;
      while (this.hasSheet(`Sheet${n}`)) n++;
      sheetName = `Sheet${n}`;
    }
    validateSheetName(sheetName);
    if (this.hasSheet(sheetName)) {
      throw new EccellenteError(
        `Workbook already has a sheet named "${sheetName}" (names are case-insensitive in Excel)`,
      );
    }
    const maxId = Math.max(0, ...this.sheets.map((s) => s._sheetId));
    const ws = new Worksheet(sheetName, { sheetId: maxId + 1, styles: this.styles });
    this.sheets.push(ws);
    return ws;
  }

  /** Look up a sheet by name (case-insensitive, like Excel) or 0-based index. */
  sheet(nameOrIndex: string | number): Worksheet {
    if (typeof nameOrIndex === 'number') {
      const ws = this.sheets[nameOrIndex];
      if (!ws) {
        throw new EccellenteError(
          `Workbook has no sheet at index ${nameOrIndex} (it has ${this.sheets.length})`,
        );
      }
      return ws;
    }
    const lower = nameOrIndex.toLowerCase();
    const ws = this.sheets.find((s) => s.name.toLowerCase() === lower);
    if (!ws) {
      const names = this.sheets.map((s) => `"${s.name}"`).join(', ');
      throw new EccellenteError(`Workbook has no sheet "${nameOrIndex}". Available: ${names}`);
    }
    return ws;
  }

  hasSheet(name: string): boolean {
    const lower = name.toLowerCase();
    return this.sheets.some((s) => s.name.toLowerCase() === lower);
  }

  /** Serialize the workbook to an in-memory xlsx/xlsm file. */
  toBuffer(): Uint8Array {
    if (this.sheets.length === 0) {
      throw new EccellenteError('Cannot save a workbook with no sheets — call addSheet() first');
    }
    return writeArchive(buildPackage(this));
  }

  /** Write to a file (Node/Bun/Deno). In browsers use toBuffer(). */
  async save(path: string): Promise<void> {
    const { writeFile } = await nodeFsPromises();
    await writeFile(path, this.toBuffer());
  }
}
