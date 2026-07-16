import { EccellenteError } from '../errors.js';

/** Excel sheet limits: last cell is XFD1048576. */
export const MAX_ROW = 1_048_576;
export const MAX_COL = 16_384;

const A = 65; // 'A'.charCodeAt(0)

/** 1 → "A", 27 → "AA", 16384 → "XFD". */
export function columnLetter(col: number): string {
  if (!Number.isInteger(col) || col < 1 || col > MAX_COL) {
    throw new EccellenteError(
      `Invalid column index ${col} (columns go from 1 to ${MAX_COL}, "A" to "XFD")`,
    );
  }
  let letters = '';
  while (col > 0) {
    const rem = (col - 1) % 26;
    letters = String.fromCharCode(A + rem) + letters;
    col = (col - 1 - rem) / 26;
  }
  return letters;
}

/** "A" → 1, "AA" → 27, "XFD" → 16384. Case-insensitive. */
export function columnIndex(letters: string): number {
  let col = 0;
  for (let i = 0; i < letters.length; i++) {
    const code = letters.toUpperCase().charCodeAt(i) - A;
    if (code < 0 || code > 25) {
      throw new EccellenteError(`Invalid column letters "${letters}" (expected "A".."XFD")`);
    }
    col = col * 26 + code + 1;
  }
  if (col === 0 || col > MAX_COL) {
    throw new EccellenteError(`Invalid column letters "${letters}" (last column is "XFD")`);
  }
  return col;
}

export interface CellAddress {
  row: number;
  col: number;
}

/** "B3" → { row: 3, col: 2 }. Accepts absolute markers ("$B$3"). */
export function parseCellRef(ref: string): CellAddress {
  let i = 0;
  let letters = '';
  let digits = '';
  if (ref[i] === '$') i++;
  while (i < ref.length && isLetter(ref[i]!)) letters += ref[i++];
  if (ref[i] === '$') i++;
  while (i < ref.length && isDigit(ref[i]!)) digits += ref[i++];

  if (letters === '' || digits === '' || i !== ref.length) {
    throw new EccellenteError(
      `Invalid cell reference "${ref}" (expected column letters followed by a row number, like "A1")`,
    );
  }
  const row = Number(digits);
  if (row < 1) {
    throw new EccellenteError(`Invalid cell reference "${ref}" (rows start at 1)`);
  }
  if (row > MAX_ROW) {
    throw new EccellenteError(`Invalid cell reference "${ref}" (last row is ${MAX_ROW})`);
  }
  return { row, col: columnIndex(letters) };
}

/** (3, 2) → "B3". */
export function cellRef(row: number, col: number): string {
  if (!Number.isInteger(row) || row < 1 || row > MAX_ROW) {
    throw new EccellenteError(`Invalid row ${row} (rows go from 1 to ${MAX_ROW})`);
  }
  return columnLetter(col) + row;
}

export interface RangeAddress {
  start: CellAddress;
  end: CellAddress;
}

/** "A1:C3" → { start, end }. A single cell ("B2") is a 1×1 range. */
export function parseRange(ref: string): RangeAddress {
  const colon = ref.indexOf(':');
  if (colon === -1) {
    const cell = parseCellRef(ref);
    return { start: cell, end: cell };
  }
  const start = parseCellRef(ref.slice(0, colon));
  const end = parseCellRef(ref.slice(colon + 1));
  if (end.row < start.row || end.col < start.col) {
    throw new EccellenteError(
      `Invalid range "${ref}" (end cell must be below/right of the start cell)`,
    );
  }
  return { start, end };
}

function isLetter(ch: string): boolean {
  return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z');
}

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9';
}
