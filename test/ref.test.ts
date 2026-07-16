import { describe, expect, it } from 'vitest';
import {
  cellRef,
  columnIndex,
  columnLetter,
  EccellenteError,
  parseCellRef,
  parseRange,
} from '../src/index.js';

describe('column letters', () => {
  it('converts both ways at the interesting boundaries', () => {
    const cases: Array<[number, string]> = [
      [1, 'A'],
      [26, 'Z'],
      [27, 'AA'],
      [52, 'AZ'],
      [53, 'BA'],
      [702, 'ZZ'],
      [703, 'AAA'],
      [16384, 'XFD'],
    ];
    for (const [num, letters] of cases) {
      expect(columnLetter(num)).toBe(letters);
      expect(columnIndex(letters)).toBe(num);
    }
  });

  it('round-trips every column', () => {
    for (let c = 1; c <= 16384; c++) {
      expect(columnIndex(columnLetter(c))).toBe(c);
    }
  });

  it('rejects out-of-range and garbage input with helpful messages', () => {
    expect(() => columnLetter(0)).toThrow(EccellenteError);
    expect(() => columnLetter(16385)).toThrow('"XFD"');
    expect(() => columnIndex('XFE')).toThrow('last column is "XFD"');
    expect(() => columnIndex('A1')).toThrow(EccellenteError);
  });
});

describe('cell references', () => {
  it('parses plain and absolute references', () => {
    expect(parseCellRef('B3')).toEqual({ row: 3, col: 2 });
    expect(parseCellRef('$B$3')).toEqual({ row: 3, col: 2 });
    expect(parseCellRef('xfd1048576')).toEqual({ row: 1_048_576, col: 16_384 });
    expect(cellRef(3, 2)).toBe('B3');
  });

  it('explains what is wrong', () => {
    expect(() => parseCellRef('A0')).toThrow('rows start at 1');
    expect(() => parseCellRef('A1048577')).toThrow('last row is 1048576');
    expect(() => parseCellRef('13')).toThrow('like "A1"');
    expect(() => parseCellRef('A1B')).toThrow(EccellenteError);
    expect(() => parseCellRef('')).toThrow(EccellenteError);
  });

  it('parses ranges, treating a single cell as 1×1', () => {
    expect(parseRange('A1:C3')).toEqual({ start: { row: 1, col: 1 }, end: { row: 3, col: 3 } });
    expect(parseRange('B2')).toEqual({ start: { row: 2, col: 2 }, end: { row: 2, col: 2 } });
    expect(() => parseRange('C3:A1')).toThrow('below/right');
  });
});
