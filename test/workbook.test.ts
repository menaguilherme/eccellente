import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { CellError, EccellenteError, readWorkbookSync, Workbook } from '../src/index.js';

const fixture = (name: string) =>
  new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));

describe('reading a genuine Excel file', () => {
  const wb = readWorkbookSync(fixture('sample.xlsx'));

  it('loads sheets with names and order', () => {
    expect(wb.sheets.map((s) => s.name)).toEqual([
      'Sheet1 - Text',
      'Sheet2 - Numbers',
      'Sheet3 - Formulas',
      'Sheet4 - Dates',
    ]);
  });

  it('resolves shared strings to cell values', () => {
    const ws = wb.sheet(0);
    expect(ws.cell('A1').value).toBe('This is cell A1 in Sheet 1');
    expect(ws.cell('G5').value).toBe('This is cell G5');
    expect(ws.cell('B2').value).toBeNull();
    expect(ws.dimensions).toBe('A1:G5');
  });

  it('reads numbers and formulas', () => {
    const numbers = wb.sheet('Sheet2 - Numbers');
    expect(numbers.cell('D1').type).toBe('number');
    const formulas = wb.sheet('Sheet3 - Formulas');
    let sawFormula = false;
    for (const row of formulas.rows()) {
      for (const cell of row.cells) {
        if (cell.type === 'formula') sawFormula = true;
      }
    }
    expect(sawFormula).toBe(true);
  });

  it('looks up sheets case-insensitively and fails helpfully', () => {
    expect(wb.sheet('sheet1 - text').name).toBe('Sheet1 - Text');
    expect(() => wb.sheet('Nope')).toThrow('Available: "Sheet1 - Text"');
    expect(() => wb.sheet(99)).toThrow(EccellenteError);
  });
});

describe('writing a new workbook', () => {
  it('round-trips every value type through a real save', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 'hello';
    ws.cell('A2').value = 'hello'; // dedup in shared strings
    ws.cell('B1').value = 42.5;
    ws.cell('C1').value = true;
    ws.cell('D1').value = new CellError('#DIV/0!');
    ws.cell('E1').value = '  spaced  ';
    ws.cell('F1').formula = '=SUM(B1:B2)';
    ws.cell(3, 2).value = -1; // (row, col) addressing

    const loaded = readWorkbookSync(wb.toBuffer());
    const sheet = loaded.sheet('Data');
    expect(sheet.cell('A1').value).toBe('hello');
    expect(sheet.cell('A2').value).toBe('hello');
    expect(sheet.cell('B1').value).toBe(42.5);
    expect(sheet.cell('C1').value).toBe(true);
    expect(sheet.cell('D1').value).toBeInstanceOf(CellError);
    expect(String(sheet.cell('D1').value)).toBe('#DIV/0!');
    expect(sheet.cell('E1').value).toBe('  spaced  ');
    expect(sheet.cell('F1').formula).toBe('SUM(B1:B2)');
    expect(sheet.cell('B3').value).toBe(-1);
  });

  it('round-trips dates as real Date objects', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    const when = new Date(2026, 6, 15, 12, 0, 0);
    ws.cell('A1').value = when;
    const loaded = readWorkbookSync(wb.toBuffer());
    expect(loaded.sheet(0).cell('A1').value).toEqual(when);
    expect(loaded.sheet(0).cell('A1').type).toBe('date');
  });

  it('validates values and names at assignment time', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    expect(() => (ws.cell('A1').value = Infinity)).toThrow('no representation');
    expect(() => wb.addSheet('Sheet1')).toThrow('already has a sheet');
    expect(() => wb.addSheet('bad/name')).toThrow('does not allow');
    expect(() => wb.addSheet('x'.repeat(32))).toThrow('31 characters');
    expect(() => new Workbook().toBuffer()).toThrow('no sheets');
  });

  it('setting a value clears the formula, and vice-versa semantics hold', () => {
    const ws = new Workbook().addSheet();
    const cell = ws.cell('A1');
    cell.formula = 'SUM(B1:B2)';
    expect(cell.type).toBe('formula');
    cell.value = 10;
    expect(cell.formula).toBeUndefined();
    expect(cell.type).toBe('number');
  });
});

describe('read → modify → save round-trip', () => {
  it('preserves content and carries unmodelled parts through', () => {
    const wb = readWorkbookSync(fixture('sample.xlsx'));
    wb.sheet(0).cell('B1').value = 'added by eccellente';

    const saved = readWorkbookSync(wb.toBuffer());
    expect(saved.sheets.map((s) => s.name)).toEqual(wb.sheets.map((s) => s.name));
    expect(saved.sheet(0).cell('A1').value).toBe('This is cell A1 in Sheet 1');
    expect(saved.sheet(0).cell('B1').value).toBe('added by eccellente');
    expect(saved.sheet(0).cell('G5').value).toBe('This is cell G5');
    // Theme and docProps are preserved verbatim.
    expect(saved._preserved.has('xl/theme/theme1.xml')).toBe(true);
    expect(saved._preserved.has('docProps/core.xml')).toBe(true);
  });

  it('keeps cell style indices valid across load/save (registry preserves table order)', () => {
    const wb = readWorkbookSync(fixture('empty-with-styles.xlsx'));
    const styled: Array<{ ref: string; style: unknown }> = [];
    for (const row of wb.sheet(0).rows()) {
      for (const cell of row.cells) {
        if (cell.style) styled.push({ ref: cell.ref, style: cell.style });
      }
    }
    const reloaded = readWorkbookSync(wb.toBuffer());
    for (const { ref, style } of styled) {
      expect(reloaded.sheet(0).cell(ref).style).toEqual(style);
    }
  });
});
