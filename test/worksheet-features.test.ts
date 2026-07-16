import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { EccellenteError, readWorkbookSync, Workbook } from '../src/index.js';

const fixture = (name: string) =>
  new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));

const roundtrip = (wb: Workbook) => readWorkbookSync(wb.toBuffer());

describe('merges', () => {
  it('round-trip and validate', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'title';
    ws.mergeCells('A1:C1');
    ws.mergeCells('A2:A5');
    expect(() => ws.mergeCells('B1:B3')).toThrow('overlaps existing merge "A1:C1"');
    expect(() => ws.mergeCells('D1')).toThrow('at least two cells');

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.merges).toEqual(['A1:C1', 'A2:A5']);
    loaded.unmergeCells('a1:c1');
    expect(loaded.merges).toEqual(['A2:A5']);
    expect(() => loaded.unmergeCells('Z9:Z10')).toThrow('No merge');
  });
});

describe('column widths and row heights', () => {
  it('round-trips widths, heights and hidden flags', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 1;
    ws.setColumnWidth('B', 25.5);
    ws.setColumnWidth(3, 8);
    ws.setColumnHidden('D');
    ws.setRowHeight(2, 42);
    ws.setRowHidden(3);

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.columnWidth('B')).toBe(25.5);
    expect(loaded.columnWidth(3)).toBe(8);
    expect(loaded.isColumnHidden('D')).toBe(true);
    expect(loaded.isColumnHidden('B')).toBe(false);
    expect(loaded.rowHeight(2)).toBe(42);
    expect(loaded.isRowHidden(3)).toBe(true);
    expect(loaded.rowHeight(1)).toBeUndefined();
  });

  it('splits an existing col range when one column inside it changes', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws._cols = [{ min: 1, max: 10, width: 12, customWidth: true }];
    ws.setColumnWidth(5, 30);
    expect(ws.columnWidth(4)).toBe(12);
    expect(ws.columnWidth(5)).toBe(30);
    expect(ws.columnWidth(6)).toBe(12);
    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.columnWidth(4)).toBe(12);
    expect(loaded.columnWidth(5)).toBe(30);
  });

  it('validates inputs', () => {
    const ws = new Workbook().addSheet();
    expect(() => ws.setColumnWidth('B', 0)).toThrow(EccellenteError);
    expect(() => ws.setRowHeight(0, 10)).toThrow('rows go from 1');
  });
});

describe('view settings', () => {
  it('round-trips freeze panes, grid lines and tab color', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 1;
    ws.freezePanes = 'B3';
    ws.showGridLines = false;
    ws.tabColor = '#FF6600';

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.freezePanes).toBe('B3');
    expect(loaded.showGridLines).toBe(false);
    expect(loaded.tabColor).toBe('#FF6600');
  });

  it('treats A1 as "nothing frozen" and validates refs', () => {
    const ws = new Workbook().addSheet();
    ws.freezePanes = 'A1';
    expect(ws.freezePanes).toBeUndefined();
    expect(() => (ws.freezePanes = 'bogus')).toThrow(EccellenteError);
  });

  it('freezes a single row (A2) and a single column (B1)', () => {
    const wb = new Workbook();
    const rows = wb.addSheet('Rows');
    rows.cell('A1').value = 1;
    rows.freezePanes = 'A2';
    const cols = wb.addSheet('Cols');
    cols.cell('A1').value = 1;
    cols.freezePanes = 'B1';
    const loaded = roundtrip(wb);
    expect(loaded.sheet('Rows').freezePanes).toBe('A2');
    expect(loaded.sheet('Cols').freezePanes).toBe('B1');
  });
});

describe('autofilter and data validation', () => {
  it('round-trips both', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'header';
    ws.autoFilter = 'A1:C10';
    ws.addDataValidation({
      range: 'B2:B10',
      type: 'list',
      formula1: '"Yes,No,Maybe"',
      allowBlank: true,
      showErrorMessage: true,
      errorTitle: 'Invalid value',
      error: 'Pick an option from the list',
    });

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.autoFilter).toBe('A1:C10');
    expect(loaded.dataValidations).toEqual([
      {
        range: 'B2:B10',
        type: 'list',
        formula1: '"Yes,No,Maybe"',
        allowBlank: true,
        showErrorMessage: true,
        errorTitle: 'Invalid value',
        error: 'Pick an option from the list',
      },
    ]);
  });

  it('validates the range on add', () => {
    const ws = new Workbook().addSheet();
    expect(() => ws.addDataValidation({ range: 'nope' })).toThrow(EccellenteError);
  });
});

describe('hyperlinks', () => {
  it('round-trips external and internal links, deduplicating rel targets', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Links');
    wb.addSheet('Target');
    ws.cell('A1').value = 'site';
    ws.cell('A1').hyperlink = 'https://example.com/caffè?q=1&r=2';
    ws.cell('A2').value = 'same site';
    ws.cell('A2').hyperlink = 'https://example.com/caffè?q=1&r=2';
    ws.cell('B1').value = 'go to Target';
    ws.cell('B1').hyperlink = '#Target!B2';

    const loaded = roundtrip(wb).sheet('Links');
    expect(loaded.cell('A1').hyperlink).toBe('https://example.com/caffè?q=1&r=2');
    expect(loaded.cell('A2').hyperlink).toBe('https://example.com/caffè?q=1&r=2');
    expect(loaded.cell('B1').hyperlink).toBe('#Target!B2');
    expect(loaded.cell('A1').value).toBe('site');
  });

  it('a hyperlink alone keeps the cell alive; clearing prunes it', () => {
    const ws = new Workbook().addSheet();
    ws.cell('C3').hyperlink = 'https://example.com';
    expect(ws.dimensions).toBe('C3:C3');
    ws.cell('C3').hyperlink = undefined;
    expect(ws.dimensions).toBeUndefined();
  });
});

describe('defined names', () => {
  it('round-trips workbook-scoped names', () => {
    const wb = new Workbook();
    const ws = wb.addSheet('Data');
    ws.cell('A1').value = 10;
    wb.definedNames.set('Prices', 'Data!$A$1:$A$10');
    wb.definedNames.set('TaxRate', '0.23');

    const loaded = roundtrip(wb);
    expect(loaded.definedNames.get('Prices')).toBe('Data!$A$1:$A$10');
    expect(loaded.definedNames.get('TaxRate')).toBe('0.23');
  });
});

describe('reading worksheet features from genuine files', () => {
  it('keeps sample.xlsx loading clean with the section capture in place', () => {
    const wb = readWorkbookSync(fixture('sample.xlsx'));
    expect(wb.sheet(0).cell('A1').value).toBe('This is cell A1 in Sheet 1');
    // sample.xlsx has default views: nothing frozen, gridlines on.
    expect(wb.sheet(0).freezePanes).toBeUndefined();
    expect(wb.sheet(0).showGridLines).toBe(true);
  });

  it('reads hyperlinks from a genuine file', () => {
    const wb = readWorkbookSync(fixture('hyperlink.xlsx'));
    let found = 0;
    for (const ws of wb.sheets) {
      for (const row of ws.rows()) {
        for (const cell of row.cells) {
          if (cell.hyperlink !== undefined) found++;
        }
      }
    }
    expect(found).toBeGreaterThan(0);
  });
});
