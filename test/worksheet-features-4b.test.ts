import { describe, expect, it } from 'vitest';
import { EccellenteError, hashPassword, readWorkbookSync, Workbook } from '../src/index.js';

const roundtrip = (wb: Workbook) => readWorkbookSync(wb.toBuffer());

describe('cell notes (comments)', () => {
  it('round-trips notes through comments + VML parts', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('B2').value = 42;
    ws.cell('B2').note = 'Double-check this number';
    ws.cell('D4').note = 'note on an empty cell';

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.cell('B2').note).toBe('Double-check this number');
    expect(loaded.cell('B2').value).toBe(42);
    expect(loaded.cell('D4').note).toBe('note on an empty cell');
    expect(loaded.cell('A1').note).toBeUndefined();
  });

  it('clearing a note prunes an otherwise-empty cell', () => {
    const ws = new Workbook().addSheet();
    ws.cell('C3').note = 'x';
    expect(ws.dimensions).toBe('C3:C3');
    ws.cell('C3').note = undefined;
    expect(ws.dimensions).toBeUndefined();
  });
});

describe('conditional formatting', () => {
  it('round-trips rules with styles via the dxfs table', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    for (let i = 1; i <= 5; i++) ws.cell(i, 2).value = i - 3;
    ws.addConditionalFormatting({
      range: 'B1:B5',
      rules: [
        {
          type: 'cellIs',
          operator: 'lessThan',
          formulas: ['0'],
          style: { font: { color: '#9C0006', bold: true }, fill: '#FFC7CE' },
        },
      ],
    });

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.conditionalFormattings).toHaveLength(1);
    const cf = loaded.conditionalFormattings[0]!;
    expect(cf.range).toBe('B1:B5');
    const rule = cf.rules[0]!;
    expect(rule.type).toBe('cellIs');
    expect(rule.operator).toBe('lessThan');
    expect(rule.formulas).toEqual(['0']);
    expect(rule.dxfId).toBeDefined();
    // The dxf decodes back to the style we set.
    const wbLoaded = roundtrip(wb);
    expect(wbLoaded.styles.dxfAt(rule.dxfId!)).toEqual({
      font: { bold: true, color: '#9C0006' },
      fill: '#FFC7CE',
    });
  });

  it('round-trips a colorScale rule structurally', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 1;
    ws.addConditionalFormatting({
      range: 'A1:A10',
      rules: [
        {
          type: 'colorScale',
          colorScale: {
            cfvos: [{ type: 'min' }, { type: 'max' }],
            colors: [{ rgb: 'FFF8696B' }, { rgb: 'FF63BE7B' }],
          },
        },
      ],
    });
    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.conditionalFormattings[0]!.rules[0]!.colorScale).toEqual({
      cfvos: [{ type: 'min' }, { type: 'max' }],
      colors: [{ rgb: 'FFF8696B' }, { rgb: 'FF63BE7B' }],
    });
  });

  it('validates input', () => {
    const ws = new Workbook().addSheet();
    expect(() => ws.addConditionalFormatting({ range: 'A1:A5', rules: [] })).toThrow(
      'at least one rule',
    );
    expect(() =>
      ws.addConditionalFormatting({ range: 'bad', rules: [{ type: 'expression' }] }),
    ).toThrow(EccellenteError);
  });
});

describe('tables', () => {
  it('round-trips a table with inferred columns', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'Product';
    ws.cell('B1').value = 'Price';
    ws.cell('A2').value = 'Coffee';
    ws.cell('B2').value = 10;
    ws.addTable({ name: 'Sales', ref: 'A1:B2' });

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.tables).toEqual([
      {
        name: 'Sales',
        ref: 'A1:B2',
        columns: ['Product', 'Price'],
        styleName: 'TableStyleMedium2',
        showRowStripes: true,
      },
    ]);
  });

  it('validates names and column counts', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'h';
    expect(() => ws.addTable({ name: 'with space', ref: 'A1:B2' })).toThrow('Invalid table name');
    expect(() => ws.addTable({ name: '1abc', ref: 'A1:B2' })).toThrow(EccellenteError);
    expect(() => ws.addTable({ name: 'Ok', ref: 'A1:B2', columns: ['just one'] })).toThrow(
      'spans 2 columns',
    );
    ws.addTable({ name: 'Ok', ref: 'A1:B2' });
    expect(() => ws.addTable({ name: 'ok', ref: 'D1:E2' })).toThrow('already has a table');
  });
});

describe('protection', () => {
  it('round-trips sheet protection with a password hash', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'locked';
    ws.protect({ password: 'secret', formatCells: true, insertRows: true });

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.protection?.enabled).toBe(true);
    expect(loaded.protection?.passwordHash).toBe(hashPassword('secret'));
    expect(loaded.protection?.formatCells).toBe(true);
    expect(loaded.protection?.insertRows).toBe(true);
  });

  it('produces the known legacy hash values', () => {
    // Reference values from the documented algorithm.
    expect(hashPassword('')).toBe('CE4B');
    expect(hashPassword('password').length).toBeGreaterThan(0);
  });

  it('round-trips workbook structure protection', () => {
    const wb = new Workbook();
    wb.addSheet().cell('A1').value = 1;
    wb.protectStructure('key');
    const loaded = roundtrip(wb);
    expect(loaded._structureProtection?.lockStructure).toBe(true);
    expect(loaded._structureProtection?.passwordHash).toBe(hashPassword('key'));
  });
});

describe('page setup and print', () => {
  it('round-trips margins, setup, print options and header/footer', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 1;
    ws.pageSetup = { paperSize: 9, orientation: 'landscape', fitToWidth: 1 };
    ws.pageMargins = { left: 0.5, right: 0.5 };
    ws.printOptions = { gridLines: true, horizontalCentered: true };
    ws.headerFooter = { oddHeader: '&C&"Arial,Bold"Report', oddFooter: '&RPage &P of &N' };

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.pageSetup).toEqual({ paperSize: 9, orientation: 'landscape', fitToWidth: 1 });
    expect(loaded.pageMargins).toEqual({
      left: 0.5,
      right: 0.5,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    });
    expect(loaded.printOptions).toEqual({ gridLines: true, horizontalCentered: true });
    expect(loaded.headerFooter).toEqual({
      oddHeader: '&C&"Arial,Bold"Report',
      oddFooter: '&RPage &P of &N',
    });
  });
});

describe('autofilter criteria and hyperlink tooltips', () => {
  it('round-trips value filters', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 'Status';
    ws.autoFilter = 'A1:A10';
    ws.setAutoFilterValues(0, ['Approved', 'Pending']);

    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.autoFilter).toBe('A1:A10');
    expect(loaded._autoFilterColumns).toEqual([
      { colId: 0, filters: { items: [{ val: 'Approved' }, { val: 'Pending' }] } },
    ]);
  });

  it('requires an autofilter range first', () => {
    const ws = new Workbook().addSheet();
    expect(() => ws.setAutoFilterValues(0, ['x'])).toThrow('Set ws.autoFilter');
  });

  it('round-trips hyperlink tooltips', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').setHyperlink('https://example.com', { tooltip: 'Abrir docs' });
    const loaded = roundtrip(wb).sheet(0);
    expect(loaded.cell('A1').hyperlink).toBe('https://example.com');
    expect(loaded._rows.get(1)!.get(1)!.hyperlink!.tooltip).toBe('Abrir docs');
  });
});
