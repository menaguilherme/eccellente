/**
 * Runnable tour of the library. From a fresh clone:
 *
 *   npm install
 *   npm run example
 *
 * Creates example/output/report.xlsx (open it in Excel!) and reads it back,
 * printing what it finds.
 */
import { mkdirSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { readWorkbook, Workbook } from '../src/index.js';

const outDir = fileURLToPath(new URL('./output/', import.meta.url));
mkdirSync(outDir, { recursive: true });
const path = `${outDir}report.xlsx`;

// ---------------------------------------------------------------------------
// 1. Build a workbook
// ---------------------------------------------------------------------------
const wb = new Workbook();
const ws = wb.addSheet('Sales');

// Header with style (plain objects, no class ceremony)
const header = ['Product', 'Category', 'Quantity', 'Price', 'Total', 'Updated'];
header.forEach((title, i) => {
  const cell = ws.cell(1, i + 1);
  cell.value = title;
  cell.style = {
    font: { bold: true, color: '#FFFFFF' },
    fill: '#4472C4',
    alignment: { horizontal: 'center' },
  };
});

// Data
const products: Array<[string, string, number, number]> = [
  ['Roasted coffee 1kg', 'food', 120, 42.5],
  ['Green tea 500g', 'food', 80, 28.9],
  ['Thermal mug', 'housewares', 45, 89.0],
  ['Paper filters', 'housewares', 300, 8.75],
  ['Manual grinder', 'equipment', 12, 315.0],
];
products.forEach(([name, category, qty, price], i) => {
  const row = i + 2;
  ws.cell(row, 1).value = name;
  ws.cell(row, 2).value = category;
  ws.cell(row, 3).value = qty;
  ws.cell(row, 4).value = price;
  ws.cell(row, 4).style = { numberFormat: '$ #,##0.00' };
  ws.cell(row, 5).formula = `=C${row}*D${row}`;
  ws.cell(row, 5).style = { numberFormat: '$ #,##0.00' };
  ws.cell(row, 6).value = new Date(2026, 6, 15, 9, 30);
});

// Worksheet features
ws.setColumnWidth('A', 24);
ws.setColumnWidth('F', 16);
ws.freezePanes = 'A2'; // header stays visible
ws.autoFilter = 'A1:F6';
ws.tabColor = '#4472C4';
ws.cell('A2').note = 'Best seller this quarter';
ws.cell('A1').hyperlink = 'https://github.com/menaguilherme/eccellente';
ws.addConditionalFormatting({
  range: 'C2:C6',
  rules: [
    {
      type: 'cellIs',
      operator: 'lessThan',
      formulas: ['50'],
      style: { font: { color: '#9C0006' }, fill: '#FFC7CE' },
    },
  ],
});
ws.addDataValidation({
  range: 'B2:B100',
  type: 'list',
  formula1: '"food,housewares,equipment"',
});

// A second sheet and a workbook-level defined name
const summary = wb.addSheet('Summary');
summary.cell('A1').value = 'Product count';
summary.cell('B1').formula = '=COUNTA(Sales!A2:A6)';
wb.definedNames.set('Prices', 'Sales!$D$2:$D$6');

await wb.save(path);
console.log(`✔ written: ${path}`);

// ---------------------------------------------------------------------------
// 2. Read it back
// ---------------------------------------------------------------------------
const loaded = await readWorkbook(path);
console.log(
  `✔ read back: ${loaded.sheets.length} sheets [${loaded.sheets.map((s) => s.name).join(', ')}]`,
);

const sales = loaded.sheet('Sales');
console.log(
  `  dimensions: ${sales.dimensions} | merges: ${sales.merges.length} | autofilter: ${sales.autoFilter}`,
);
for (const row of sales.rows()) {
  const values = row.cells.map((c) =>
    c.value instanceof Date ? c.value.toISOString().slice(0, 10) : c.value,
  );
  console.log(`  row ${row.number}:`, values.join(' | '));
}
console.log(`  A1 style:`, JSON.stringify(sales.cell('A1').style));
console.log(`  A2 note: "${sales.cell('A2').note}"`);
console.log(`  E2 formula: =${sales.cell('E2').formula}`);
