import { readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import {
  openWorkbookStream,
  readWorkbookSync,
  StreamingWorkbookWriter,
  Workbook,
} from '../src/index.js';

const fixturePath = (name: string) => fileURLToPath(new URL(`./fixtures/${name}`, import.meta.url));
const fixture = (name: string) => new Uint8Array(readFileSync(fixturePath(name)));

describe('streaming read', () => {
  it('streams rows from a genuine Excel file, matching the sync reader', async () => {
    const stream = await openWorkbookStream(fixture('sample.xlsx'));
    expect(stream.sheetNames).toEqual([
      'Sheet1 - Text',
      'Sheet2 - Numbers',
      'Sheet3 - Formulas',
      'Sheet4 - Dates',
    ]);

    const rows: Array<{ number: number; a: unknown }> = [];
    for await (const row of stream.rows('Sheet1 - Text')) {
      rows.push({ number: row.number, a: row.values[0] });
    }
    expect(rows).toEqual([
      { number: 1, a: 'This is cell A1 in Sheet 1' },
      { number: 5, a: null }, // G5 has the value; A5 is a gap
    ]);

    // Full cross-check against the sync reader on the numbers sheet.
    const sync = readWorkbookSync(fixture('sample.xlsx')).sheet('Sheet2 - Numbers');
    const streamed = new Map<string, unknown>();
    for await (const row of stream.rows('Sheet2 - Numbers')) {
      row.values.forEach((v, i) => {
        if (v !== null) streamed.set(`${row.number}:${i + 1}`, v);
      });
    }
    for (const row of sync.rows()) {
      for (const cell of row.cells) {
        if (cell.value !== null) {
          expect(streamed.get(`${cell.row}:${cell.col}`)).toEqual(cell.value);
        }
      }
    }
  });

  it('opens from a file path and resolves dates via styles', async () => {
    const stream = await openWorkbookStream(fixturePath('sample.xlsx'));
    let sawDate = false;
    for await (const row of stream.rows('Sheet4 - Dates')) {
      for (const v of row.values) if (v instanceof Date) sawDate = true;
    }
    expect(sawDate).toBe(true);
  });

  it('exposes formulas per row', async () => {
    const stream = await openWorkbookStream(fixture('sample.xlsx'));
    let sawFormula = false;
    for await (const row of stream.rows('Sheet3 - Formulas')) {
      if (row.formulas && row.formulas.size > 0) sawFormula = true;
    }
    expect(sawFormula).toBe(true);
  });

  it('fails helpfully on unknown sheets', async () => {
    const stream = await openWorkbookStream(fixture('sample.xlsx'));
    await expect(async () => {
      for await (const _ of stream.rows('Nope')) {
        // unreachable
      }
    }).rejects.toThrow('Available: "Sheet1 - Text"');
  });
});

describe('streaming write', () => {
  it('round-trips values, strings dedup and dates through a streamed file', async () => {
    const writer = StreamingWorkbookWriter.create();
    const sheet = writer.addSheet('Data');
    sheet.addRow(['nome', 'valor', 'ativo', 'quando']);
    for (let i = 0; i < 500; i++) {
      sheet.addRow([`item-${i % 50}`, i * 1.5, i % 2 === 0, new Date(2026, 0, 1 + (i % 28))]);
    }
    const extra = writer.addSheet('Extra');
    extra.addRow(['second sheet']);
    const bytes = await writer.finish();

    const wb = readWorkbookSync(bytes);
    expect(wb.sheets.map((s) => s.name)).toEqual(['Data', 'Extra']);
    const ws = wb.sheet('Data');
    expect(ws.cell('A1').value).toBe('nome');
    expect(ws.cell('A2').value).toBe('item-0');
    expect(ws.cell('B3').value).toBe(1.5);
    expect(ws.cell('C2').value).toBe(true);
    expect(ws.cell('D2').value).toEqual(new Date(2026, 0, 1));
    expect(ws.maxRow).toBe(501);
    expect(wb.sheet('Extra').cell('A1').value).toBe('second sheet');
  });

  it('applies per-cell styles through the shared registry', async () => {
    const writer = StreamingWorkbookWriter.create();
    const sheet = writer.addSheet();
    sheet.addRow(['Title'], { styles: [{ font: { bold: true } }], height: 30 });
    const bytes = await writer.finish();
    const ws = readWorkbookSync(bytes).sheet(0);
    expect(ws.cell('A1').style?.font?.bold).toBe(true);
    expect(ws.rowHeight(1)).toBe(30);
  });

  it('enforces the one-sheet-at-a-time contract', async () => {
    const writer = StreamingWorkbookWriter.create();
    const first = writer.addSheet('A');
    first.addRow([1]);
    writer.addSheet('B');
    expect(() => first.addRow([2])).toThrow('finalized');
    expect(() => writer.addSheet('a')).toThrow('already has a sheet');
    await writer.finish();
    expect(() => writer.addSheet('C')).toThrow('already finished');
  });

  it('a streamed file can be read back by the streaming reader', async () => {
    const writer = StreamingWorkbookWriter.create();
    const sheet = writer.addSheet('Loop');
    sheet.addRow(['x', 1]);
    sheet.addRow([null, 2]);
    const bytes = await writer.finish();

    const stream = await openWorkbookStream(bytes);
    const rows = [];
    for await (const row of stream.rows('Loop')) rows.push(row.values);
    expect(rows).toEqual([
      ['x', 1],
      [null, 2],
    ]);
  });

  it('interops with the full Workbook model', async () => {
    // Files written by the regular writer stream fine too.
    const wb = new Workbook();
    wb.addSheet('M').cell('B2').value = 'ok';
    const stream = await openWorkbookStream(wb.toBuffer());
    const rows = [];
    for await (const row of stream.rows(0)) rows.push(row);
    expect(rows).toHaveLength(1);
    expect(rows[0]!.values).toEqual([null, 'ok']);
  });
});
