import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  type CellStyle,
  EccellenteError,
  isDateFormat,
  isDurationFormat,
  readWorkbookSync,
  StyleRegistry,
  Workbook,
} from '../src/index.js';

const fixture = (name: string) =>
  new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url)));

describe('date format detection (ported from openpyxl)', () => {
  it('recognizes date and time formats', () => {
    for (const fmt of ['mm-dd-yy', 'd-mmm-yy', 'h:mm:ss AM/PM', 'yyyy-mm-dd;@', 'm/d/yy h:mm']) {
      expect(isDateFormat(fmt), fmt).toBe(true);
    }
  });

  it('rejects non-date formats, including tricky ones', () => {
    for (const fmt of [
      'General',
      '0.00',
      '#,##0',
      '0.00E+00',
      '@',
      '"d" 0.00', // quoted literal containing a date letter
      '[Red]0.00', // bracket group
      '#,##0.00_);(#,##0.00)',
    ]) {
      expect(isDateFormat(fmt), fmt).toBe(false);
    }
  });

  it('treats durations as time formats but flags them separately', () => {
    expect(isDateFormat('[h]:mm:ss')).toBe(true);
    expect(isDurationFormat('[h]:mm:ss')).toBe(true);
    expect(isDurationFormat('h:mm:ss')).toBe(false);
  });
});

describe('StyleRegistry', () => {
  it('deduplicates identical styles into one xf', () => {
    const reg = new StyleRegistry();
    const a = reg.indexFor({ font: { bold: true }, fill: '#FFE0B2' });
    const b = reg.indexFor({ fill: '#FFE0B2', font: { bold: true } }); // key order differs
    const c = reg.indexFor({ font: { bold: true } });
    expect(a).toBe(b);
    expect(c).not.toBe(a);
  });

  it('maps builtin format codes to builtin ids and customs to 164+', () => {
    const reg = new StyleRegistry();
    const builtin = reg.indexFor({ numberFormat: '0.00%' });
    const custom = reg.indexFor({ numberFormat: '"USD" #,##0.00' });
    expect(reg.styleAt(builtin)?.numberFormat).toBe('0.00%');
    expect(reg.styleAt(custom)?.numberFormat).toBe('"USD" #,##0.00');
    expect(reg.toXml()).toContain('numFmtId="164"');
  });

  it('rejects malformed colors with a helpful message', () => {
    const reg = new StyleRegistry();
    expect(() => reg.indexFor({ fill: '#12345' })).toThrow(EccellenteError);
    expect(() => reg.indexFor({ fill: 'blue' })).toThrow('"#RRGGBB"');
  });
});

describe('cell.style end to end', () => {
  it('styles round-trip through a real save/load', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    const style: CellStyle = {
      font: {
        bold: true,
        italic: true,
        size: 14,
        name: 'Arial',
        color: '#AA0000',
        underline: true,
      },
      fill: '#FFE0B2',
      border: { all: 'thin', bottom: { style: 'double', color: '#0000AA' } },
      alignment: { horizontal: 'center', wrapText: true },
      numberFormat: '0.00%',
    };
    ws.cell('A1').value = 0.42;
    ws.cell('A1').style = style;

    const loaded = readWorkbookSync(wb.toBuffer());
    const back = loaded.sheet(0).cell('A1').style;
    expect(back?.font).toEqual(style.font);
    expect(back?.fill).toBe('#FFE0B2');
    expect(back?.border).toEqual({
      top: 'thin',
      right: 'thin',
      left: 'thin',
      bottom: { style: 'double', color: '#0000AA' },
    });
    expect(back?.alignment).toEqual({ horizontal: 'center', wrapText: true });
    expect(back?.numberFormat).toBe('0.00%');
  });

  it('styling an empty cell keeps it in the file', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('B2').style = { fill: '#00FF00' };
    const loaded = readWorkbookSync(wb.toBuffer());
    expect(loaded.sheet(0).cell('B2').style?.fill).toBe('#00FF00');
  });

  it('clearing the style removes it', () => {
    const wb = new Workbook();
    const ws = wb.addSheet();
    ws.cell('A1').value = 1;
    ws.cell('A1').style = { font: { bold: true } };
    ws.cell('A1').style = undefined;
    expect(ws.cell('A1').style).toBeUndefined();
  });

  it('reads dates from genuine Excel files as Date objects', () => {
    const wb = readWorkbookSync(fixture('sample.xlsx'));
    const dates = wb.sheet('Sheet4 - Dates');
    let sawDate = false;
    for (const row of dates.rows()) {
      for (const cell of row.cells) {
        if (cell.type === 'date') {
          sawDate = true;
          expect(cell.value).toBeInstanceOf(Date);
        }
      }
    }
    expect(sawDate).toBe(true);
  });

  it('adds a date format when writing dates into a loaded foreign workbook', () => {
    const wb = readWorkbookSync(fixture('sample.xlsx'));
    wb.sheet(0).cell('Z1').value = new Date(2026, 0, 2);
    const loaded = readWorkbookSync(wb.toBuffer());
    expect(loaded.sheet(0).cell('Z1').value).toEqual(new Date(2026, 0, 2));
    expect(loaded.sheet(0).cell('Z1').type).toBe('date');
  });
});
