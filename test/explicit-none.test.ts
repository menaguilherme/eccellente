import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { openWorkbookStream, readWorkbookSync, Workbook } from '../src/index.js';

/** Excel and other writers may spell out the schema default "none" instead of omitting it. */
function workbookWithExplicitNone(): Uint8Array {
  const wb = new Workbook();
  const ws = wb.addSheet('S');
  ws.cell('A1').value = 'x';
  ws.cell('A1').style = { font: { bold: true, underline: true }, border: { top: 'thin' } };
  ws.addDataValidation({ range: 'A1', type: 'whole', prompt: 'hint' });

  const files = unzipSync(wb.toBuffer());
  const edit = (path: string, changes: [RegExp, string][]) => {
    let xml = strFromU8(files[path] as Uint8Array);
    for (const [pattern, replacement] of changes) {
      expect(xml, `${path} ${pattern}`).toMatch(pattern);
      xml = xml.replace(pattern, replacement);
    }
    files[path] = strToU8(xml);
  };
  edit('xl/styles.xml', [
    [/<u( val="single")?\/>/, '<u val="none"/>'],
    [/<\/font><\/fonts>/, '<scheme val="none"/></font></fonts>'],
    [/<top style="thin"\/>/, '<top style="none"/>'],
  ]);
  edit('xl/worksheets/sheet1.xml', [[/type="whole"/, 'type="none"']]);
  return zipSync(files);
}

describe('explicit "none" values', () => {
  it('reads them as absent', () => {
    const ws = readWorkbookSync(workbookWithExplicitNone()).sheet('S');
    expect(ws.cell('A1').style).toEqual({ font: { bold: true } });
    expect(ws.dataValidations).toEqual([{ range: 'A1', prompt: 'hint' }]);
  });

  it('opens them in the streaming reader', async () => {
    const wb = await openWorkbookStream(workbookWithExplicitNone());
    const rows = [];
    for await (const row of wb.rows('S')) rows.push(row.values);
    expect(rows).toEqual([['x']]);
  });
});
