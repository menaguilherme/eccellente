import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { OpcPackage, REL_TYPE } from '../src/index.js';

const sample = () =>
  OpcPackage.open(readFileSync(new URL('./fixtures/sample.xlsx', import.meta.url)));

describe('OpcPackage', () => {
  it('opens a genuine Excel file and reads its content types', () => {
    const pkg = sample();
    expect(pkg.contentTypes.typeOf('xl/workbook.xml')).toBe(
      'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml',
    );
    expect(pkg.contentTypes.typeOf('xl/sharedStrings.xml')).toContain('sharedStrings');
    expect(pkg.contentTypes.typeOf('_rels/.rels')).toContain('relationships');
  });

  it('locates the main workbook part via the officeDocument relationship', () => {
    expect(sample().mainPart()).toBe('xl/workbook.xml');
  });

  it('navigates from the workbook to its parts via relationships', () => {
    const pkg = sample();
    const workbook = pkg.mainPart();

    const strings = pkg.relByType(REL_TYPE.sharedStrings, workbook);
    expect(strings).toBeDefined();
    expect(pkg.resolveTarget(workbook, strings!)).toBe('xl/sharedStrings.xml');

    const sheets = pkg
      .relationshipsOf(workbook)
      .filter((r) => r.type === REL_TYPE.worksheet)
      .map((r) => pkg.resolveTarget(workbook, r));
    expect(sheets).toHaveLength(4);
    expect(sheets).toContain('xl/worksheets/sheet1.xml');
  });

  it('resolves relative targets with ../ and absolute targets', () => {
    const pkg = sample();
    const rel = { id: 'x', type: 'y', target: '../sharedStrings.xml' };
    expect(pkg.resolveTarget('xl/worksheets/sheet1.xml', rel)).toBe('xl/sharedStrings.xml');
    expect(pkg.resolveTarget('xl/workbook.xml', { ...rel, target: '/xl/styles.xml' })).toBe(
      'xl/styles.xml',
    );
  });

  it('fails loudly on missing parts and non-zip data', () => {
    expect(() => sample().part('xl/nope.xml')).toThrow('no part "xl/nope.xml"');
    expect(() => OpcPackage.open(new Uint8Array([1, 2, 3]))).toThrow('Not a valid xlsx');
  });
});
