import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  fromXml,
  OpcPackage,
  parseRelationships,
  parseSharedStrings,
  parseStyleSheet,
  parseXml,
  plainText,
  writeFont,
  writeRelationships,
  writeSharedStrings,
} from '../src/index.js';
import { relationshipsSchema } from '../src/opc/relationships.js';
import { sstSchema } from '../src/sml/sharedStrings.js';
import { fontSchema } from '../src/sml/styles.js';

const fixture = (name: string) => readFileSync(new URL(`./fixtures/${name}`, import.meta.url));

describe('round-trip against a genuine Excel file', () => {
  const pkg = OpcPackage.open(fixture('sample.xlsx'));

  it('sharedStrings: parse → write → parse yields the same data', () => {
    const original = parseSharedStrings(pkg.part('xl/sharedStrings.xml'));
    expect(original.items.length).toBeGreaterThan(0);
    expect(original.items.map(plainText).every((t) => typeof t === 'string')).toBe(true);

    const rewritten = writeSharedStrings(original);
    const reparsed = fromXml(sstSchema, parseXml(rewritten));
    expect(reparsed).toEqual(original);
  });

  it('relationships: parse → write → parse yields the same data', () => {
    for (const relsPart of ['_rels/.rels', 'xl/_rels/workbook.xml.rels']) {
      const original = parseRelationships(pkg.part(relsPart));
      expect(original.length).toBeGreaterThan(0);
      const reparsed = fromXml(relationshipsSchema, parseXml(writeRelationships(original)));
      expect(reparsed.rels).toEqual(original);
    }
  });

  it('styles: fonts from a genuine styleSheet round-trip', () => {
    const sheet = parseStyleSheet(pkg.part('xl/styles.xml'));
    expect(sheet.fonts.length).toBeGreaterThan(0);
    for (const font of sheet.fonts) {
      const reparsed = fromXml(fontSchema, parseXml(writeFont(font)));
      expect(reparsed).toEqual(font);
    }
  });

  it('also survives a styles-heavy file', () => {
    const styled = OpcPackage.open(fixture('empty-with-styles.xlsx'));
    const sheet = parseStyleSheet(styled.part('xl/styles.xml'));
    for (const font of sheet.fonts) {
      const reparsed = fromXml(fontSchema, parseXml(writeFont(font)));
      expect(reparsed).toEqual(font);
    }
  });
});
