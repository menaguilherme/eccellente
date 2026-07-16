import { describe, expect, expectTypeOf, it } from 'vitest';
import {
  attr,
  Bool,
  child,
  element,
  Float,
  flagChild,
  fromXml,
  type Infer,
  Int,
  oneOf,
  parseXml,
  Str,
  seq,
  toXml,
  toXmlDocument,
  valChild,
  wrappedSeq,
  XmlSchemaError,
} from '../src/index.js';

const color = element('color', {
  rgb: attr(Str).optional(),
  theme: attr(Int).optional(),
});

const font = element('font', {
  b: flagChild('b'),
  u: valChild('u', oneOf('single', 'double')).default('single'),
  sz: valChild('sz', Float).optional(),
  color: child(color).optional(),
  name: valChild('name', Str).optional(),
});

describe('type inference', () => {
  it('derives the static type from the schema', () => {
    type Font = Infer<typeof font>;
    expectTypeOf<Font>().toEqualTypeOf<{
      b?: boolean;
      u?: 'single' | 'double';
      sz?: number;
      color?: { rgb?: string; theme?: number };
      name?: string;
    }>();
  });

  it('marks fields without .optional() as required', () => {
    const sheet = element('sheet', { name: attr(Str), sheetId: attr(Int) });
    type Sheet = Infer<typeof sheet>;
    expectTypeOf<Sheet>().toEqualTypeOf<{ name: string; sheetId: number }>();
  });
});

describe('fromXml', () => {
  it('parses attributes, nested values, flags and complex children', () => {
    const parsed = fromXml(
      font,
      parseXml('<font><b/><sz val="11"/><color rgb="FF0000FF"/><name val="Calibri"/></font>'),
    );
    expect(parsed).toEqual({
      b: true,
      sz: 11,
      color: { rgb: 'FF0000FF' },
      name: 'Calibri',
    });
  });

  it('applies the default when a val-child is present without val (<u/> means single)', () => {
    expect(fromXml(font, parseXml('<font><u/></font>')).u).toBe('single');
    expect(fromXml(font, parseXml('<font><u val="double"/></font>')).u).toBe('double');
    expect(fromXml(font, parseXml('<font/>')).u).toBeUndefined();
  });

  it('treats <b val="0"/> as false and absent flags as false', () => {
    expect(fromXml(font, parseXml('<font><b val="0"/></font>')).b).toBe(false);
    expect(fromXml(font, parseXml('<font/>')).b).toBe(false);
  });

  it('ignores unknown attributes and elements', () => {
    const parsed = fromXml(font, parseXml('<font weird="1"><unknown/><sz val="10"/></font>'));
    expect(parsed.sz).toBe(10);
  });

  it('reports missing required attributes with the element path', () => {
    const sheet = element('sheet', { name: attr(Str) });
    expect(() => fromXml(sheet, parseXml('<sheet/>'))).toThrow(XmlSchemaError);
    expect(() => fromXml(sheet, parseXml('<sheet/>'))).toThrow(
      '<sheet>: missing required attribute "name"',
    );
  });

  it('reports enum violations with the allowed values', () => {
    expect(() => fromXml(font, parseXml('<font><u val="wavy"/></font>'))).toThrow(
      /expected one of "single", "double", got "wavy"/,
    );
  });

  it('parses sequences and wrapped sequences', () => {
    const fonts = element('styleSheet', { fonts: wrappedSeq('fonts', font, { count: true }) });
    const parsed = fromXml(
      fonts,
      parseXml('<styleSheet><fonts count="2"><font><b/></font><font/></fonts></styleSheet>'),
    );
    expect(parsed.fonts).toHaveLength(2);
    expect(parsed.fonts[0]?.b).toBe(true);

    const list = element('list', { items: seq(element('item', { v: attr(Int) })) });
    expect(fromXml(list, parseXml('<list><item v="1"/><item v="2"/></list>')).items).toEqual([
      { v: 1 },
      { v: 2 },
    ]);
    expect(fromXml(list, parseXml('<list/>')).items).toEqual([]);
  });
});

describe('toXml', () => {
  it('writes children in declaration order and skips undefined/false', () => {
    expect(toXml(font, { b: true, sz: 11, name: 'Calibri' })).toBe(
      '<font><b/><sz val="11"/><name val="Calibri"/></font>',
    );
    expect(toXml(font, {})).toBe('<font/>');
  });

  it('escapes attribute and text content', () => {
    const cell = element('c', { formula: valChild('f', Str).optional() });
    expect(toXml(cell, { formula: 'IF(A1<5,"x & y",\'"\')' })).toBe(
      '<c><f val="IF(A1&lt;5,&quot;x &amp; y&quot;,\'&quot;\')"/></c>',
    );
  });

  it('recomputes wrapper counts', () => {
    const fonts = element('styleSheet', { fonts: wrappedSeq('fonts', font, { count: true }) });
    expect(toXml(fonts, { fonts: [{}, {}, {}] })).toBe(
      '<styleSheet><fonts count="3"><font/><font/><font/></fonts></styleSheet>',
    );
  });

  it('writes documents with declaration and xmlns', () => {
    const root = element('root', { v: attr(Bool) }, { xmlns: 'urn:test' });
    expect(toXmlDocument(root, { v: true })).toBe(
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<root xmlns="urn:test" v="1"/>',
    );
  });
});
