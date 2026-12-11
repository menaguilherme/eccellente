import { parseXml } from '../xml/parse.js';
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
  Str,
  toXml,
  toXmlDocument,
  valChild,
  wrappedSeq,
} from '../xml/schema.js';
import { SPREADSHEET_NS } from './sharedStrings.js';

export const colorSchema = element('color', {
  auto: attr(Bool).optional(),
  indexed: attr(Int).optional(),
  rgb: attr(Str).optional(),
  theme: attr(Int).optional(),
  tint: attr(Float).optional(),
});

export type Color = Infer<typeof colorSchema>;

// Child order follows CT_Font in ECMA-376.
export const fontSchema = element('font', {
  b: flagChild('b'),
  i: flagChild('i'),
  strike: flagChild('strike'),
  condense: flagChild('condense'),
  extend: flagChild('extend'),
  outline: flagChild('outline'),
  shadow: flagChild('shadow'),
  u: valChild(
    'u',
    oneOf('none', 'single', 'double', 'singleAccounting', 'doubleAccounting'),
  ).default('single'),
  vertAlign: valChild('vertAlign', oneOf('superscript', 'subscript', 'baseline')).optional(),
  sz: valChild('sz', Float).optional(),
  color: child(colorSchema).optional(),
  name: valChild('name', Str).optional(),
  family: valChild('family', Int).optional(),
  charset: valChild('charset', Int).optional(),
  scheme: valChild('scheme', oneOf('none', 'major', 'minor')).optional(),
});

export type Font = Infer<typeof fontSchema>;

export const numFmtSchema = element('numFmt', {
  numFmtId: attr(Int),
  formatCode: attr(Str),
});

export type NumFmt = Infer<typeof numFmtSchema>;

export const PATTERN_TYPES = [
  'none',
  'solid',
  'mediumGray',
  'darkGray',
  'lightGray',
  'darkHorizontal',
  'darkVertical',
  'darkDown',
  'darkUp',
  'darkGrid',
  'darkTrellis',
  'lightHorizontal',
  'lightVertical',
  'lightDown',
  'lightUp',
  'lightGrid',
  'lightTrellis',
  'gray125',
  'gray0625',
] as const;

const patternFillSchema = element('patternFill', {
  patternType: attr(oneOf(...PATTERN_TYPES)).optional(),
  fgColor: child(element('fgColor', colorSchema.shape)).optional(),
  bgColor: child(element('bgColor', colorSchema.shape)).optional(),
});

// Gradient fills are not modelled yet; on parse they yield an empty fill.
export const fillSchema = element('fill', {
  patternFill: child(patternFillSchema).optional(),
});

export type Fill = Infer<typeof fillSchema>;

export const BORDER_STYLES = [
  'thin',
  'medium',
  'thick',
  'dashed',
  'dotted',
  'double',
  'hair',
  'mediumDashed',
  'dashDot',
  'mediumDashDot',
  'dashDotDot',
  'mediumDashDotDot',
  'slantDashDot',
] as const;

export type BorderStyle = (typeof BORDER_STYLES)[number];

function borderSide(tag: string) {
  return element(tag, {
    // "none" is valid in files but means no edge, so it stays out of BorderStyle.
    style: attr(oneOf('none', ...BORDER_STYLES)).optional(),
    color: child(colorSchema).optional(),
  });
}

export const borderSchema = element('border', {
  diagonalUp: attr(Bool).optional(),
  diagonalDown: attr(Bool).optional(),
  left: child(borderSide('left')).optional(),
  right: child(borderSide('right')).optional(),
  top: child(borderSide('top')).optional(),
  bottom: child(borderSide('bottom')).optional(),
  diagonal: child(borderSide('diagonal')).optional(),
});

export type Border = Infer<typeof borderSchema>;
export type BorderSide = NonNullable<Border['left']>;

export const HORIZONTAL_ALIGNMENTS = [
  'general',
  'left',
  'center',
  'right',
  'fill',
  'justify',
  'centerContinuous',
  'distributed',
] as const;
export const VERTICAL_ALIGNMENTS = ['top', 'center', 'bottom', 'justify', 'distributed'] as const;

const alignmentSchema = element('alignment', {
  horizontal: attr(oneOf(...HORIZONTAL_ALIGNMENTS)).optional(),
  vertical: attr(oneOf(...VERTICAL_ALIGNMENTS)).optional(),
  textRotation: attr(Int).optional(),
  wrapText: attr(Bool).optional(),
  indent: attr(Int).optional(),
  shrinkToFit: attr(Bool).optional(),
});

export type Alignment = Infer<typeof alignmentSchema>;

const protectionSchema = element('protection', {
  locked: attr(Bool).optional(),
  hidden: attr(Bool).optional(),
});

export type Protection = Infer<typeof protectionSchema>;

export const xfSchema = element('xf', {
  numFmtId: attr(Int).default(0),
  fontId: attr(Int).default(0),
  fillId: attr(Int).default(0),
  borderId: attr(Int).default(0),
  xfId: attr(Int).optional(),
  applyNumberFormat: attr(Bool).optional(),
  applyFont: attr(Bool).optional(),
  applyFill: attr(Bool).optional(),
  applyBorder: attr(Bool).optional(),
  applyAlignment: attr(Bool).optional(),
  applyProtection: attr(Bool).optional(),
  alignment: child(alignmentSchema).optional(),
  protection: child(protectionSchema).optional(),
});

export type Xf = Infer<typeof xfSchema>;

const cellStyleSchema = element('cellStyle', {
  name: attr(Str),
  xfId: attr(Int),
  builtinId: attr(Int).optional(),
});

export type CellStyleEntry = Infer<typeof cellStyleSchema>;

/** Differential style (conditional formatting): sparse overrides. */
export const dxfSchema = element('dxf', {
  font: child(fontSchema).optional(),
  numFmt: child(numFmtSchema).optional(),
  fill: child(fillSchema).optional(),
  border: child(borderSchema).optional(),
});

export type Dxf = Infer<typeof dxfSchema>;

/**
 * The styleSheet part. Not modelled (dropped on save, documented in
 * docs/roadmap.md): tableStyles, custom indexedColors, extLst.
 */
export const styleSheetSchema = element(
  'styleSheet',
  {
    numFmts: wrappedSeq('numFmts', numFmtSchema, { count: true }),
    fonts: wrappedSeq('fonts', fontSchema, { count: true }),
    fills: wrappedSeq('fills', fillSchema, { count: true }),
    borders: wrappedSeq('borders', borderSchema, { count: true }),
    cellStyleXfs: wrappedSeq('cellStyleXfs', xfSchema, { count: true }),
    cellXfs: wrappedSeq('cellXfs', xfSchema, { count: true }),
    cellStyles: wrappedSeq('cellStyles', cellStyleSchema, { count: true }),
    dxfs: wrappedSeq('dxfs', dxfSchema, { count: true }),
  },
  { xmlns: SPREADSHEET_NS },
);

export type StyleSheet = Infer<typeof styleSheetSchema>;

export function parseStyleSheet(xml: Uint8Array | string): StyleSheet {
  return fromXml(styleSheetSchema, parseXml(xml));
}

export function writeStyleSheet(sheet: StyleSheet): string {
  return toXmlDocument(styleSheetSchema, sheet);
}

export function writeFont(font: Font): string {
  return toXml(fontSchema, font);
}
