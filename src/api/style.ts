/**
 * Public, plain-object cell styles and the deduplicating registry that maps
 * them to the format's shared tables (fonts/fills/borders/cellXfs).
 * The user writes `cell.style = { font: { bold: true } }`; index machinery
 * stays in here.
 */

import { EccellenteError } from '../errors.js';
import {
  BUILTIN_FORMATS_REVERSE,
  FIRST_CUSTOM_FORMAT_ID,
  formatCodeForId,
  isDateFormat,
  isDurationFormat,
} from '../sml/numberFormats.js';
import {
  type Alignment,
  type Border,
  type BorderSide,
  type BorderStyle,
  type Color,
  type Dxf,
  type Fill,
  type Font,
  parseStyleSheet,
  type StyleSheet,
  writeStyleSheet,
  type Xf,
} from '../sml/styles.js';
import type { DxfStyle } from './values.js';

// ---------------------------------------------------------------------------
// Public style types
// ---------------------------------------------------------------------------

/** "#RRGGBB", "RRGGBB" or "AARRGGBB" (Excel's native form). */
export type ColorInput = string;

export interface FontStyle {
  name?: string;
  size?: number;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean | 'single' | 'double' | 'singleAccounting' | 'doubleAccounting';
  strike?: boolean;
  color?: ColorInput;
}

export interface FillStyle {
  /** Solid fill color; the common case. */
  color?: ColorInput;
}

export type BorderEdgeInput = BorderStyle | { style: BorderStyle; color?: ColorInput };

export interface BorderInput {
  top?: BorderEdgeInput;
  right?: BorderEdgeInput;
  bottom?: BorderEdgeInput;
  left?: BorderEdgeInput;
  /** Shorthand applied to all four edges (specific edges override it). */
  all?: BorderEdgeInput;
}

export interface AlignmentStyle {
  horizontal?: typeof import('../sml/styles.js').HORIZONTAL_ALIGNMENTS[number];
  vertical?: typeof import('../sml/styles.js').VERTICAL_ALIGNMENTS[number];
  wrapText?: boolean;
  textRotation?: number;
  indent?: number;
  shrinkToFit?: boolean;
}

export interface CellStyle {
  font?: FontStyle;
  /** Fill color shorthand ("#FFE0B2") or object form. */
  fill?: ColorInput | FillStyle;
  border?: BorderInput;
  alignment?: AlignmentStyle;
  /** A format code like "0.00%" / "yyyy-mm-dd", or a built-in code. */
  numberFormat?: string;
}

// ---------------------------------------------------------------------------
// Registry
// ---------------------------------------------------------------------------

const DEFAULT_FONT: Font = { b: false, i: false, sz: 11, name: 'Calibri' };
const FILL_NONE: Fill = { patternFill: { patternType: 'none' } };
const FILL_GRAY125: Fill = { patternFill: { patternType: 'gray125' } };
const EMPTY_BORDER: Border = {};

/**
 * Owns the style tables of one workbook. Starts with Excel's conventional
 * defaults for new workbooks, or with the parsed tables of a loaded file —
 * existing cell style indices stay valid because table order is preserved.
 */
export class StyleRegistry {
  private fonts: Font[];
  private fills: Fill[];
  private borders: Border[];
  private cellXfs: Xf[];
  private cellStyleXfs: Xf[];
  private dxfs: Dxf[];
  private customFormats = new Map<number, string>();
  private readonly keyToDxf = new Map<string, number>();
  private readonly keyToXf = new Map<string, number>();
  private readonly keyToFont = new Map<string, number>();
  private readonly keyToFill = new Map<string, number>();
  private readonly keyToBorder = new Map<string, number>();
  private readonly codeToFormatId = new Map<string, number>();

  constructor(sheet?: StyleSheet) {
    if (sheet) {
      this.fonts = sheet.fonts.length > 0 ? sheet.fonts : [DEFAULT_FONT];
      this.fills = sheet.fills.length > 0 ? sheet.fills : [FILL_NONE, FILL_GRAY125];
      this.borders = sheet.borders.length > 0 ? sheet.borders : [EMPTY_BORDER];
      this.cellXfs = sheet.cellXfs.length > 0 ? sheet.cellXfs : [defaultXf()];
      this.cellStyleXfs = sheet.cellStyleXfs.length > 0 ? sheet.cellStyleXfs : [defaultXf()];
      this.dxfs = sheet.dxfs;
      for (const f of sheet.numFmts) this.customFormats.set(f.numFmtId, f.formatCode);
    } else {
      this.fonts = [DEFAULT_FONT];
      this.fills = [FILL_NONE, FILL_GRAY125];
      this.borders = [EMPTY_BORDER];
      this.cellXfs = [defaultXf()];
      this.cellStyleXfs = [defaultXf()];
      this.dxfs = [];
    }
    this.fonts.forEach((f, i) => {
      this.keyToFont.set(keyOf(f), i);
    });
    this.fills.forEach((f, i) => {
      this.keyToFill.set(keyOf(f), i);
    });
    this.borders.forEach((b, i) => {
      this.keyToBorder.set(keyOf(b), i);
    });
    this.cellXfs.forEach((xf, i) => {
      this.keyToXf.set(keyOf(xf), i);
    });
    this.dxfs.forEach((d, i) => {
      this.keyToDxf.set(keyOf(d), i);
    });
    for (const [id, code] of this.customFormats) this.codeToFormatId.set(code, id);
  }

  static parse(xml: Uint8Array | string): StyleRegistry {
    return new StyleRegistry(parseStyleSheet(xml));
  }

  /** cellXfs index for a public style object, deduplicating every table. */
  indexFor(style: CellStyle): number {
    const xf = defaultXf();
    if (style.numberFormat !== undefined) {
      xf.numFmtId = this.formatId(style.numberFormat);
      xf.applyNumberFormat = true;
    }
    if (style.font) {
      xf.fontId = this.intern(this.fonts, this.keyToFont, fontToSml(style.font));
      xf.applyFont = true;
    }
    if (style.fill !== undefined) {
      xf.fillId = this.intern(this.fills, this.keyToFill, fillToSml(style.fill));
      xf.applyFill = true;
    }
    if (style.border) {
      xf.borderId = this.intern(this.borders, this.keyToBorder, borderToSml(style.border));
      xf.applyBorder = true;
    }
    if (style.alignment) {
      xf.alignment = alignmentToSml(style.alignment);
      xf.applyAlignment = true;
    }
    return this.intern(this.cellXfs, this.keyToXf, xf);
  }

  /** Decode a cellXfs index back into a public style object. */
  styleAt(index: number): CellStyle | undefined {
    const xf = this.cellXfs[index];
    if (!xf) return undefined;
    const style: CellStyle = {};
    const numFmtId = xf.numFmtId ?? 0;
    if (numFmtId !== 0) {
      const code = formatCodeForId(numFmtId, this.customFormats);
      if (code !== undefined) style.numberFormat = code;
    }
    const font = this.fonts[xf.fontId ?? 0];
    if (font && (xf.fontId ?? 0) !== 0) style.font = fontFromSml(font);
    const fill = this.fills[xf.fillId ?? 0];
    if (fill && (xf.fillId ?? 0) > 1) {
      const f = fillFromSml(fill);
      if (f) style.fill = f;
    }
    const border = this.borders[xf.borderId ?? 0];
    if (border && (xf.borderId ?? 0) !== 0) {
      const b = borderFromSml(border);
      if (b) style.border = b;
    }
    if (xf.alignment) style.alignment = alignmentFromSml(xf.alignment);
    return Object.keys(style).length > 0 ? style : undefined;
  }

  /** Is this cellXfs index a (non-duration) date/time format? */
  isDateStyle(index: number): boolean {
    const xf = this.cellXfs[index];
    if (!xf) return false;
    const code = formatCodeForId(xf.numFmtId ?? 0, this.customFormats);
    return isDateFormat(code) && !isDurationFormat(code);
  }

  /** All date-styled cellXfs indices (for the worksheet reader's hot path). */
  dateStyleIndices(): Set<number> {
    const set = new Set<number>();
    for (let i = 0; i < this.cellXfs.length; i++) {
      if (this.isDateStyle(i)) set.add(i);
    }
    return set;
  }

  /** cellXfs index of the default date style (created on first use). */
  dateStyleIndex(): number {
    return this.indexFor({ numberFormat: 'mm-dd-yy' }); // built-in id 14
  }

  /**
   * dxfs index for a differential style (conditional formatting). Note the
   * format quirk: solid dxf fills carry the color in bgColor.
   */
  dxfIndexFor(style: DxfStyle): number {
    const dxf: Dxf = {};
    if (style.font) {
      const font: Dxf['font'] = { b: style.font.bold ?? false, i: style.font.italic ?? false };
      if (style.font.strike) font.strike = true;
      if (style.font.color !== undefined) font.color = { rgb: normalizeColor(style.font.color) };
      dxf.font = font;
    }
    if (style.numberFormat !== undefined) {
      dxf.numFmt = { numFmtId: this.formatId(style.numberFormat), formatCode: style.numberFormat };
    }
    if (style.fill !== undefined) {
      dxf.fill = { patternFill: { bgColor: { rgb: normalizeColor(style.fill) } } };
    }
    return this.intern(this.dxfs, this.keyToDxf, dxf);
  }

  /** Decode a dxfs index back into a DxfStyle (best effort). */
  dxfAt(index: number): DxfStyle | undefined {
    const dxf = this.dxfs[index];
    if (!dxf) return undefined;
    const style: DxfStyle = {};
    if (dxf.font) {
      const font: NonNullable<DxfStyle['font']> = {};
      if (dxf.font.b) font.bold = true;
      if (dxf.font.i) font.italic = true;
      if (dxf.font.strike) font.strike = true;
      if (dxf.font.color?.rgb !== undefined) font.color = displayColor(dxf.font.color.rgb);
      if (Object.keys(font).length > 0) style.font = font;
    }
    if (dxf.numFmt) style.numberFormat = dxf.numFmt.formatCode;
    const fillRgb = dxf.fill?.patternFill?.bgColor?.rgb ?? dxf.fill?.patternFill?.fgColor?.rgb;
    if (fillRgb !== undefined) style.fill = displayColor(fillRgb);
    return Object.keys(style).length > 0 ? style : undefined;
  }

  toXml(): string {
    return writeStyleSheet({
      numFmts: [...this.customFormats]
        .map(([numFmtId, formatCode]) => ({ numFmtId, formatCode }))
        .sort((a, b) => a.numFmtId - b.numFmtId),
      fonts: this.fonts,
      fills: this.fills,
      borders: this.borders,
      cellStyleXfs: this.cellStyleXfs,
      cellXfs: this.cellXfs,
      cellStyles: [{ name: 'Normal', xfId: 0, builtinId: 0 }],
      dxfs: this.dxfs,
    });
  }

  private intern<T>(table: T[], index: Map<string, number>, item: T): number {
    const key = keyOf(item);
    let idx = index.get(key);
    if (idx === undefined) {
      idx = table.length;
      table.push(item);
      index.set(key, idx);
    }
    return idx;
  }

  private formatId(code: string): number {
    const builtin = BUILTIN_FORMATS_REVERSE.get(code);
    if (builtin !== undefined) return builtin;
    const existing = this.codeToFormatId.get(code);
    if (existing !== undefined) return existing;
    let id = FIRST_CUSTOM_FORMAT_ID;
    while (this.customFormats.has(id)) id++;
    this.customFormats.set(id, code);
    this.codeToFormatId.set(code, id);
    return id;
  }
}

function defaultXf(): Xf {
  return { numFmtId: 0, fontId: 0, fillId: 0, borderId: 0, xfId: 0 };
}

/** Canonical key: JSON with sorted keys and undefined dropped. */
function keyOf(obj: unknown): string {
  return JSON.stringify(obj, (_k, v: unknown) => {
    if (v && typeof v === 'object' && !Array.isArray(v)) {
      const rec = v as Record<string, unknown>;
      const sorted: Record<string, unknown> = {};
      for (const k of Object.keys(rec).sort()) {
        if (rec[k] !== undefined) sorted[k] = rec[k];
      }
      return sorted;
    }
    return v;
  });
}

// ---------------------------------------------------------------------------
// Public ↔ SML conversions
// ---------------------------------------------------------------------------

/** Normalize a user color to Excel's ARGB form ("#4472C4" → "FF4472C4"). */
export function normalizeColor(input: ColorInput): string {
  return colorToSml(input).rgb!;
}

/** ARGB → display form ("FF4472C4" → "#4472C4"). */
export function displayColor(argb: string): string {
  const upper = argb.toUpperCase();
  return upper.startsWith('FF') ? `#${upper.slice(2)}` : upper;
}

function colorToSml(input: ColorInput): Color {
  let hex = input.startsWith('#') ? input.slice(1) : input;
  if (/^[0-9a-fA-F]{6}$/.test(hex)) hex = `FF${hex}`;
  if (!/^[0-9a-fA-F]{8}$/.test(hex)) {
    throw new EccellenteError(
      `Invalid color "${input}" (expected "#RRGGBB", "RRGGBB" or "AARRGGBB")`,
    );
  }
  return { rgb: hex.toUpperCase() };
}

function colorFromSml(color: Color): ColorInput | undefined {
  if (color.rgb === undefined) return undefined; // theme/indexed: phase 4+
  const rgb = color.rgb.toUpperCase();
  return rgb.startsWith('FF') ? `#${rgb.slice(2)}` : rgb;
}

function fontToSml(font: FontStyle): Font {
  const sml: Font = { b: font.bold ?? false, i: font.italic ?? false };
  if (font.name !== undefined) sml.name = font.name;
  if (font.size !== undefined) sml.sz = font.size;
  if (font.strike) sml.strike = true;
  if (font.underline !== undefined && font.underline !== false) {
    sml.u = font.underline === true ? 'single' : font.underline;
  }
  if (font.color !== undefined) sml.color = colorToSml(font.color);
  return sml;
}

function fontFromSml(font: Font): FontStyle {
  const out: FontStyle = {};
  if (font.name !== undefined) out.name = font.name;
  if (font.sz !== undefined) out.size = font.sz;
  if (font.b) out.bold = true;
  if (font.i) out.italic = true;
  if (font.strike) out.strike = true;
  if (font.u !== undefined && font.u !== 'none')
    out.underline = font.u === 'single' ? true : font.u;
  if (font.color) {
    const c = colorFromSml(font.color);
    if (c !== undefined) out.color = c;
  }
  return out;
}

function fillToSml(fill: ColorInput | FillStyle): Fill {
  const color = typeof fill === 'string' ? fill : fill.color;
  if (color === undefined) return FILL_NONE;
  return { patternFill: { patternType: 'solid', fgColor: colorToSml(color) } };
}

function fillFromSml(fill: Fill): ColorInput | undefined {
  const p = fill.patternFill;
  if (p?.patternType !== 'solid' || !p.fgColor) return undefined;
  return colorFromSml(p.fgColor);
}

function edgeToSml(edge: BorderEdgeInput): BorderSide {
  if (typeof edge === 'string') return { style: edge };
  const side: BorderSide = { style: edge.style };
  if (edge.color !== undefined) side.color = colorToSml(edge.color);
  return side;
}

function borderToSml(border: BorderInput): Border {
  const sml: Border = {};
  for (const edge of ['top', 'right', 'bottom', 'left'] as const) {
    const input = border[edge] ?? border.all;
    if (input !== undefined) sml[edge] = edgeToSml(input);
  }
  return sml;
}

function borderFromSml(border: Border): BorderInput | undefined {
  const out: BorderInput = {};
  let any = false;
  for (const edge of ['top', 'right', 'bottom', 'left'] as const) {
    const side = border[edge];
    if (!side?.style || side.style === 'none') continue;
    any = true;
    const color = side.color ? colorFromSml(side.color) : undefined;
    out[edge] = color !== undefined ? { style: side.style, color } : side.style;
  }
  return any ? out : undefined;
}

function alignmentToSml(a: AlignmentStyle): Alignment {
  const sml: Alignment = {};
  if (a.horizontal !== undefined) sml.horizontal = a.horizontal;
  if (a.vertical !== undefined) sml.vertical = a.vertical;
  if (a.wrapText !== undefined) sml.wrapText = a.wrapText;
  if (a.textRotation !== undefined) sml.textRotation = a.textRotation;
  if (a.indent !== undefined) sml.indent = a.indent;
  if (a.shrinkToFit !== undefined) sml.shrinkToFit = a.shrinkToFit;
  return sml;
}

function alignmentFromSml(a: Alignment): AlignmentStyle {
  const out: AlignmentStyle = {};
  if (a.horizontal !== undefined) out.horizontal = a.horizontal;
  if (a.vertical !== undefined) out.vertical = a.vertical;
  if (a.wrapText !== undefined) out.wrapText = a.wrapText;
  if (a.textRotation !== undefined) out.textRotation = a.textRotation;
  if (a.indent !== undefined) out.indent = a.indent;
  if (a.shrinkToFit !== undefined) out.shrinkToFit = a.shrinkToFit;
  return out;
}
