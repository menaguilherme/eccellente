/**
 * Built-in number formats and date detection. Ported from openpyxl's
 * styles/numbers.py, which follows ECMA-376 §18.8.30-31.
 */
export const BUILTIN_FORMATS: ReadonlyMap<number, string> = new Map([
  [0, 'General'],
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [5, '"$"#,##0_);("$"#,##0)'],
  [6, '"$"#,##0_);[Red]("$"#,##0)'],
  [7, '"$"#,##0.00_);("$"#,##0.00)'],
  [8, '"$"#,##0.00_);[Red]("$"#,##0.00)'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0_);(#,##0)'],
  [38, '#,##0_);[Red](#,##0)'],
  [39, '#,##0.00_);(#,##0.00)'],
  [40, '#,##0.00_);[Red](#,##0.00)'],
  [41, '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)'],
  [42, '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)'],
  [43, '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)'],
  [44, '_("$"* #,##0.00_)_("$"* \\(#,##0.00\\)_("$"* "-"??_)_(@_)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
]);

export const BUILTIN_FORMATS_REVERSE: ReadonlyMap<string, number> = new Map(
  [...BUILTIN_FORMATS].map(([id, code]) => [code, id]),
);

/** Custom formats are numbered from here up (ECMA-376 §18.8.30). */
export const FIRST_CUSTOM_FORMAT_ID = 164;

/** Common format codes, exported for DX. */
export const NumberFormats = {
  general: 'General',
  text: '@',
  integer: '0',
  decimal: '0.00',
  thousands: '#,##0.00',
  percent: '0%',
  percent00: '0.00%',
  scientific: '0.00E+00',
  date: 'yyyy-mm-dd',
  dateTime: 'yyyy-mm-dd h:mm:ss',
  time: 'h:mm:ss',
  duration: '[h]:mm:ss',
} as const;

// Strip quoted literals and bracket groups (colors, locales) — but NOT
// elapsed-time brackets like [h]/[mm]/[ss], which do indicate a time format.
const STRIP_RE = /"[^"]*"|\[(?!hh?\]|mm?\]|ss?\])[^\]]*\]/g;
// A date/time letter that is not escaped (\d) and not a spacing placeholder (_d).
const DATE_CHAR_RE = /(?<![_\\])[dmhys]/i;

const TIMEDELTA_RE = /\[hh?\](:mm(:ss(\.0*)?)?)?|\[mm?\](:ss(\.0*)?)?|\[ss?\](\.0*)?/i;

/** Does this format code render numbers as dates/times? */
export function isDateFormat(code: string | undefined): boolean {
  if (code === undefined) return false;
  const first = code.split(';')[0]!; // first section governs positive values
  return DATE_CHAR_RE.test(first.replace(STRIP_RE, ''));
}

/**
 * Elapsed-time (duration) formats like "[h]:mm:ss". These stay numeric when
 * reading: JavaScript has no duration type, and a Date would misrepresent
 * a 30-hour total.
 */
export function isDurationFormat(code: string | undefined): boolean {
  if (code === undefined) return false;
  return TIMEDELTA_RE.test(code.split(';')[0]!);
}

export function formatCodeForId(
  id: number,
  customFormats: ReadonlyMap<number, string>,
): string | undefined {
  return customFormats.get(id) ?? BUILTIN_FORMATS.get(id);
}
