import { parseXml } from '../xml/parse.js';
import {
  attr,
  element,
  fromXml,
  type Infer,
  Int,
  Str,
  seq,
  textChild,
  toXmlDocument,
} from '../xml/schema.js';

export const SPREADSHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

// Rich-text run. Run properties (<rPr>) are not modelled yet — plain text
// only for now; runs keep their text so no visible content is lost.
const runSchema = element('r', {
  t: textChild('t', Str),
});

export const siSchema = element('si', {
  t: textChild('t', Str).optional(),
  runs: seq(runSchema),
});

export type StringItem = Infer<typeof siSchema>;

export const sstSchema = element(
  'sst',
  {
    count: attr(Int).optional(),
    uniqueCount: attr(Int).optional(),
    items: seq(siSchema),
  },
  { xmlns: SPREADSHEET_NS },
);

export type SharedStrings = Infer<typeof sstSchema>;

export function parseSharedStrings(xml: string | Uint8Array): SharedStrings {
  return fromXml(sstSchema, parseXml(xml));
}

export function writeSharedStrings(sst: SharedStrings): string {
  return toXmlDocument(sstSchema, sst);
}

/** The visible text of a string item, whether plain or rich-text runs. */
export function plainText(si: StringItem): string {
  if (si.t !== undefined) return si.t;
  return si.runs.map((r) => r.t).join('');
}
