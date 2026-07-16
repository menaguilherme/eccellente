import { parseXml } from '../xml/parse.js';
import { attr, element, fromXml, type Infer, Str, seq, toXmlDocument } from '../xml/schema.js';

export const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';

const REL_BASE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/** Well-known relationship types used across a workbook package. */
export const REL_TYPE = {
  officeDocument: `${REL_BASE}/officeDocument`,
  worksheet: `${REL_BASE}/worksheet`,
  sharedStrings: `${REL_BASE}/sharedStrings`,
  styles: `${REL_BASE}/styles`,
  theme: `${REL_BASE}/theme`,
  coreProperties:
    'http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties',
  extendedProperties: `${REL_BASE}/extended-properties`,
} as const;

export const relationshipSchema = element('Relationship', {
  id: attr(Str, { xmlName: 'Id' }),
  type: attr(Str, { xmlName: 'Type' }),
  target: attr(Str, { xmlName: 'Target' }),
  targetMode: attr(Str, { xmlName: 'TargetMode' }).optional(),
});

export type Relationship = Infer<typeof relationshipSchema>;

export const relationshipsSchema = element(
  'Relationships',
  { rels: seq(relationshipSchema) },
  { xmlns: RELATIONSHIPS_NS },
);

export function parseRelationships(xml: string | Uint8Array): Relationship[] {
  return fromXml(relationshipsSchema, parseXml(xml)).rels;
}

export function writeRelationships(rels: Relationship[]): string {
  return toXmlDocument(relationshipsSchema, { rels });
}
