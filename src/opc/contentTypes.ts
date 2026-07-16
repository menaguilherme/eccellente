import { parseXml } from '../xml/parse.js';
import { attr, element, fromXml, type Infer, Str, seq, toXmlDocument } from '../xml/schema.js';

export const CONTENT_TYPES_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

const defaultSchema = element('Default', {
  extension: attr(Str, { xmlName: 'Extension' }),
  contentType: attr(Str, { xmlName: 'ContentType' }),
});

const overrideSchema = element('Override', {
  partName: attr(Str, { xmlName: 'PartName' }),
  contentType: attr(Str, { xmlName: 'ContentType' }),
});

export const typesSchema = element(
  'Types',
  {
    defaults: seq(defaultSchema),
    overrides: seq(overrideSchema),
  },
  { xmlns: CONTENT_TYPES_NS },
);

export type ContentTypesData = Infer<typeof typesSchema>;

/** The `[Content_Types].xml` part: maps part names to MIME content types. */
export class ContentTypes {
  constructor(readonly data: ContentTypesData) {}

  static parse(xml: string | Uint8Array): ContentTypes {
    return new ContentTypes(fromXml(typesSchema, parseXml(xml)));
  }

  /** Content type for a part name (with or without leading slash). */
  typeOf(partName: string): string | undefined {
    const normalized = partName.startsWith('/') ? partName : `/${partName}`;
    const override = this.data.overrides.find((o) => o.partName === normalized);
    if (override) return override.contentType;
    const dot = normalized.lastIndexOf('.');
    if (dot === -1) return undefined;
    const ext = normalized.slice(dot + 1).toLowerCase();
    return this.data.defaults.find((d) => d.extension.toLowerCase() === ext)?.contentType;
  }

  toXml(): string {
    return toXmlDocument(typesSchema, this.data);
  }
}
