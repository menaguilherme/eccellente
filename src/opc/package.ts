import { ContentTypes } from './contentTypes.js';
import { parseRelationships, REL_TYPE, type Relationship } from './relationships.js';
import { readArchive } from './zip.js';

const decoder = new TextDecoder();

/**
 * An Open Packaging Conventions container: the zip + content types +
 * relationship graph that underlies every xlsx/xlsm file.
 *
 * Part names are normalized without a leading slash ("xl/workbook.xml").
 */
export class OpcPackage {
  private constructor(
    readonly parts: Map<string, Uint8Array>,
    readonly contentTypes: ContentTypes,
  ) {}

  static open(data: Uint8Array): OpcPackage {
    const parts = readArchive(data);
    const ct = parts.get('[Content_Types].xml');
    if (!ct) {
      throw new Error('Not a valid OOXML package: missing [Content_Types].xml');
    }
    return new OpcPackage(parts, ContentTypes.parse(ct));
  }

  hasPart(name: string): boolean {
    return this.parts.has(normalize(name));
  }

  part(name: string): Uint8Array {
    const data = this.parts.get(normalize(name));
    if (!data) {
      throw new Error(`Package has no part "${name}" (${this.parts.size} parts present)`);
    }
    return data;
  }

  partText(name: string): string {
    return decoder.decode(this.part(name));
  }

  /**
   * Relationships of a part, or the package-level relationships when no
   * part is given. ("xl/workbook.xml" → "xl/_rels/workbook.xml.rels")
   */
  relationshipsOf(partName?: string): Relationship[] {
    const relsPart = relsPartFor(partName);
    if (!this.hasPart(relsPart)) return [];
    return parseRelationships(this.part(relsPart));
  }

  /**
   * Resolve a relationship target to a normalized part name, relative to the
   * source part ("xl/workbook.xml" + "worksheets/sheet1.xml" → "xl/worksheets/sheet1.xml").
   */
  resolveTarget(sourcePart: string | undefined, rel: Relationship): string {
    if (rel.targetMode === 'External') {
      throw new Error(`Relationship "${rel.id}" is external (${rel.target}), not a package part`);
    }
    if (rel.target.startsWith('/')) return normalize(rel.target);
    const baseDir = sourcePart ? sourcePart.split('/').slice(0, -1) : [];
    const segments = [...baseDir];
    for (const segment of rel.target.split('/')) {
      if (segment === '' || segment === '.') continue;
      if (segment === '..') segments.pop();
      else segments.push(segment);
    }
    return segments.join('/');
  }

  /** Find the first relationship of a given type from a part (or the package root). */
  relByType(type: string, sourcePart?: string): Relationship | undefined {
    return this.relationshipsOf(sourcePart).find((r) => r.type === type);
  }

  /** The main document part (xl/workbook.xml in a spreadsheet). */
  mainPart(): string {
    const rel = this.relByType(REL_TYPE.officeDocument);
    if (!rel) {
      throw new Error('Package has no officeDocument relationship — is this a spreadsheet?');
    }
    return this.resolveTarget(undefined, rel);
  }
}

function normalize(name: string): string {
  return name.startsWith('/') ? name.slice(1) : name;
}

/** The .rels part that describes a part's relationships. */
export function relsPartFor(partName?: string): string {
  if (!partName) return '_rels/.rels';
  const normalized = normalize(partName);
  const slash = normalized.lastIndexOf('/');
  const dir = slash === -1 ? '' : normalized.slice(0, slash + 1);
  const base = slash === -1 ? normalized : normalized.slice(slash + 1);
  return `${dir}_rels/${base}.rels`;
}
