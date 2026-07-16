/**
 * Declarative XML ↔ object mapping with full TypeScript inference.
 *
 * One schema declaration produces the parser, the serializer and the static
 * type. This replaces openpyxl's `descriptors` + `Serialisable` metaclass
 * machinery, where each class repeats the same information three times
 * (descriptors, __init__ and __elements__).
 *
 *   const font = element('font', {
 *     name: valChild('name', Str).optional(),
 *     sz:   valChild('sz', Float).optional(),
 *     b:    flagChild('b'),
 *   });
 *   type Font = Infer<typeof font>;
 *   // => { name?: string; sz?: number; b?: boolean }
 *
 * Parsing ignores unknown attributes and child elements, so partial schemas
 * work against real-world files. Child write order is declaration order.
 */
import type { XmlElement } from './types.js';
import { escapeAttr, escapeText, XML_DECLARATION } from './write.js';

export class XmlSchemaError extends Error {
  constructor(message: string, path: string) {
    super(`<${path}>: ${message}`);
    this.name = 'XmlSchemaError';
  }
}

// ---------------------------------------------------------------------------
// Attribute value types (string in the document ↔ typed value in JS)
// ---------------------------------------------------------------------------

export interface AttrType<T> {
  readonly describe: string;
  parse(raw: string): T;
  render(value: T): string;
}

export const Str: AttrType<string> = {
  describe: 'a string',
  parse: (s) => s,
  render: (s) => s,
};

export const Int: AttrType<number> = {
  describe: 'an integer',
  parse: (s) => {
    const n = Number(s);
    if (!Number.isInteger(n)) throw new TypeError(`expected an integer, got "${s}"`);
    return n;
  },
  render: (n) => String(n),
};

export const Float: AttrType<number> = {
  describe: 'a number',
  parse: (s) => {
    const n = Number(s);
    if (Number.isNaN(n)) throw new TypeError(`expected a number, got "${s}"`);
    return n;
  },
  render: (n) => String(n),
};

/** OOXML boolean: "1"/"true" are true, "0"/"false" are false. */
export const Bool: AttrType<boolean> = {
  describe: 'a boolean',
  parse: (s) => {
    if (s === '1' || s === 'true') return true;
    if (s === '0' || s === 'false') return false;
    throw new TypeError(`expected a boolean ("1"/"0"/"true"/"false"), got "${s}"`);
  },
  render: (b) => (b ? '1' : '0'),
};

/** Enumerated string values, inferred as a literal union type. */
export function oneOf<const V extends readonly string[]>(...values: V): AttrType<V[number]> {
  const allowed = new Set<string>(values);
  return {
    describe: `one of ${values.map((v) => `"${v}"`).join(', ')}`,
    parse: (s) => {
      if (!allowed.has(s)) {
        throw new TypeError(
          `expected one of ${values.map((v) => `"${v}"`).join(', ')}, got "${s}"`,
        );
      }
      return s as V[number];
    },
    render: (v) => v,
  };
}

// ---------------------------------------------------------------------------
// Fields
// ---------------------------------------------------------------------------

/** Base class carrying the inferred output type as a phantom parameter. */
export abstract class SchemaField<O> {
  /** Phantom property used only for type inference; never set at runtime. */
  declare readonly __out: O;
  abstract readonly kind: string;
}

/** An XML attribute on the element itself: `<sheet name="..."/>`. */
export class AttrField<T, O = T> extends SchemaField<O> {
  readonly kind = 'attr';
  constructor(
    readonly type: AttrType<T>,
    readonly xmlName: string | undefined,
    readonly isOptional: boolean,
    readonly defaultValue: T | undefined,
  ) {
    super();
  }
  /** Absent attribute parses to `undefined`. */
  optional(): AttrField<T, T | undefined> {
    return new AttrField(this.type, this.xmlName, true, undefined);
  }
  /**
   * Absent attribute parses to `value`. The inferred type stays optional so
   * writers can omit the field (the attribute is then simply not written).
   */
  default(value: T): AttrField<T, T | undefined> {
    return new AttrField(this.type, this.xmlName, true, value);
  }
}

export function attr<T>(type: AttrType<T>, opts?: { xmlName?: string }): AttrField<T> {
  return new AttrField(type, opts?.xmlName, false, undefined);
}

/**
 * A child element whose entire payload is its `val` attribute, the OOXML
 * "nested value" idiom: `<sz val="11"/>`. A `default` applies when the child
 * is present but has no `val` attribute (e.g. `<u/>` means `single`).
 */
export class ValChildField<T, O = T> extends SchemaField<O> {
  readonly kind = 'valChild';
  constructor(
    readonly tag: string,
    readonly type: AttrType<T>,
    readonly isOptional: boolean,
    readonly defaultValue: T | undefined,
  ) {
    super();
  }
  optional(): ValChildField<T, T | undefined> {
    return new ValChildField(this.tag, this.type, true, this.defaultValue);
  }
  default(value: T): ValChildField<T, T | undefined> {
    return new ValChildField(this.tag, this.type, true, value);
  }
}

export function valChild<T>(tag: string, type: AttrType<T>): ValChildField<T> {
  return new ValChildField(tag, type, false, undefined);
}

/**
 * An OOXML boolean-property child: `<b/>` means true, `<b val="0"/>` means
 * false, absent means false. Written only when true.
 */
export class FlagChildField extends SchemaField<boolean | undefined> {
  readonly kind = 'flag';
  constructor(readonly tag: string) {
    super();
  }
}

export function flagChild(tag: string): FlagChildField {
  return new FlagChildField(tag);
}

/** A child element whose payload is its text content: `<t>hello</t>`. */
export class TextChildField<T, O = T> extends SchemaField<O> {
  readonly kind = 'textChild';
  constructor(
    readonly tag: string,
    readonly type: AttrType<T>,
    readonly isOptional: boolean,
  ) {
    super();
  }
  optional(): TextChildField<T, T | undefined> {
    return new TextChildField(this.tag, this.type, true);
  }
}

export function textChild<T>(tag: string, type: AttrType<T>): TextChildField<T> {
  return new TextChildField(tag, type, false);
}

/** The element's own text content. */
export class TextField<T> extends SchemaField<T> {
  readonly kind = 'text';
  constructor(readonly type: AttrType<T>) {
    super();
  }
}

export function text<T>(type: AttrType<T>): TextField<T> {
  return new TextField(type);
}

/** A single complex child element described by its own schema. */
export class ChildField<S extends AnyElementSchema, O> extends SchemaField<O> {
  readonly kind = 'child';
  constructor(
    readonly schema: S,
    readonly isOptional: boolean,
  ) {
    super();
  }
  optional(): ChildField<S, Infer<S> | undefined> {
    return new ChildField(this.schema, true);
  }
}

export function child<S extends AnyElementSchema>(schema: S): ChildField<S, Infer<S>> {
  return new ChildField(schema, false);
}

/** Zero or more repeated child elements: `<si>...</si><si>...</si>`. */
export class SeqField<S extends AnyElementSchema> extends SchemaField<Infer<S>[]> {
  readonly kind = 'seq';
  constructor(readonly schema: S) {
    super();
  }
}

export function seq<S extends AnyElementSchema>(schema: S): SeqField<S> {
  return new SeqField(schema);
}

/**
 * Repeated children inside a wrapper element, the OOXML list idiom:
 * `<fonts count="2"><font/>...</fonts>`. The wrapper is transparent — the
 * field's value is the inner array. With `count: true` the count attribute
 * is recomputed on write.
 */
export class WrappedSeqField<S extends AnyElementSchema> extends SchemaField<Infer<S>[]> {
  readonly kind = 'wrapped';
  constructor(
    readonly wrapperTag: string,
    readonly schema: S,
    readonly withCount: boolean,
  ) {
    super();
  }
}

export function wrappedSeq<S extends AnyElementSchema>(
  wrapperTag: string,
  schema: S,
  opts?: { count?: boolean },
): WrappedSeqField<S> {
  return new WrappedSeqField(wrapperTag, schema, opts?.count ?? false);
}

// ---------------------------------------------------------------------------
// Element schema and type inference
// ---------------------------------------------------------------------------

export type Shape = Record<string, SchemaField<any>>;

export interface ElementOpts {
  xmlns?: string;
  /** Extra namespace declarations emitted on the root, e.g. `{ r: "..." }`. */
  nsDecls?: Record<string, string>;
}

export class ElementSchema<S extends Shape = Shape> {
  constructor(
    readonly tagname: string,
    readonly shape: S,
    readonly opts: ElementOpts = {},
  ) {}
}

export type AnyElementSchema = ElementSchema<any>;

export function element<S extends Shape>(
  tagname: string,
  shape: S,
  opts?: ElementOpts,
): ElementSchema<S> {
  return new ElementSchema(tagname, shape, opts ?? {});
}

type OutOf<F> = F extends SchemaField<infer O> ? O : never;

type OptionalKeys<S extends Shape> = {
  [K in keyof S]: undefined extends OutOf<S[K]> ? K : never;
}[keyof S];

type Simplify<T> = { [K in keyof T]: T[K] } & {};

export type Infer<E extends AnyElementSchema> =
  E extends ElementSchema<infer S>
    ? Simplify<
        { [K in Exclude<keyof S, OptionalKeys<S>>]: OutOf<S[K]> } & {
          [K in OptionalKeys<S>]?: Exclude<OutOf<S[K]>, undefined>;
        }
      >
    : never;

// ---------------------------------------------------------------------------
// Parsing
// ---------------------------------------------------------------------------

function parseWith<T>(type: AttrType<T>, raw: string, where: string, path: string): T {
  try {
    return type.parse(raw);
  } catch (err) {
    throw new XmlSchemaError(`${where}: ${(err as Error).message}`, path);
  }
}

/**
 * Convert a parsed XML element into the typed object described by `schema`.
 * Unknown attributes and children are ignored.
 */
export function fromXml<E extends AnyElementSchema>(schema: E, el: XmlElement): Infer<E> {
  const path = schema.tagname;
  const out: Record<string, unknown> = {};
  const byTag = new Map<string, [string, SchemaField<any>]>();

  for (const [key, field] of Object.entries(schema.shape as Shape)) {
    switch (field.kind) {
      case 'attr': {
        const f = field as AttrField<unknown>;
        const name = f.xmlName ?? key;
        const raw = el.attrs[name];
        if (raw === undefined) {
          if (f.defaultValue !== undefined) out[key] = f.defaultValue;
          else if (!f.isOptional) {
            throw new XmlSchemaError(`missing required attribute "${name}"`, path);
          }
        } else {
          out[key] = parseWith(f.type, raw, `attribute "${name}"`, path);
        }
        break;
      }
      case 'text': {
        const f = field as TextField<unknown>;
        out[key] = parseWith(f.type, el.text, 'text content', path);
        break;
      }
      case 'flag': {
        out[key] = false;
        byTag.set((field as FlagChildField).tag, [key, field]);
        break;
      }
      case 'valChild':
      case 'textChild': {
        byTag.set((field as ValChildField<unknown> | TextChildField<unknown>).tag, [key, field]);
        break;
      }
      case 'child': {
        byTag.set((field as ChildField<AnyElementSchema, unknown>).schema.tagname, [key, field]);
        break;
      }
      case 'seq': {
        out[key] = [];
        byTag.set((field as SeqField<AnyElementSchema>).schema.tagname, [key, field]);
        break;
      }
      case 'wrapped': {
        out[key] = [];
        byTag.set((field as WrappedSeqField<AnyElementSchema>).wrapperTag, [key, field]);
        break;
      }
    }
  }

  for (const node of el.children) {
    const hit = byTag.get(node.name);
    if (!hit) continue;
    const [key, field] = hit;
    switch (field.kind) {
      case 'valChild': {
        const f = field as ValChildField<unknown>;
        const raw = node.attrs.val;
        if (raw === undefined) {
          if (f.defaultValue !== undefined) out[key] = f.defaultValue;
          else throw new XmlSchemaError(`<${f.tag}> is missing its "val" attribute`, path);
        } else {
          out[key] = parseWith(f.type, raw, `<${f.tag} val>`, path);
        }
        break;
      }
      case 'flag': {
        const raw = node.attrs.val;
        out[key] = raw === undefined ? true : parseWith(Bool, raw, `<${node.name} val>`, path);
        break;
      }
      case 'textChild': {
        const f = field as TextChildField<unknown>;
        out[key] = parseWith(f.type, node.text, `<${f.tag}>`, path);
        break;
      }
      case 'child': {
        out[key] = fromXml((field as ChildField<AnyElementSchema, unknown>).schema, node);
        break;
      }
      case 'seq': {
        (out[key] as unknown[]).push(fromXml((field as SeqField<AnyElementSchema>).schema, node));
        break;
      }
      case 'wrapped': {
        const f = field as WrappedSeqField<AnyElementSchema>;
        for (const inner of node.children) {
          if (inner.name === f.schema.tagname) {
            (out[key] as unknown[]).push(fromXml(f.schema, inner));
          }
        }
        break;
      }
    }
  }

  for (const [key, field] of Object.entries(schema.shape as Shape)) {
    if (out[key] !== undefined) continue;
    if (field.kind === 'valChild' || field.kind === 'textChild') {
      const f = field as ValChildField<unknown> | TextChildField<unknown>;
      if (!f.isOptional) throw new XmlSchemaError(`missing required element <${f.tag}>`, path);
    } else if (field.kind === 'child') {
      const f = field as ChildField<AnyElementSchema, unknown>;
      if (!f.isOptional) {
        throw new XmlSchemaError(`missing required element <${f.schema.tagname}>`, path);
      }
    }
  }

  return out as Infer<E>;
}

// ---------------------------------------------------------------------------
// Writing
// ---------------------------------------------------------------------------

/** Serialize a typed object to an XML string (no declaration, no root xmlns). */
export function toXml<E extends AnyElementSchema>(schema: E, value: Infer<E>): string {
  return writeElement(schema, value, false);
}

/** Serialize as a full document: XML declaration + root xmlns from the schema. */
export function toXmlDocument<E extends AnyElementSchema>(schema: E, value: Infer<E>): string {
  return XML_DECLARATION + writeElement(schema, value, true);
}

function writeElement(schema: AnyElementSchema, value: unknown, root: boolean): string {
  const v = value as Record<string, unknown>;
  let attrs = root && schema.opts.xmlns ? ` xmlns="${schema.opts.xmlns}"` : '';
  if (root && schema.opts.nsDecls) {
    for (const [prefix, uri] of Object.entries(schema.opts.nsDecls)) {
      attrs += ` xmlns:${prefix}="${uri}"`;
    }
  }
  let children = '';

  for (const [key, field] of Object.entries(schema.shape as Shape)) {
    const item = v[key];
    switch (field.kind) {
      case 'attr': {
        const f = field as AttrField<unknown>;
        if (item !== undefined) {
          attrs += ` ${f.xmlName ?? key}="${escapeAttr(f.type.render(item))}"`;
        }
        break;
      }
      case 'valChild': {
        const f = field as ValChildField<unknown>;
        if (item !== undefined) {
          children += `<${f.tag} val="${escapeAttr(f.type.render(item))}"/>`;
        }
        break;
      }
      case 'flag': {
        if (item === true) children += `<${(field as FlagChildField).tag}/>`;
        break;
      }
      case 'textChild': {
        const f = field as TextChildField<unknown>;
        if (item !== undefined) {
          const rendered = f.type.render(item);
          const preserve = /^\s|\s$/.test(rendered) ? ' xml:space="preserve"' : '';
          children += `<${f.tag}${preserve}>${escapeText(rendered)}</${f.tag}>`;
        }
        break;
      }
      case 'text': {
        const f = field as TextField<unknown>;
        if (item !== undefined) children += escapeText(f.type.render(item));
        break;
      }
      case 'child': {
        if (item !== undefined) {
          children += writeElement(
            (field as ChildField<AnyElementSchema, unknown>).schema,
            item,
            false,
          );
        }
        break;
      }
      case 'seq': {
        const f = field as SeqField<AnyElementSchema>;
        for (const entry of (item as unknown[] | undefined) ?? []) {
          children += writeElement(f.schema, entry, false);
        }
        break;
      }
      case 'wrapped': {
        const f = field as WrappedSeqField<AnyElementSchema>;
        const entries = (item as unknown[] | undefined) ?? [];
        if (entries.length > 0) {
          const count = f.withCount ? ` count="${entries.length}"` : '';
          children += `<${f.wrapperTag}${count}>`;
          for (const entry of entries) children += writeElement(f.schema, entry, false);
          children += `</${f.wrapperTag}>`;
        }
        break;
      }
    }
  }

  const tag = schema.tagname;
  return children === '' ? `<${tag}${attrs}/>` : `<${tag}${attrs}>${children}</${tag}>`;
}
