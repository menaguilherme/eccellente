import { SaxParser } from './sax.js';
import type { XmlElement } from './types.js';

const decoder = new TextDecoder();

/**
 * Parse an XML document into a tree of XmlElement nodes.
 *
 * Namespace prefixes are stripped from element names (OOXML parts use a
 * single default namespace per part, so local names are unambiguous).
 * Attribute names are preserved as written, including prefixes like "r:id".
 */
export function parseXml(xml: string | Uint8Array): XmlElement {
  const source = typeof xml === 'string' ? xml : decoder.decode(xml);

  let root: XmlElement | undefined;
  const stack: XmlElement[] = [];

  const parser = new SaxParser({
    onOpenTag(name, attrs) {
      const el: XmlElement = { name: localName(name), attrs, children: [], text: '' };
      const parent = stack[stack.length - 1];
      if (parent) parent.children.push(el);
      else root = el;
      stack.push(el);
    },
    onCloseTag() {
      stack.pop();
    },
    onText(text) {
      const current = stack[stack.length - 1];
      if (current) current.text += text;
    },
  });

  parser.write(source);
  parser.close();

  if (!root) throw new Error('Invalid XML: document has no root element');
  return root;
}

function localName(name: string): string {
  const colon = name.indexOf(':');
  return colon === -1 ? name : name.slice(colon + 1);
}
