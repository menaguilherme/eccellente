/**
 * A parsed XML element. Element names are local names (namespace prefixes
 * stripped); attribute names are kept as written in the document.
 */
export interface XmlElement {
  name: string;
  attrs: Record<string, string>;
  children: XmlElement[];
  /** Concatenated text content directly inside this element. */
  text: string;
}
