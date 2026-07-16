/**
 * Parts we emit as templates: docProps use prefixed namespaces the schema
 * engine doesn't model yet.
 */
import { XML_DECLARATION } from '../xml/write.js';

export function coreProps(now: Date): string {
  const stamp = now.toISOString().replace(/\.\d{3}Z$/, 'Z');
  return (
    `${XML_DECLARATION}<cp:coreProperties` +
    ' xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"' +
    ' xmlns:dc="http://purl.org/dc/elements/1.1/"' +
    ' xmlns:dcterms="http://purl.org/dc/terms/"' +
    ' xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
    '<dc:creator>eccellente</dc:creator>' +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${stamp}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${stamp}</dcterms:modified>` +
    '</cp:coreProperties>'
  );
}

export function appProps(): string {
  return (
    `${XML_DECLARATION}<Properties` +
    ' xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">' +
    '<Application>eccellente</Application>' +
    '</Properties>'
  );
}
