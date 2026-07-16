/**
 * Minimal incremental SAX parser for the XML subset used by OOXML parts.
 * Replaces the archived `saxes` dependency (see docs/dependencias.md for the
 * measured comparison against sax-wasm / fast-xml-parser).
 *
 * Supported: elements, attributes (both quote styles), text, CDATA,
 * predefined + numeric character entities, comments and processing
 * instructions (skipped), BOM, chunked input with constructs split across
 * chunk boundaries.
 *
 * Rejected by design: DOCTYPE (OOXML never carries one; refusing it rules
 * out entity-expansion attacks) and undefined entities.
 */

export class XmlSyntaxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'XmlSyntaxError';
  }
}

export interface SaxHandlers {
  onOpenTag(name: string, attrs: Record<string, string>): void;
  onCloseTag(name: string): void;
  /** Raw character data; may arrive in multiple pieces per text node. */
  onText(text: string): void;
}

const GT = 62; // >
const SLASH = 47; // /
const BANG = 33; // !
const QUESTION = 63; // ?
const QUOT = 34; // "
const APOS = 39; // '
const EQ = 61; // =

function isWs(c: number): boolean {
  return c === 32 || c === 9 || c === 10 || c === 13;
}

export class SaxParser {
  private tail = '';
  private readonly stack: string[] = [];
  private docStarted = false;
  private rootClosed = false;
  private closed = false;

  constructor(private readonly h: SaxHandlers) {}

  write(chunk: string): void {
    if (this.closed) throw new XmlSyntaxError('Parser already closed');
    if (chunk === '') return;
    const s = this.tail === '' ? chunk : this.tail + chunk;
    this.tail = '';
    let pos = 0;
    const n = s.length;

    if (!this.docStarted) {
      this.docStarted = true;
      if (s.charCodeAt(0) === 0xfeff) pos = 1;
    }

    while (pos < n) {
      const lt = s.indexOf('<', pos);
      if (lt === -1) {
        this.emitSplittableText(s, pos, n);
        return;
      }
      if (lt > pos) this.emitText(s, pos, lt);
      const next = this.parseConstruct(s, lt, n);
      if (next === -1) {
        this.tail = s.slice(lt);
        return;
      }
      pos = next;
    }
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    if (this.tail !== '') {
      if (this.tail.startsWith('<')) {
        throw new XmlSyntaxError(`Unexpected end of XML inside "${preview(this.tail)}"`);
      }
      this.emitText(this.tail, 0, this.tail.length);
      this.tail = '';
    }
    if (this.stack.length > 0) {
      throw new XmlSyntaxError(
        `Unexpected end of XML: <${this.stack[this.stack.length - 1]}> was never closed`,
      );
    }
  }

  /** Returns the position after the construct, or -1 if more data is needed. */
  private parseConstruct(s: string, lt: number, n: number): number {
    if (lt + 1 >= n) return -1;
    const c1 = s.charCodeAt(lt + 1);

    if (c1 === SLASH) {
      const gt = s.indexOf('>', lt + 2);
      if (gt === -1) return -1;
      let end = gt;
      while (end > lt + 2 && isWs(s.charCodeAt(end - 1))) end--;
      const name = s.slice(lt + 2, end);
      const open = this.stack.pop();
      if (open === undefined) {
        throw new XmlSyntaxError(`Unexpected closing tag </${name}> with no open element`);
      }
      if (open !== name) {
        throw new XmlSyntaxError(`Mismatched closing tag: expected </${open}>, got </${name}>`);
      }
      this.h.onCloseTag(name);
      if (this.stack.length === 0) this.rootClosed = true;
      return gt + 1;
    }

    if (c1 === BANG) {
      // Longest marker we must disambiguate is "<![CDATA[" (9 chars).
      if (
        n - lt < 9 &&
        ('<![CDATA['.startsWith(s.slice(lt, n)) || '<!--'.startsWith(s.slice(lt, n)))
      ) {
        return -1;
      }
      if (s.startsWith('<!--', lt)) {
        const end = s.indexOf('-->', lt + 4);
        if (end === -1) return -1;
        return end + 3;
      }
      if (s.startsWith('<![CDATA[', lt)) {
        const end = s.indexOf(']]>', lt + 9);
        if (end === -1) return -1;
        if (end > lt + 9) this.h.onText(s.slice(lt + 9, end));
        return end + 3;
      }
      if (s.startsWith('<!DOCTYPE', lt) || s.startsWith('<!doctype', lt)) {
        throw new XmlSyntaxError('DOCTYPE is not supported (OOXML documents never declare one)');
      }
      throw new XmlSyntaxError(`Unexpected markup "${preview(s.slice(lt, lt + 12))}"`);
    }

    if (c1 === QUESTION) {
      const end = s.indexOf('?>', lt + 2);
      if (end === -1) return -1;
      return end + 2;
    }

    // Open tag. Find its real '>' (quotes may legally contain '>').
    let i = lt + 1;
    let quote = 0;
    while (i < n) {
      const c = s.charCodeAt(i);
      if (quote !== 0) {
        if (c === quote) quote = 0;
      } else if (c === QUOT || c === APOS) {
        quote = c;
      } else if (c === GT) {
        break;
      }
      i++;
    }
    if (i >= n) return -1;
    const gt = i;
    const selfClosing = s.charCodeAt(gt - 1) === SLASH;
    const inner = selfClosing ? gt - 1 : gt;

    let ne = lt + 1;
    while (ne < inner && !isWs(s.charCodeAt(ne))) ne++;
    const name = s.slice(lt + 1, ne);
    if (name === '') {
      throw new XmlSyntaxError(`Empty tag name near "${preview(s.slice(lt, lt + 12))}"`);
    }
    if (this.rootClosed) {
      throw new XmlSyntaxError(`Unexpected element <${name}> after the root element was closed`);
    }

    const attrs: Record<string, string> = {};
    let j = ne;
    while (j < inner) {
      while (j < inner && isWs(s.charCodeAt(j))) j++;
      if (j >= inner) break;
      const as = j;
      while (j < inner && s.charCodeAt(j) !== EQ && !isWs(s.charCodeAt(j))) j++;
      const aname = s.slice(as, j);
      while (j < inner && isWs(s.charCodeAt(j))) j++;
      if (j >= inner || s.charCodeAt(j) !== EQ) {
        throw new XmlSyntaxError(`Attribute "${aname}" of <${name}> is missing its value`);
      }
      j++;
      while (j < inner && isWs(s.charCodeAt(j))) j++;
      const q = s.charCodeAt(j);
      if (q !== QUOT && q !== APOS) {
        throw new XmlSyntaxError(`Attribute "${aname}" of <${name}> must be quoted`);
      }
      j++;
      const qe = s.indexOf(q === QUOT ? '"' : "'", j);
      attrs[aname] = decodeAttr(s.slice(j, qe));
      j = qe + 1;
    }

    this.h.onOpenTag(name, attrs);
    if (selfClosing) {
      this.h.onCloseTag(name);
      if (this.stack.length === 0) this.rootClosed = true;
    } else {
      this.stack.push(name);
    }
    return gt + 1;
  }

  private emitText(s: string, start: number, end: number): void {
    this.h.onText(decodeText(s.slice(start, end)));
  }

  /**
   * Text that reaches the end of the buffer may be split mid-entity or
   * mid-CRLF; hold the ambiguous suffix for the next chunk.
   */
  private emitSplittableText(s: string, start: number, end: number): void {
    let safeEnd = end;
    const amp = s.lastIndexOf('&', end - 1);
    if (amp >= start && s.indexOf(';', amp) === -1) safeEnd = amp;
    if (safeEnd > start && s.charCodeAt(safeEnd - 1) === 13) safeEnd--; // '\r'
    if (safeEnd > start) this.emitText(s, start, safeEnd);
    if (safeEnd < end) this.tail = s.slice(safeEnd, end);
  }
}

// ---------------------------------------------------------------------------
// Character data decoding
// ---------------------------------------------------------------------------

function decodeText(s: string): string {
  // XML line-ending normalization: CRLF and lone CR become LF.
  const normalized = s.indexOf('\r') === -1 ? s : s.replace(/\r\n?/g, '\n');
  return normalized.indexOf('&') === -1 ? normalized : decodeEntities(normalized);
}

function decodeAttr(s: string): string {
  // Attribute-value normalization: literal whitespace becomes a space.
  let normalized = s;
  if (/[\t\n\r]/.test(s)) normalized = s.replace(/\r\n|[\t\n\r]/g, ' ');
  return normalized.indexOf('&') === -1 ? normalized : decodeEntities(normalized);
}

function decodeEntities(s: string): string {
  let amp = s.indexOf('&');
  let out = '';
  let pos = 0;
  while (amp !== -1) {
    out += s.slice(pos, amp);
    const semi = s.indexOf(';', amp + 1);
    if (semi === -1 || semi - amp > 12) {
      throw new XmlSyntaxError(`Invalid entity near "${preview(s.slice(amp, amp + 12))}"`);
    }
    out += entityValue(s.slice(amp + 1, semi));
    pos = semi + 1;
    amp = s.indexOf('&', pos);
  }
  return out + s.slice(pos);
}

function entityValue(name: string): string {
  switch (name) {
    case 'amp':
      return '&';
    case 'lt':
      return '<';
    case 'gt':
      return '>';
    case 'quot':
      return '"';
    case 'apos':
      return "'";
  }
  if (name.charCodeAt(0) === 35 /* # */) {
    const hex = name.charCodeAt(1) === 120 || name.charCodeAt(1) === 88; // x/X
    const code = parseInt(name.slice(hex ? 2 : 1), hex ? 16 : 10);
    if (!Number.isInteger(code) || code < 0 || code > 0x10ffff) {
      throw new XmlSyntaxError(`Invalid character reference "&${name};"`);
    }
    return String.fromCodePoint(code);
  }
  throw new XmlSyntaxError(`Unknown entity "&${name};" (XML defines amp, lt, gt, quot, apos)`);
}

function preview(s: string): string {
  return s.length > 24 ? `${s.slice(0, 24)}…` : s;
}
