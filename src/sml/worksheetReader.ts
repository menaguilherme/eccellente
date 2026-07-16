/**
 * Dedicated SAX reader for worksheet parts.
 *
 * This is the hot path: a large sheet has millions of <c> elements, so we
 * deliberately bypass the schema engine and its intermediate XmlElement tree
 * (see docs/performance.md). Cold sections are captured as small subtrees
 * and decoded by schemas elsewhere.
 *
 * The parser core is incremental (write() accepts chunks), which powers both
 * the whole-part reader and the streaming row iterator.
 */

import { type CellData, CellError, type RowProps, type RowsMap } from '../api/values.js';
import { serialToDate } from '../utils/datetime.js';
import { columnIndex } from '../utils/ref.js';
import { SaxParser } from '../xml/sax.js';
import type { XmlElement } from '../xml/types.js';

const decoder = new TextDecoder();

export interface ReadWorksheetOpts {
  sharedStrings: string[];
  /** cellXfs indices whose number format renders as a date/time. */
  dateStyles?: Set<number>;
  epoch1904?: boolean;
}

/** One row emitted in streaming mode. */
export interface StreamedRow {
  number: number;
  cells: Map<number, CellData>;
  props?: RowProps;
}

export interface WorksheetParse {
  rows: RowsMap;
  rowProps: Map<number, RowProps>;
  /**
   * Cold sections captured as trees, keyed by tag. Arrays because some
   * sections (conditionalFormatting) legally repeat.
   */
  sections: Map<string, XmlElement[]>;
}

/** Top-level worksheet sections captured for the model (all small). */
const CAPTURED_SECTIONS = new Set([
  'sheetPr',
  'sheetViews',
  'cols',
  'sheetProtection',
  'autoFilter',
  'mergeCells',
  'conditionalFormatting',
  'dataValidations',
  'hyperlinks',
  'printOptions',
  'pageMargins',
  'pageSetup',
  'headerFooter',
]);

enum Where {
  Outside,
  InValue, // <v>
  InFormula, // <f>
  InInlineText, // <t> inside <is>
}

export class WorksheetSaxParser {
  readonly rows: RowsMap = new Map();
  readonly rowProps = new Map<number, RowProps>();
  readonly sections = new Map<string, XmlElement[]>();

  private readonly parser: SaxParser;
  private readonly opts: ReadWorksheetOpts;
  private readonly onRow: ((row: StreamedRow) => void) | undefined;
  private readonly captureSections: boolean;

  private depth = 0;
  private readonly captureStack: XmlElement[] = [];
  private inSheetData = false;
  private inIs = false;
  private where = Where.Outside;
  private rowNum = 0;
  private rowCells = new Map<number, CellData>();
  private currentRowProps: RowProps | undefined;
  private nextCol = 1;
  private cellRef: string | undefined;
  private cellType = 'n';
  private styleIndex: number | undefined;
  private vText = '';
  private fText = '';
  private isText = '';
  private hasV = false;
  private hasF = false;

  constructor(
    opts: ReadWorksheetOpts,
    mode?: { onRow?: (row: StreamedRow) => void; captureSections?: boolean },
  ) {
    this.opts = opts;
    this.onRow = mode?.onRow;
    this.captureSections = mode?.captureSections ?? true;

    this.parser = new SaxParser({
      onOpenTag: (name, attrs) => this.handleOpen(local(name), attrs),
      onCloseTag: (name) => this.handleClose(local(name)),
      onText: (t) => this.handleText(t),
    });
  }

  write(chunk: string): void {
    this.parser.write(chunk);
  }

  close(): void {
    this.parser.close();
  }

  private handleOpen(name: string, attrs: Record<string, string>): void {
    this.depth++;

    if (
      this.captureStack.length > 0 ||
      (this.captureSections && this.depth === 2 && CAPTURED_SECTIONS.has(name))
    ) {
      const el: XmlElement = { name, attrs, children: [], text: '' };
      const parent = this.captureStack[this.captureStack.length - 1];
      if (parent) parent.children.push(el);
      this.captureStack.push(el);
      return;
    }

    switch (name) {
      case 'sheetData':
        this.inSheetData = true;
        break;
      case 'row': {
        if (!this.inSheetData) break;
        this.rowNum = attrs.r !== undefined ? Number(attrs.r) : this.rowNum + 1;
        this.nextCol = 1;
        this.rowCells = new Map();
        const props: RowProps = {};
        if (attrs.ht !== undefined) props.height = Number(attrs.ht);
        if (attrs.hidden === '1' || attrs.hidden === 'true') props.hidden = true;
        this.currentRowProps = props.height !== undefined || props.hidden ? props : undefined;
        if (this.currentRowProps && !this.onRow) {
          this.rowProps.set(this.rowNum, this.currentRowProps);
        }
        break;
      }
      case 'c': {
        if (!this.inSheetData) break;
        this.cellRef = attrs.r;
        this.cellType = attrs.t ?? 'n';
        this.styleIndex = attrs.s !== undefined ? Number(attrs.s) : undefined;
        this.vText = '';
        this.fText = '';
        this.isText = '';
        this.hasV = false;
        this.hasF = false;
        break;
      }
      case 'v':
        this.where = Where.InValue;
        this.hasV = true;
        break;
      case 'f':
        this.where = Where.InFormula;
        this.hasF = true;
        break;
      case 'is':
        this.inIs = true;
        break;
      case 't':
        if (this.inIs) this.where = Where.InInlineText;
        break;
    }
  }

  private handleText(text: string): void {
    const captured = this.captureStack[this.captureStack.length - 1];
    if (captured) {
      captured.text += text;
      return;
    }
    switch (this.where) {
      case Where.InValue:
        this.vText += text;
        break;
      case Where.InFormula:
        this.fText += text;
        break;
      case Where.InInlineText:
        this.isText += text;
        break;
    }
  }

  private handleClose(name: string): void {
    this.depth--;

    if (this.captureStack.length > 0) {
      const el = this.captureStack.pop()!;
      if (this.captureStack.length === 0) {
        let list = this.sections.get(el.name);
        if (!list) {
          list = [];
          this.sections.set(el.name, list);
        }
        list.push(el);
      }
      return;
    }

    switch (name) {
      case 'sheetData':
        this.inSheetData = false;
        break;
      case 'v':
      case 'f':
        this.where = Where.Outside;
        break;
      case 't':
        if (this.inIs) this.where = Where.Outside;
        break;
      case 'is':
        this.inIs = false;
        break;
      case 'c': {
        if (!this.inSheetData) break;
        const col =
          this.cellRef !== undefined ? columnIndex(stripDigits(this.cellRef)) : this.nextCol;
        this.nextCol = col + 1;
        const data = this.decodeCell();
        if (data) this.rowCells.set(col, data);
        this.cellRef = undefined;
        break;
      }
      case 'row': {
        if (!this.inSheetData) break;
        if (this.onRow) {
          const row: StreamedRow = { number: this.rowNum, cells: this.rowCells };
          if (this.currentRowProps) row.props = this.currentRowProps;
          this.onRow(row);
        } else if (this.rowCells.size > 0) {
          this.rows.set(this.rowNum, this.rowCells);
        }
        break;
      }
    }
  }

  private decodeCell(): CellData | undefined {
    const { opts, cellType: type, vText, hasV, fText, hasF, isText, styleIndex } = this;
    let value: CellData['value'] = null;

    if (type === 'inlineStr') {
      value = isText;
    } else if (hasV) {
      switch (type) {
        case 's': {
          const idx = Number(vText);
          const resolved = opts.sharedStrings[idx];
          if (resolved === undefined) {
            throw new Error(
              `Cell references shared string ${vText}, but the table has ${opts.sharedStrings.length} entries`,
            );
          }
          value = resolved;
          break;
        }
        case 'str':
          value = vText;
          break;
        case 'b':
          value = vText === '1' || vText === 'true';
          break;
        case 'e':
          value = new CellError(vText);
          break;
        case 'd':
          value = new Date(vText);
          break;
        default: {
          // 'n' or unknown: numeric — a Date when the style says so
          if (vText === '') break;
          const n = Number(vText);
          value =
            styleIndex !== undefined && opts.dateStyles?.has(styleIndex)
              ? serialToDate(n, opts.epoch1904 ?? false)
              : n;
        }
      }
    }

    if (value === null && !hasF && styleIndex === undefined) return undefined;

    const data: CellData = { value };
    if (hasF) data.formula = fText;
    if (styleIndex !== undefined) data.styleIndex = styleIndex;
    return data;
  }
}

export function readWorksheetXml(
  xml: Uint8Array | string,
  opts: ReadWorksheetOpts,
): WorksheetParse {
  const source = typeof xml === 'string' ? xml : decoder.decode(xml);
  const parser = new WorksheetSaxParser(opts);
  parser.write(source);
  parser.close();
  return { rows: parser.rows, rowProps: parser.rowProps, sections: parser.sections };
}

/**
 * Iterate a worksheet's rows from decompressed XML chunks, holding only the
 * current chunk's rows in memory.
 */
export async function* iterateWorksheetRows(
  chunks: AsyncIterable<Uint8Array>,
  opts: ReadWorksheetOpts,
): AsyncGenerator<StreamedRow> {
  const queue: StreamedRow[] = [];
  const parser = new WorksheetSaxParser(opts, {
    onRow: (row) => queue.push(row),
    captureSections: false,
  });
  const chunkDecoder = new TextDecoder();
  for await (const chunk of chunks) {
    parser.write(chunkDecoder.decode(chunk, { stream: true }));
    if (queue.length > 0) {
      yield* queue;
      queue.length = 0;
    }
  }
  const rest = chunkDecoder.decode();
  if (rest !== '') parser.write(rest);
  parser.close();
  yield* queue;
}

function stripDigits(ref: string): string {
  let end = 0;
  while (end < ref.length && (ref.charCodeAt(end) < 48 || ref.charCodeAt(end) > 57)) end++;
  return ref.slice(0, end);
}

function local(name: string): string {
  const colon = name.indexOf(':');
  return colon === -1 ? name : name.slice(colon + 1);
}
