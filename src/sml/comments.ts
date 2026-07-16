/**
 * Cell notes (classic comments): the comments part plus the legacy VML
 * drawing part that Excel still requires to render them.
 */

import { parseXml } from '../xml/parse.js';
import {
  attr,
  child,
  element,
  fromXml,
  Int,
  Str,
  seq,
  text,
  textChild,
  wrappedSeq,
} from '../xml/schema.js';
import { escapeText, XML_DECLARATION } from '../xml/write.js';
import { SPREADSHEET_NS } from './sharedStrings.js';

const commentTextSchema = element('text', {
  t: textChild('t', Str).optional(),
  runs: seq(element('r', { t: textChild('t', Str) })),
});

const commentSchema = element('comment', {
  ref: attr(Str),
  authorId: attr(Int).default(0),
  text: child(commentTextSchema),
});

export const commentsSchema = element(
  'comments',
  {
    authors: wrappedSeq('authors', element('author', { name: text(Str) })),
    commentList: wrappedSeq('commentList', commentSchema),
  },
  { xmlns: SPREADSHEET_NS },
);

export interface CellNote {
  ref: string;
  text: string;
}

export function parseComments(xml: Uint8Array | string): CellNote[] {
  const parsed = fromXml(commentsSchema, parseXml(xml));
  return parsed.commentList.map((c) => ({
    ref: c.ref,
    text: c.text.t ?? c.text.runs.map((r) => r.t).join(''),
  }));
}

/** Comments part with a single anonymous author and Tahoma 9 runs. */
export function writeComments(notes: readonly CellNote[]): string {
  let out =
    `${XML_DECLARATION}<comments xmlns="${SPREADSHEET_NS}">` +
    '<authors><author></author></authors><commentList>';
  for (const note of notes) {
    const preserve = /^\s|\s$/.test(note.text) ? ' xml:space="preserve"' : '';
    out +=
      `<comment ref="${note.ref}" authorId="0"><text><r>` +
      '<rPr><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><charset val="1"/></rPr>' +
      `<t${preserve}>${escapeText(note.text)}</t>` +
      '</r></text></comment>';
  }
  return `${out}</commentList></comments>`;
}

/**
 * Legacy VML drawing with one hidden note shape per cell. Anchors are
 * approximate (the note box appears near its cell when hovered).
 */
export function writeVmlForNotes(cells: readonly { row: number; col: number }[]): string {
  let shapes = '';
  cells.forEach(({ row, col }, i) => {
    const r0 = row - 1;
    const c0 = col - 1;
    const anchor = `${c0 + 1}, 15, ${Math.max(0, r0 - 1)}, 10, ${c0 + 3}, 15, ${r0 + 3}, 4`;
    shapes +=
      `<v:shape id="_x0000_s${1025 + i}" type="#_x0000_t202" ` +
      'style="position:absolute;margin-left:59.25pt;margin-top:1.5pt;width:108pt;height:59.25pt;z-index:1;visibility:hidden" ' +
      'fillcolor="#ffffe1" o:insetmode="auto">' +
      '<v:fill color2="#ffffe1"/><v:shadow color="black" obscured="t"/><v:path o:connecttype="none"/>' +
      '<v:textbox style="mso-direction-alt:auto"/>' +
      '<x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/>' +
      `<x:Anchor>${anchor}</x:Anchor>` +
      '<x:AutoFill>False</x:AutoFill>' +
      `<x:Row>${r0}</x:Row><x:Column>${c0}</x:Column>` +
      '</x:ClientData></v:shape>';
  });
  return (
    '<xml xmlns:v="urn:schemas-microsoft-com:vml" ' +
    'xmlns:o="urn:schemas-microsoft-com:office:office" ' +
    'xmlns:x="urn:schemas-microsoft-com:office:excel">' +
    '<o:shapelayout v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout>' +
    '<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">' +
    '<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>' +
    shapes +
    '</xml>'
  );
}
