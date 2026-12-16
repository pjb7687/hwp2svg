import { attr, children, findChild, localName } from '../renderer/svg-utils.js';
import type { Block, TableBlock } from './html-apply.js';

// Tables that have to break across pages.
//
// A table laid out as a character (hp:pos treatAsChar="1") is part of its paragraph's line, and 한글 never
// breaks a line across pages: whatever the table's pageBreak says, a treat-as-char table that no longer fits the
// rest of its page moves whole to the next one, and one taller than a page runs off it. Forms are full of them,
// because a table typed into a paragraph is one. An edit that makes such a table longer — rows added, cells
// filled — therefore turns a two-page document into four in 한글, while the HTML it was reviewed in breaks the
// table between rows and stays at two.
//
// So a table the edit made too long for where it starts is released from the line the way one does it in 한글
// (표 속성 → 글자처럼 취급 off): placed in the flow at its paragraph, taking its own space (자리 차지), and allowed
// to break between rows. Every other table is left exactly as the form had it, since the form's own look is
// worth more than a rule applied for its own sake, and a table set never to break (pageBreak NONE) keeps that:
// the HTML does not break it either.

/** A box in the document's flow, in CSS pixels from the top of the content of the first page. */
interface Box {
  top: number;
  bottom: number;
}

function boxOf(block: Block): Box | null {
  if (block.kind === 'table') return block.box ? { top: block.box.top, bottom: block.box.top + block.box.height } : null;
  const lines = block.measured?.lines ?? [];
  if (!lines.length) return null;
  return { top: Math.min(...lines.map((l) => l.top)), bottom: Math.max(...lines.map((l) => l.top + l.height)) };
}

/**
 * The tables of the flow that do not fit what is left of the page they start on, paginating the measured flow
 * the way print does: a page holds `pageHeight` pixels of content, a forced break starts a new one, and a block
 * that runs past the end of a page carries on at the top of the next. `slack` absorbs the rounding of a table
 * that fits exactly.
 */
export function tablesPastThePage(blocks: Block[], pageHeight: number, slack = 1): Set<TableBlock> {
  const out = new Set<TableBlock>();
  if (!(pageHeight > 0)) return out;
  let pageTop = 0;
  for (const block of blocks) {
    const box = boxOf(block);
    if (!box) continue;
    if (block.breakBefore) pageTop = box.top;
    while (box.top >= pageTop + pageHeight) pageTop += pageHeight;
    if (block.kind === 'table' && box.bottom > pageTop + pageHeight + slack) out.add(block);
    while (box.bottom > pageTop + pageHeight + slack) pageTop += pageHeight;
  }
  return out;
}

/** Whether a paragraph holds this table and nothing else that shows: no text, no other object. */
function holdsOnly(para: Element, tbl: Element): boolean {
  for (const run of children(para, 'run'))
    for (const node of Array.from(run.children)) {
      if (node === tbl) continue;
      const name = localName(node);
      if (name === 't' && !(node.textContent ?? '').trim()) continue;
      if (name === 'ctrl' || name === 'secPr' || name === 'linesegarray') continue;
      return false;
    }
  return true;
}

/** Why a table that has to break across pages was left as it is, or null when it was released. */
export type Release = 'released' | 'never-breaks' | 'not-inline' | 'shares-paragraph';

/**
 * Release a treat-as-char table from its line, as 한글's own table properties do it: 글자처럼 취급 off, placed
 * at its paragraph (vertRelTo PARA, no offset) and moving with it, across the column (horzRelTo COLUMN) on the
 * side the paragraph's alignment put it, taking its own space (TOP_AND_BOTTOM) and breaking between rows
 * (pageBreak CELL).
 *
 * `align` is the paragraph's horizontal alignment (hh:align horizontal): a centred paragraph centred its table,
 * and the released table keeps that position through its own horzAlign.
 *
 * The paragraph's line layout cache goes with it: it held a line as tall as the table, which a reader would
 * otherwise reserve on top of the table it now places itself.
 */
export function releaseTable(tbl: Element, para: Element, align: string): Release {
  const pos = findChild(tbl, 'pos');
  if (!pos || attr(pos, 'treatAsChar') !== '1') return 'not-inline';
  if (attr(tbl, 'pageBreak', 'CELL').toUpperCase() === 'NONE') return 'never-breaks';
  // Text around it would end up below the table rather than beside it, which changes what the paragraph says.
  if (!holdsOnly(para, tbl)) return 'shares-paragraph';
  tbl.setAttribute('textWrap', 'TOP_AND_BOTTOM');
  tbl.setAttribute('pageBreak', 'CELL');
  pos.setAttribute('treatAsChar', '0');
  pos.setAttribute('flowWithText', '1');
  pos.setAttribute('allowOverlap', '0');
  pos.setAttribute('vertRelTo', 'PARA');
  pos.setAttribute('vertAlign', 'TOP');
  pos.setAttribute('vertOffset', '0');
  pos.setAttribute('horzRelTo', 'COLUMN');
  const side = align.toUpperCase();
  pos.setAttribute('horzAlign', side === 'CENTER' ? 'CENTER' : side === 'RIGHT' ? 'RIGHT' : 'LEFT');
  pos.setAttribute('horzOffset', '0');
  for (const cache of children(para, 'linesegarray')) para.removeChild(cache);
  return 'released';
}
