import { children, find, findChild, findAll, intAttr } from '../renderer/svg-utils.js';

// A paragraph's line layout. OWPML stores it as a cache: <hp:linesegarray> holds one <hp:lineseg> per line and
// `textpos` is the character offset that line starts at. Readers slice the paragraph's text by those offsets —
// this library's own SVG renderer does (svg-table.ts, svg-text.ts), and so does 한글.
//
// That makes the cache load-bearing after an edit. Change a run's text and leave the cache, and every line of
// the paragraph is drawn at the first line's position: the text looks squeezed onto one line. Write a single
// lineseg instead and the renderer falls back to guessing the wrap from an estimated glyph width, which is
// wrong without the real font metrics.
//
// So the lines are measured. A host that has a browser lays the edited HTML out with the real fonts and hands
// the result back; MEASURE_SCRIPT below is the measuring pass, kept here beside the writer so the character
// counting on both sides cannot drift apart.

/** One measured line. Lengths are CSS pixels; `start` is a character offset into the block's text. */
export interface HwpxLine {
  start: number;
  /** Relative to the content box of the line's page or table cell, which is what OWPML positions against. */
  top: number;
  left: number;
  width: number;
  height: number;
  /** From the line's top to the text baseline. */
  baseline: number;
  /** The tallest glyph box on the line, which is not the line box when the line height differs from it. */
  textHeight: number;
}

/** A block of text as a browser laid it out. */
export interface HwpxBlockLines {
  text: string;
  /** The width of the block's page or cell content box, which a line's own width is measured inside. */
  width: number;
  lines: HwpxLine[];
}

/** A measured document: its text blocks in document order, and how tall the whole laid-out document came out. */
export interface HwpxMeasurement {
  blocks: HwpxBlockLines[];
  contentHeight: number;
}

/** A CSS pixel is 1/96 inch and a HWPUNIT is 1/7200, so a pixel is exactly 75 of them. */
export const HWPUNIT_PER_PX = 75;
const hu = (px: number) => Math.round(px * HWPUNIT_PER_PX);

/** Drop a paragraph's line layout, leaving the reader to lay the paragraph out itself. */
export function dropLineLayout(para: Element): void {
  for (const node of children(para, 'linesegarray')) para.removeChild(node);
}

/**
 * Drop every line layout in these sections.
 *
 * Found by walking the sections, not the document's blocks: the paragraph that holds a table is read as that
 * table, and the paragraphs inside a text box are not rendered to HTML at all, yet both carry a cache. One left
 * behind draws its paragraph on the positions its text had before the edit, which is the failure that looks
 * like lost data, so all of them go.
 */
export function dropAllLineLayout(sections: Document[]): void {
  for (const section of sections) {
    const root = section.documentElement;
    if (root) for (const para of findAll(root, 'p')) dropLineLayout(para);
  }
}

/**
 * Write a paragraph's line layout from a measured block.
 *
 * `textpos` is written on every lineseg without exception: a lineseg without it crashes 한글.
 */
export function writeLineLayout(para: Element, block: HwpxBlockLines): void {
  const doc = para.ownerDocument;
  if (!doc) return;
  dropLineLayout(para);
  const array = doc.createElementNS(HP_NS, 'hp:linesegarray');
  for (const line of block.lines) {
    const seg = doc.createElementNS(HP_NS, 'hp:lineseg');
    seg.setAttribute('textpos', String(Math.max(0, Math.round(line.start))));
    seg.setAttribute('vertpos', String(hu(line.top)));
    seg.setAttribute('vertsize', String(hu(line.height)));
    seg.setAttribute('textheight', String(hu(line.textHeight)));
    seg.setAttribute('baseline', String(hu(line.baseline)));
    seg.setAttribute('spacing', String(Math.max(0, hu(line.height - line.textHeight))));
    seg.setAttribute('horzpos', String(hu(line.left)));
    seg.setAttribute('horzsize', String(hu(line.width || block.width)));
    seg.setAttribute('flags', '393216');
    array.appendChild(seg);
  }
  para.appendChild(array);
}

export const HP_NS = 'http://www.hancom.co.kr/hwpml/2011/paragraph';

/**
 * The height of one page's content area in HWPUNIT, from a section's own page setup, or 0 when it states none.
 *
 * A line's position is counted from the top of its own page, so a measurement taken as one continuous flow is
 * only right while the document is one page long. Past that the caller writes no layout at all.
 */
export function pageContentHeight(section: Document): number {
  const root = section.documentElement;
  const pr = root ? find(root, 'pagePr') : null;
  if (!pr) return 0;
  const margin = findChild(pr, 'margin');
  const used = ['top', 'bottom', 'header', 'footer'].reduce((n, side) => n + (margin ? intAttr(margin, side, 0) : 0), 0);
  return Math.max(0, intAttr(pr, 'height', 0) - used);
}

/**
 * The measuring pass, for a host to run in a browser over the edited HTML. It returns an HwpxMeasurement.
 *
 * It walks each block's characters in order, asks the browser for each one's rectangle, and starts a new line
 * where a rectangle stops overlapping the line being built. Overlap decides, not the top edge: a smaller run on
 * the same line — a form's trailing spaces at 1pt — sits lower than the text beside it and would otherwise read
 * as a line of its own.
 *
 * The characters counted are the characters OWPML holds, so the offsets mean the same thing on both sides: the
 * zero-width space the HTML renderer puts in an empty paragraph to keep its height is left out, a <br> counts as
 * one newline, a no-break space counts as a space, and the bullet the renderer wrote from the paragraph shape is
 * not the paragraph's text.
 */
export const MEASURE_SCRIPT = String.raw`(() => {
const BLOCK = new Set(['P','H1','H2','H3','H4','H5','H6','LI','DT','DD','FIGCAPTION','PRE','BLOCKQUOTE']);
const SKIP = new Set(['COLGROUP','COL','STYLE','SCRIPT','LINK','META','TITLE','HEAD']);
const originOf = (el) => {
  for (let p = el.parentElement; p; p = p.parentElement) if (p.tagName === 'TD' || p.tagName === 'TH' || p.tagName === 'CAPTION' || p.tagName === 'ARTICLE' || p.tagName === 'BODY') return p;
  return document.body;
};
const contentBox = (el) => {
  const r = el.getBoundingClientRect(), s = getComputedStyle(el);
  const n = (v) => parseFloat(v || '0') || 0;
  return { top: r.top + n(s.borderTopWidth) + n(s.paddingTop), left: r.left + n(s.borderLeftWidth) + n(s.paddingLeft),
           width: r.width - n(s.paddingLeft) - n(s.paddingRight) - n(s.borderLeftWidth) - n(s.borderRightWidth) };
};
const charsOf = (block) => {
  const items = [];
  const visit = (n) => {
    if (n.nodeType === 3) { const s = n.nodeValue || ''; for (let i = 0; i < s.length; i++) { if (s[i] === '​') continue; items.push({ node: n, index: i, ch: s[i] === ' ' ? ' ' : s[i] }); } return; }
    if (n.nodeType !== 1) return;
    if (n.tagName === 'BR') { items.push({ node: n, index: -1, ch: '\n' }); return; }
    if (SKIP.has(n.tagName)) return;
    if ((n.getAttribute('class') || '').split(/\s+/).indexOf('hwp-bullet') >= 0) return;
    for (let c = n.firstChild; c; c = c.nextSibling) visit(c);
  };
  for (let c = block.firstChild; c; c = c.nextSibling) visit(c);
  return items;
};
const range = document.createRange();
const out = [];
const page = document.querySelector('article') || document.body;
const pageStyle = getComputedStyle(page);
const contentHeight = page.scrollHeight - (parseFloat(pageStyle.paddingTop || '0') || 0) - (parseFloat(pageStyle.paddingBottom || '0') || 0);
for (const block of Array.from(document.querySelectorAll('*'))) {
  if (!BLOCK.has(block.tagName)) continue;
  const origin = contentBox(originOf(block));
  const items = charsOf(block);
  const lines = [];
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    let rect;
    if (it.index < 0) rect = it.node.getBoundingClientRect();
    else { range.setStart(it.node, it.index); range.setEnd(it.node, it.index + 1); rect = range.getBoundingClientRect(); }
    if (!rect.height) continue;
    const current = lines.length ? lines[lines.length - 1] : null;
    if (current && rect.top < current.bottom - 0.5 && rect.bottom > current.top + 0.5) {
      current.top = Math.min(current.top, rect.top);
      current.bottom = Math.max(current.bottom, rect.bottom);
      current.left = Math.min(current.left, rect.left);
      current.right = Math.max(current.right, rect.right);
    } else lines.push({ start: i, top: rect.top, bottom: rect.bottom, left: rect.left, right: rect.right });
  }
  // An empty paragraph still takes a line: the renderer gives it the height of its own character shape.
  const box = block.getBoundingClientRect();
  const fontPx = parseFloat(getComputedStyle(block).fontSize || '0') || 0;
  if (!lines.length) lines.push({ start: 0, top: box.top, bottom: box.top + (box.height || fontPx), left: box.left, right: box.left });
  out.push({
    text: items.map((it) => it.ch).join(''),
    width: origin.width,
    lines: lines.map((l) => ({
      start: l.start, top: l.top - origin.top, left: l.left - origin.left,
      width: Math.max(0, l.right - l.left), height: Math.max(0, l.bottom - l.top),
      // A browser hands out no baseline for a line box; the glyph box less the font's descent is the usable
      // approximation, and OWPML uses it only to place the text inside its own line.
      baseline: Math.max(0, (l.bottom - l.top) * 0.8), textHeight: Math.max(0, l.bottom - l.top)
    }))
  });
}
return { blocks: out, contentHeight: Math.max(contentHeight, 0) };
})()`;
