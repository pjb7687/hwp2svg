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
  /** How the browser styled the block: its characters run by run, and the paragraph itself. */
  style?: HwpxBlockStyle;
}

/** One character's look as the browser computed it. Lengths are CSS pixels. */
export interface HwpxLook {
  /** The first family of the computed font-family: the font the document asks for. */
  font: string;
  size: number;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  /** As computed: `rgb(r, g, b)` or `rgba(r, g, b, a)`. */
  color: string;
  /** letter-spacing; 0 for normal. */
  spacing: number;
  /** The used line height; 0 for normal. */
  lineHeight: number;
}

/** A run of characters that look the same: `start` up to `end` (exclusive) in the block's text. */
export interface HwpxRunLook extends HwpxLook {
  start: number;
  end: number;
}

/** A paragraph's own layout as computed. Lengths are CSS pixels. */
export interface HwpxParaLook {
  align: string;
  alignLast: string;
  /** The used line height; 0 for normal. */
  lineHeight: number;
  fontSize: number;
  indent: number;
  marginLeft: number;
  marginRight: number;
  paddingLeft: number;
  /** The paragraph's spacing above: its top margin and top padding together (the renderer writes it as padding). */
  marginTop: number;
  /** The paragraph's spacing below, margin and padding together. */
  marginBottom: number;
}

export interface HwpxBlockStyle {
  runs: HwpxRunLook[];
  para: HwpxParaLook;
}

/** A measured document: its text blocks in document order, and how tall the whole laid-out document came out. */
export interface HwpxMeasurement {
  blocks: HwpxBlockLines[];
  contentHeight: number;
  /** Every <img> of the document's root, in document order, at the size the browser drew it. */
  images?: Array<{ width: number; height: number }>;
  /**
   * Every table of the document's own flow (not one inside a cell), in document order: where it starts, from the
   * top of the page's content box as one continuous flow, and how tall it is. Lengths are CSS pixels.
   */
  tables?: Array<{ top: number; height: number }>;
}

// How the edited HTML is read into blocks. html-apply.ts walks the HTML with these and MEASURE_SCRIPT walks the
// laid-out page with the same ones, so the n-th measured block is the n-th paragraph the writer reads.
/** Elements that are a paragraph of their own. */
export const BLOCK_TAGS = ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'dt', 'dd', 'figcaption', 'pre', 'blockquote'];
/** Wrappers that are walked through: their blocks are the document's, and only one holding text alone is a paragraph. */
export const TRANSPARENT_TAGS = ['div', 'section', 'article', 'main', 'figure', 'ul', 'ol', 'dl', 'header', 'footer', 'span', 'a', 'nav', 'aside'];
/** Never read. */
export const SKIPPED_TAGS = ['colgroup', 'col', 'style', 'script', 'link', 'meta', 'title', 'head'];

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
 * 한글's own metrics for a line of characters `sizeHu` tall (the largest on the line, HWPUNIT) at a line spacing
 * `ratio` (1.6 for 160%), as 한글 itself stores them (measured on the line layouts of real 한글 files): the text
 * height and the line height are the character size, the baseline 85% of it, and the spacing below the line the
 * character size times the ratio's excess, so one line follows the next by size + spacing.
 */
export function hangulLineMetrics(sizeHu: number, ratio: number): { vertsize: number; textheight: number; baseline: number; spacing: number } {
  const size = Math.max(0, Math.round(sizeHu));
  return { vertsize: size, textheight: size, baseline: Math.round(size * 0.85), spacing: Math.max(0, Math.round(size * (ratio - 1))) };
}

/**
 * Write a paragraph's line layout from a measured block.
 *
 * Where each line starts (textpos) and its horizontal extent come from the browser. Its vertical metrics are
 * 한글's own (hangulLineMetrics): a browser's glyph box is taller than the character size and it has no spacing
 * below the line, so lines written from it left every paragraph a little short of what 한글 makes of it. The
 * first line sits at the top of its measured line box and each next one size + spacing below the one before; a
 * line the browser placed higher than the last (the paragraph went on to a new page) keeps its measured place.
 * A line much taller than its characters holds an object (a table or picture treated as a character) and keeps
 * the measured height.
 *
 * `textpos` is written on every lineseg without exception: a lineseg without it crashes 한글.
 */
export function writeLineLayout(para: Element, block: HwpxBlockLines): void {
  const doc = para.ownerDocument;
  if (!doc) return;
  dropLineLayout(para);
  const array = doc.createElementNS(HP_NS, 'hp:linesegarray');
  const runs = block.style?.runs ?? [];
  const paraLook = block.style?.para;
  let previous: { top: number; vertpos: number; next: number } | null = null;
  block.lines.forEach((line, i) => {
    const end = i + 1 < block.lines.length ? block.lines[i + 1].start : block.text.length;
    const on = runs.filter((r) => r.start < Math.max(end, line.start + 1) && r.end > line.start && r.size > 0);
    const big = on.reduce<HwpxRunLook | null>((a, r) => (!a || r.size > a.size ? r : a), null);
    const sizePx = big?.size ?? (paraLook?.fontSize || line.textHeight);
    const ratio = big && big.lineHeight > 0 ? big.lineHeight / big.size : paraLook && paraLook.lineHeight > 0 && paraLook.fontSize > 0 ? paraLook.lineHeight / paraLook.fontSize : 1.6;
    const metrics = hangulLineMetrics(sizePx * HWPUNIT_PER_PX, ratio);
    // A line far taller than its characters holds an object treated as a character: its own height stands.
    if (hu(line.height) > metrics.vertsize * 1.6) {
      metrics.vertsize = metrics.textheight = hu(line.height);
      metrics.baseline = Math.round(metrics.vertsize * 0.85);
    }
    // The measured top is the glyph box's; the line box starts half the leading above it.
    const lineBoxTop = hu(line.top) - Math.max(0, Math.round((sizePx * ratio * HWPUNIT_PER_PX - hu(line.height)) / 2));
    const vertpos = previous && line.top >= previous.top ? previous.next : Math.max(0, lineBoxTop);
    previous = { top: line.top, vertpos, next: vertpos + metrics.vertsize + metrics.spacing };
    const seg = doc.createElementNS(HP_NS, 'hp:lineseg');
    seg.setAttribute('textpos', String(Math.max(0, Math.round(line.start))));
    seg.setAttribute('vertpos', String(vertpos));
    seg.setAttribute('vertsize', String(metrics.vertsize));
    seg.setAttribute('textheight', String(metrics.textheight));
    seg.setAttribute('baseline', String(metrics.baseline));
    seg.setAttribute('spacing', String(metrics.spacing));
    seg.setAttribute('horzpos', String(hu(line.left)));
    seg.setAttribute('horzsize', String(hu(line.width || block.width)));
    seg.setAttribute('flags', '393216');
    array.appendChild(seg);
  });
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
 * It walks the document the way html-apply.ts reads it — the same block, wrapper and skipped elements, a table's
 * caption before its rows — so the blocks come out in the order the writer reads its paragraphs. For each one it
 * asks the browser for each character's rectangle, and starts a new line where a rectangle stops overlapping the
 * line being built. Overlap decides, not the top edge: a smaller run on the same line — a form's trailing spaces
 * at 1pt — sits lower than the text beside it and would otherwise read as a line of its own.
 *
 * It also records how the browser styled each block, run by run, from the computed style: that is what the
 * owner saw, whether the edit wrote it inline, through a class, or by wrapping the text in <strong>.
 *
 * The characters counted are the characters OWPML holds, so the offsets mean the same thing on both sides: the
 * zero-width space the HTML renderer puts in an empty paragraph to keep its height is left out, a <br> counts as
 * one newline, a no-break space counts as a space, and the bullet the renderer wrote from the paragraph shape is
 * not the paragraph's text.
 */
export const MEASURE_SCRIPT = String.raw`(() => {
const up = (list) => new Set(list.map((t) => t.toUpperCase()));
const BLOCK = up(${JSON.stringify(BLOCK_TAGS)});
const TRANSPARENT = up(${JSON.stringify(TRANSPARENT_TAGS)});
const SKIP = up(${JSON.stringify(SKIPPED_TAGS)});
const originOf = (el) => {
  for (let p = el.parentElement; p; p = p.parentElement) if (p.tagName === 'TD' || p.tagName === 'TH' || p.tagName === 'CAPTION' || p.tagName === 'ARTICLE' || p.tagName === 'BODY') return p;
  return document.body;
};
const num = (v) => parseFloat(v || '0') || 0;
const contentBox = (el) => {
  const r = el.getBoundingClientRect(), s = getComputedStyle(el);
  return { top: r.top + num(s.borderTopWidth) + num(s.paddingTop), left: r.left + num(s.borderLeftWidth) + num(s.paddingLeft),
           width: r.width - num(s.paddingLeft) - num(s.paddingRight) - num(s.borderLeftWidth) - num(s.borderRightWidth) };
};
const isBullet = (n) => (n.getAttribute('class') || '').split(/\s+/).indexOf('hwp-bullet') >= 0;
const charsOf = (block) => {
  const items = [];
  const visit = (n) => {
    if (n.nodeType === 3) { const s = n.nodeValue || ''; for (let i = 0; i < s.length; i++) { if (s[i] === '\u200b' || (s[i] >= '\ufe00' && s[i] <= '\ufe0f')) continue; if (s[i] === '\udb40' && s[i + 1] >= '\udd00' && s[i + 1] <= '\uddef') { i++; continue; } items.push({ node: n, index: i, ch: s[i] === '\u00a0' ? ' ' : s[i] }); } return; }
    if (n.nodeType !== 1) return;
    if (n.tagName === 'BR') { items.push({ node: n, index: -1, ch: '\n' }); return; }
    if (SKIP.has(n.tagName)) return;
    if (isBullet(n)) return;
    for (let c = n.firstChild; c; c = c.nextSibling) visit(c);
  };
  for (let c = block.firstChild; c; c = c.nextSibling) visit(c);
  return items;
};
const looks = new Map();
const lookOf = (el) => {
  let look = looks.get(el);
  if (look) return look;
  const s = getComputedStyle(el);
  let underline = false, strike = false;
  for (let p = el; p && p !== document.documentElement; p = p.parentElement) {
    const d = getComputedStyle(p).textDecorationLine || '';
    if (d.indexOf('underline') >= 0) underline = true;
    if (d.indexOf('line-through') >= 0) strike = true;
  }
  look = { font: (s.fontFamily.split(',')[0] || '').trim().replace(/^['"]|['"]$/g, ''), size: num(s.fontSize),
           bold: (parseInt(s.fontWeight, 10) || 400) >= 600, italic: s.fontStyle !== 'normal', underline, strike, color: s.color,
           spacing: s.letterSpacing === 'normal' ? 0 : num(s.letterSpacing), lineHeight: s.lineHeight === 'normal' ? 0 : num(s.lineHeight) };
  looks.set(el, look);
  return look;
};
const range = document.createRange();
const glyphBox = (rects) => { let best = null; for (const r of rects) if (r.height && (!best || r.width >= best.width)) best = r; return best; };
const out = [];
const root = document.querySelector('article') || document.body;
const rootStyle = getComputedStyle(root);
const contentHeight = root.scrollHeight - num(rootStyle.paddingTop) - num(rootStyle.paddingBottom);
const measure = (block) => {
  const origin = contentBox(originOf(block));
  const items = charsOf(block);
  const lines = [];
  const runs = [];
  let previous = null;
  for (let i = 0; i < items.length; i++) {
    const it = items[i];
    const el = it.index < 0 ? it.node : it.node.parentElement;
    const look = lookOf(el || block);
    const last = runs.length ? runs[runs.length - 1] : null;
    if (last && last.look === look) last.end = i + 1;
    else runs.push({ start: i, end: i + 1, look });
    // A character where a line wraps has two boxes, an empty one at the end of the line and its glyph on the next;
    // their union spans both lines and every character after it was counted on the first. Its glyph is its widest
    // box. A <br> is a box of its own on the line it ends, an empty line included.
    let rect;
    if (it.index < 0) { range.selectNode(it.node); rect = glyphBox(range.getClientRects()) || it.node.getBoundingClientRect(); }
    else { range.setStart(it.node, it.index); range.setEnd(it.node, it.index + 1); rect = glyphBox(range.getClientRects()) || range.getBoundingClientRect(); }
    if (!rect.height) continue;
    const current = lines.length ? lines[lines.length - 1] : null;
    // A glyph's box is taller than a tight line (1.45em of font box at 130% line height), so the boxes of two
    // lines overlap and overlap says nothing. Text runs left to right: a box no further right than the one before
    // it and lower down starts a new line, a wrapped one, one after a <br> or an empty one.
    const wrapped = previous && rect.left <= previous.left + 0.5 && rect.top > previous.top + 1;
    previous = rect;
    if (current && !wrapped && rect.top < current.bottom - 0.5 && rect.bottom > current.top + 0.5) {
      current.top = Math.min(current.top, rect.top);
      current.bottom = Math.max(current.bottom, rect.bottom);
      current.left = Math.min(current.left, rect.left);
      current.right = Math.max(current.right, rect.right);
    } else lines.push({ start: i, top: rect.top, bottom: rect.bottom, left: rect.left, right: rect.right });
  }
  // An empty paragraph still takes a line: the renderer gives it the height of its own character shape.
  const box = block.getBoundingClientRect();
  const s = getComputedStyle(block);
  const fontPx = num(s.fontSize);
  // A last line break opens an empty line of its own (as in 한글): below the last line, with no characters on it.
  const lastLine = lines.length ? lines[lines.length - 1] : null;
  const contentBottom = box.bottom - num(s.paddingBottom) - num(s.borderBottomWidth);
  if (lastLine && items.length && items[items.length - 1].ch === '\n' && contentBottom > lastLine.bottom + 1)
    lines.push({ start: items.length, top: lastLine.bottom, bottom: contentBottom, left: lastLine.left, right: lastLine.left });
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
    })),
    style: {
      runs: runs.map((r) => Object.assign({ start: r.start, end: r.end }, r.look)),
      para: { align: s.textAlign, alignLast: s.textAlignLast, lineHeight: s.lineHeight === 'normal' ? 0 : num(s.lineHeight), fontSize: fontPx,
              indent: num(s.textIndent), marginLeft: num(s.marginLeft), marginRight: num(s.marginRight), paddingLeft: num(s.paddingLeft),
              marginTop: num(s.marginTop) + num(s.paddingTop), marginBottom: num(s.marginBottom) + num(s.paddingBottom) }
    }
  });
};
const textOf = (el) => charsOf(el).map((it) => it.ch).join('');
// The walk html-apply.ts makes (htmlBlocks): returns how many blocks the container held.
const walk = (container) => {
  let n = 0;
  for (const child of Array.from(container.children)) {
    const tag = child.tagName;
    if (SKIP.has(tag)) continue;
    n++;
    if (tag === 'TABLE') table(child);
    else if (BLOCK.has(tag)) measure(child);
    else if (TRANSPARENT.has(tag)) {
      const inner = walk(child);
      if (inner) n += inner - 1;
      else if (textOf(child).trim() || child.getElementsByTagName('img').length) measure(child);
      else n--;
    } else measure(child);
  }
  return n;
};
const tables = [];
let depth = 0;
const table = (el) => {
  if (!depth) { const r = el.getBoundingClientRect(); tables.push({ top: r.top - flowTop, height: r.height }); }
  depth++;
  const caption = Array.from(el.children).find((c) => c.tagName === 'CAPTION');
  if (caption && !walk(caption) && textOf(caption).trim()) measure(caption);
  const rows = (parent) => {
    for (const child of Array.from(parent.children)) {
      if (child.tagName === 'TR') { for (const cell of Array.from(child.children)) if (cell.tagName === 'TD' || cell.tagName === 'TH') walk(cell); }
      else if (child.tagName === 'THEAD' || child.tagName === 'TBODY' || child.tagName === 'TFOOT') rows(child);
    }
  };
  rows(el);
  depth--;
};
const flowTop = contentBox(root).top;
walk(root);
const images = Array.from(root.getElementsByTagName('img')).map((img) => { const r = img.getBoundingClientRect(); return { width: r.width, height: r.height }; });
return { blocks: out, contentHeight: Math.max(contentHeight, 0), images, tables };
})()`;
